'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = fs.promises;
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');
const { spawnSync } = require('node:child_process');
const { makeServer, sanitizeFilename, MIN_CHUNK_BYTES } = require('../server');

async function listen(server) {
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  return `http://127.0.0.1:${server.address().port}`;
}

async function jsonRequest(base, url, options = {}) {
  const response = await fetch(`${base}${url}`, options);
  const body = await response.json();
  return { response, body };
}

async function waitFor(base, uploadId, expected, timeoutMs = 7000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const { response, body } = await jsonRequest(base, `/api/uploads/${uploadId}`);
    assert.equal(response.status, 200);
    if (expected.includes(body.state)) return body;
    await new Promise((resolve) => setTimeout(resolve, 25));
  }
  throw new Error(`Timed out waiting for ${expected.join(' or ')}.`);
}

test('chunk uploads resume, verify checksums, finalize in order, and sanitize names', async (t) => {
  const dataRoot = await fsp.mkdtemp(path.join(os.tmpdir(), 'eekz-transfer-test-'));
  let app = makeServer({ dataRoot, reserveBytes: 0, maxUploadBytes: 16 * 1024 * 1024 });
  await app.initialize();
  let base = await listen(app.server);
  t.after(async () => {
    app.server.closeAllConnections();
    await new Promise((resolve) => app.server.close(resolve));
    await fsp.rm(dataRoot, { recursive: true, force: true });
  });

  const chunkSize = MIN_CHUNK_BYTES;
  const data = Buffer.alloc(chunkSize * 2 + 317, 0x61);
  data.set(Buffer.from('last bytes survive'), data.length - 18);
  const fingerprint = crypto.createHash('sha256').update('test fingerprint').digest('hex');
  const { response: createResponse, body: created } = await jsonRequest(base, '/api/uploads', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name: '../unsafe\u0000name.zip', size: data.length, chunkSize, fingerprint }),
  });
  assert.equal(createResponse.status, 201);
  assert.equal(created.name, 'unsafe_name.zip');
  assert.equal(created.totalChunks, 3);

  const missing = await jsonRequest(base, `/api/uploads/${created.uploadId}/complete`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}',
  });
  assert.equal(missing.response.status, 409);
  assert.deepEqual(missing.body.missingChunks, [0, 1, 2]);

  // Send out of order and in parallel, restart the process, then resume the final missing chunk.
  await Promise.all([2, 0].map(async (index) => {
    const start = index * chunkSize;
    const part = data.subarray(start, Math.min(data.length, start + chunkSize));
    const digest = crypto.createHash('sha256').update(part).digest('hex');
    const response = await fetch(`${base}/api/uploads/${created.uploadId}/chunks/${index}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': digest },
      body: part,
    });
    assert.equal(response.status, 200);
    assert.equal((await response.json()).index, index);
  }));

  app.server.closeAllConnections();
  await new Promise((resolve) => app.server.close(resolve));
  app = makeServer({ dataRoot, reserveBytes: 0, maxUploadBytes: 16 * 1024 * 1024 });
  await app.initialize();
  base = await listen(app.server);
  const resumed = await jsonRequest(base, `/api/uploads/${created.uploadId}`);
  assert.equal(resumed.response.status, 200);
  assert.deepEqual(resumed.body.uploadedChunks, [0, 2]);

  const index = 1;
  const part = data.subarray(index * chunkSize, Math.min(data.length, (index + 1) * chunkSize));
  const digest = crypto.createHash('sha256').update(part).digest('hex');
  const resumedChunk = await fetch(`${base}/api/uploads/${created.uploadId}/chunks/${index}`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': digest },
    body: part,
  });
  assert.equal(resumedChunk.status, 200);

  const complete = await jsonRequest(base, `/api/uploads/${created.uploadId}/complete`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ extract: false }),
  });
  assert.equal(complete.response.status, 202);
  const finalStatus = await waitFor(base, created.uploadId, ['complete']);
  const archive = path.join(dataRoot, 'uploads', 'received', `${created.uploadId}-${created.name}`);
  const saved = await fsp.readFile(archive);
  assert.deepEqual(saved, data);
  assert.equal(finalStatus.sha256, crypto.createHash('sha256').update(data).digest('hex'));
  assert.equal(finalStatus.receivedBytes, data.length);

  // Re-sending an acknowledged part with the same digest is idempotent.
  const firstPart = data.subarray(0, chunkSize);
  const firstHash = crypto.createHash('sha256').update(firstPart).digest('hex');
  const duplicate = await fetch(`${base}/api/uploads/${created.uploadId}/chunks/0`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': firstHash },
    body: firstPart,
  });
  assert.equal(duplicate.status, 200);
  assert.equal((await duplicate.json()).alreadyPresent, true);
});

test('bad chunk checksums are not acknowledged; safe extraction blocks traversal', async (t) => {
  const dataRoot = await fsp.mkdtemp(path.join(os.tmpdir(), 'eekz-safe-extract-test-'));
  const app = makeServer({ dataRoot, reserveBytes: 0, maxUploadBytes: 4 * 1024 * 1024 });
  await app.initialize();
  const base = await listen(app.server);
  t.after(async () => {
    app.server.closeAllConnections();
    await new Promise((resolve) => app.server.close(resolve));
    await fsp.rm(dataRoot, { recursive: true, force: true });
  });

  const bytes = Buffer.alloc(MIN_CHUNK_BYTES, 0x42);
  const fingerprint = crypto.createHash('sha256').update('another fingerprint').digest('hex');
  const created = await jsonRequest(base, '/api/uploads', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name: 'sample.bin', size: bytes.length, chunkSize: MIN_CHUNK_BYTES, fingerprint }),
  });
  assert.equal(created.response.status, 201);
  const uploadId = created.body.uploadId;
  const incorrect = await fetch(`${base}/api/uploads/${uploadId}/chunks/0`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': '0'.repeat(64) },
    body: bytes,
  });
  assert.equal(incorrect.status, 422);
  const status = await jsonRequest(base, `/api/uploads/${uploadId}`);
  assert.equal(status.body.uploadedChunks.length, 0);
  const discarded = await fetch(`${base}/api/uploads/${uploadId}`, { method: 'DELETE' });
  assert.equal(discarded.status, 200);
  const missingSession = await jsonRequest(base, `/api/uploads/${uploadId}`);
  assert.equal(missingSession.response.status, 404);

  const archivePath = path.join(dataRoot, 'bad.zip');
  const outputPath = path.join(dataRoot, 'extract-bad');
  const createZip = spawnSync('python3', ['-c', [
    'import sys, zipfile',
    'with zipfile.ZipFile(sys.argv[1], "w") as archive:',
    '    archive.writestr("folder/ok.txt", "safe")',
    '    archive.writestr("../escape.txt", "outside")',
  ].join('\n'), archivePath], { encoding: 'utf8' });
  assert.equal(createZip.status, 0, createZip.stderr);

  const scriptPath = path.join(__dirname, '..', 'scripts', 'safe_extract.py');
  const extracted = spawnSync('python3', [scriptPath, archivePath, outputPath], { encoding: 'utf8' });
  assert.notEqual(extracted.status, 0);
  assert.equal(await fsp.access(outputPath).then(() => true, () => false), false);
  assert.equal(await fsp.access(path.join(dataRoot, 'escape.txt')).then(() => true, () => false), false);
});

test('completed ZIP archives are safely unpacked into the workspace', async (t) => {
  const dataRoot = await fsp.mkdtemp(path.join(os.tmpdir(), 'eekz-extract-test-'));
  const app = makeServer({ dataRoot, reserveBytes: 0, maxUploadBytes: 4 * 1024 * 1024 });
  await app.initialize();
  const base = await listen(app.server);
  t.after(async () => {
    app.server.closeAllConnections();
    await new Promise((resolve) => app.server.close(resolve));
    await fsp.rm(dataRoot, { recursive: true, force: true });
  });

  const sourceZip = path.join(dataRoot, 'source.zip');
  const createZip = spawnSync('python3', ['-c', [
    'import sys, zipfile',
    'with zipfile.ZipFile(sys.argv[1], "w", compression=zipfile.ZIP_DEFLATED) as archive:',
    '    archive.writestr("folder/hello.txt", "hello from the archive")',
  ].join('\n'), sourceZip], { encoding: 'utf8' });
  assert.equal(createZip.status, 0, createZip.stderr);
  const archiveBytes = await fsp.readFile(sourceZip);
  const chunkSize = MIN_CHUNK_BYTES;
  const fingerprint = crypto.createHash('sha256').update('zip fingerprint').digest('hex');
  const created = await jsonRequest(base, '/api/uploads', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name: 'source.zip', size: archiveBytes.length, chunkSize, fingerprint }),
  });
  assert.equal(created.response.status, 201);
  const digest = crypto.createHash('sha256').update(archiveBytes).digest('hex');
  const uploaded = await fetch(`${base}/api/uploads/${created.body.uploadId}/chunks/0`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': digest },
    body: archiveBytes,
  });
  assert.equal(uploaded.status, 200);
  const completion = await jsonRequest(base, `/api/uploads/${created.body.uploadId}/complete`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ extract: true }),
  });
  assert.equal(completion.response.status, 202);
  const status = await waitFor(base, created.body.uploadId, ['extracted']);
  const extractedFile = path.join(dataRoot, 'extracted', created.body.uploadId, 'folder', 'hello.txt');
  assert.equal(await fsp.readFile(extractedFile, 'utf8'), 'hello from the archive');
  assert.equal(status.extraction.status, 'complete');

  const sourceTar = path.join(dataRoot, 'source.tar.gz');
  const createTar = spawnSync('python3', ['-c', [
    'import io, sys, tarfile',
    'with tarfile.open(sys.argv[1], "w:gz") as archive:',
    '    payload = b"hello from tar"',
    '    entry = tarfile.TarInfo("nested/greeting.txt")',
    '    entry.size = len(payload)',
    '    archive.addfile(entry, io.BytesIO(payload))',
  ].join('\n'), sourceTar], { encoding: 'utf8' });
  assert.equal(createTar.status, 0, createTar.stderr);
  const tarBytes = await fsp.readFile(sourceTar);
  const tarFingerprint = crypto.createHash('sha256').update('tar fingerprint').digest('hex');
  const tarCreated = await jsonRequest(base, '/api/uploads', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name: 'source.tar.gz', size: tarBytes.length, chunkSize, fingerprint: tarFingerprint }),
  });
  assert.equal(tarCreated.response.status, 201);
  const tarHash = crypto.createHash('sha256').update(tarBytes).digest('hex');
  const tarChunk = await fetch(`${base}/api/uploads/${tarCreated.body.uploadId}/chunks/0`, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/octet-stream', 'X-Chunk-SHA256': tarHash },
    body: tarBytes,
  });
  assert.equal(tarChunk.status, 200);
  const tarCompletion = await jsonRequest(base, `/api/uploads/${tarCreated.body.uploadId}/complete`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ extract: true }),
  });
  assert.equal(tarCompletion.response.status, 202);
  await waitFor(base, tarCreated.body.uploadId, ['extracted']);
  const tarFile = path.join(dataRoot, 'extracted', tarCreated.body.uploadId, 'nested', 'greeting.txt');
  assert.equal(await fsp.readFile(tarFile, 'utf8'), 'hello from tar');
});

test('filename sanitizer removes both POSIX and Windows path components', () => {
  assert.equal(sanitizeFilename('C:\\private\\..\\data.zip'), 'data.zip');
  assert.equal(sanitizeFilename('../../report.tar.gz'), 'report.tar.gz');
});

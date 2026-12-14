#!/usr/bin/env node
'use strict';

/*
 * Chunked, resumable, parallel upload server for the 8 GB archive.
 *
 * - POST /api/session                      create session {name, size, chunkSize}
 * - GET  /api/sessions                     list sessions (resume discovery)
 * - GET  /api/session/:id                  status incl. per-chunk receipt flags
 * - POST /api/session/:id/chunk/:idx       upload one chunk (SHA-256 verified)
 * - POST /api/session/:id/complete         assemble parts -> final file (async)
 * - DELETE /api/session/:id                discard session and free disk
 *
 * Integrity: every chunk carries x-chunk-sha256; the server re-verifies each
 * part during assembly and reports the SHA-256 of the assembled file.
 */

const http = require('http');
const fs = require('fs');
const fsp = require('fs/promises');
const path = require('path');
const crypto = require('crypto');
const { once } = require('events');
const { finished } = require('stream/promises');

function waitDrain(out) {
  return new Promise((resolve, reject) => {
    const done = (fn, arg) => {
      out.off('drain', onDrain);
      out.off('error', onError);
      out.off('close', onClose);
      fn(arg);
    };
    const onDrain = () => done(resolve);
    const onError = (e) => done(reject, e);
    const onClose = () => done(reject, new Error('output stream closed'));
    out.on('drain', onDrain);
    out.on('error', onError);
    out.on('close', onClose);
  });
}

const PORT = Number(process.env.PORT || 8787);
const REPO_ROOT = path.resolve(__dirname, '..', '..');
const UPLOAD_DIR = path.join(REPO_ROOT, '.upload');
const INDEX_HTML = path.join(__dirname, 'index.html');

const MAX_FILE_BYTES = 9_000_000_000; // 9 GB hard cap (disk protection)
const MAX_CHUNK_OPT = 64 * 1024 * 1024; // largest accepted single request body
const MIN_CHUNK_OPT = 256 * 1024;
const STALE_MS = 48 * 3600 * 1000; // prune idle sessions after 48h
const JSON_BODY_LIMIT = 1024 * 1024;

fs.mkdirSync(UPLOAD_DIR, { recursive: true });

/** @type {Map<string, any>} */
const sessions = new Map();

// ---------------------------------------------------------------- helpers --

function sanitizeName(name) {
  const base = path.basename(String(name || 'archive')).replace(/[^\w.\-]+/g, '_').slice(0, 180);
  return base || 'archive';
}

function dirOf(s) { return path.join(UPLOAD_DIR, s.id); }
function partsDirOf(s) { return path.join(dirOf(s), 'parts'); }
function partPath(s, i) { return path.join(partsDirOf(s), i + '.part'); }
function finalPathOf(s) { return path.join(dirOf(s), s.name); }

function expectedChunkLen(s, i) {
  const start = i * s.chunkSize;
  return Math.min(s.chunkSize, s.size - start);
}

function receivedCount(s) {
  let n = 0;
  for (let i = 0; i < s.totalChunks; i++) if (s.received[i]) n++;
  return n;
}

function receivedBytes(s) {
  let n = 0;
  for (let i = 0; i < s.totalChunks; i++) if (s.received[i]) n += expectedChunkLen(s, i);
  return n;
}

function saveMeta(s) {
  const tmp = path.join(dirOf(s), '.meta.tmp');
  fs.writeFileSync(tmp, JSON.stringify(s));
  fs.renameSync(tmp, path.join(dirOf(s), 'meta.json'));
}

function publicStatus(s) {
  return {
    id: s.id,
    name: s.name,
    originalName: s.originalName,
    size: s.size,
    chunkSize: s.chunkSize,
    totalChunks: s.totalChunks,
    phase: s.phase,
    received: s.received.map(Boolean),
    receivedCount: receivedCount(s),
    bytesReceived: receivedBytes(s),
    assembledBytes: s.assembledBytes || 0,
    sha256: s.sha256 || null,
    error: s.error || null,
    createdAt: s.createdAt,
  };
}

function respond(res, code, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(code, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
  });
  res.end(body);
}

function readJson(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > JSON_BODY_LIMIT) {
        reject(Object.assign(new Error('body too large'), { status: 413 }));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('error', reject);
    req.on('end', () => {
      if (!chunks.length) return resolve({});
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
      } catch {
        reject(Object.assign(new Error('invalid JSON'), { status: 400 }));
      }
    });
  });
}

// -------------------------------------------------------------- sessions ---

function createSession({ name, size, chunkSize }) {
  size = Number(size);
  chunkSize = Number(chunkSize);
  if (!Number.isFinite(size) || size <= 0 || size > MAX_FILE_BYTES) {
    throw Object.assign(new Error(`size must be in 1..${MAX_FILE_BYTES}`), { status: 400 });
  }
  if (!Number.isFinite(chunkSize) || chunkSize < MIN_CHUNK_OPT || chunkSize > MAX_CHUNK_OPT) {
    throw Object.assign(new Error('bad chunkSize'), { status: 400 });
  }
  const totalChunks = Math.ceil(size / chunkSize);
  const s = {
    id: crypto.randomUUID(),
    name: sanitizeName(name),
    originalName: String(name || 'archive'),
    size,
    chunkSize,
    totalChunks,
    createdAt: Date.now(),
    phase: 'uploading',
    received: new Array(totalChunks).fill(false),
    hashes: new Array(totalChunks).fill(null),
    assembledBytes: 0,
    sha256: null,
    error: null,
  };
  fs.mkdirSync(partsDirOf(s), { recursive: true });
  saveMeta(s);
  sessions.set(s.id, s);
  pruneOld();
  return s;
}

function pruneOld() {
  const cutoff = Date.now() - STALE_MS;
  for (const entry of fs.readdirSync(UPLOAD_DIR)) {
    const dir = path.join(UPLOAD_DIR, entry);
    try {
      const st = fs.statSync(path.join(dir, 'meta.json'));
      if (st.mtimeMs < cutoff) fs.rmSync(dir, { recursive: true, force: true });
    } catch {
      /* incomplete dir, ignore */
    }
  }
}

function loadSessions() {
  let n = 0;
  for (const entry of fs.readdirSync(UPLOAD_DIR)) {
    const metaPath = path.join(UPLOAD_DIR, entry, 'meta.json');
    try {
      const s = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
      if (s && s.id && Array.isArray(s.received)) {
        if (s.phase === 'assembling') s.phase = 'uploading'; // interrupted assembly: parts intact
        sessions.set(s.id, s);
        n++;
      }
    } catch {
      /* ignore broken meta */
    }
    // leftover temp part files
    try {
      for (const f of fs.readdirSync(path.join(UPLOAD_DIR, entry, 'parts'))) {
        if (f.includes('.tmp.')) fs.unlinkSync(path.join(UPLOAD_DIR, entry, 'parts', f));
      }
    } catch { /* no parts dir */ }
  }
  return n;
}

// ----------------------------------------------------------- chunk upload --

function receiveChunk(req, res, s, idx) {
  if (s.phase !== 'uploading') {
    respond(res, 409, { error: `session phase is ${s.phase}` });
    req.resume();
    return;
  }
  if (!Number.isInteger(idx) || idx < 0 || idx >= s.totalChunks) {
    respond(res, 404, { error: 'bad chunk index' });
    req.resume();
    return;
  }
  const want = expectedChunkLen(s, idx);
  const cl = req.headers['content-length'];
  if (cl !== undefined && Number(cl) > MAX_CHUNK_OPT) {
    respond(res, 413, { error: 'chunk too large' });
    req.destroy();
    return;
  }

  const tmp = partPath(s, idx) + '.tmp.' + crypto.randomBytes(4).toString('hex');
  const hash = crypto.createHash('sha256');
  let bytes = 0;
  let settled = false;
  const out = fs.createWriteStream(tmp);

  const fail = (code, msg) => {
    if (settled) return;
    settled = true;
    out.destroy();
    try { fs.unlinkSync(tmp); } catch { /* already gone */ }
    respond(res, code, { error: msg });
  };

  req.on('data', (c) => {
    bytes += c.length;
    hash.update(c);
  });
  req.on('error', (e) => fail(400, `request error: ${e.message}`));
  out.on('error', (e) => fail(500, `write error: ${e.message}`));
  req.pipe(out);

  out.on('finish', () => {
    if (settled) return;
    if (bytes !== want) return fail(400, `length mismatch: got ${bytes}, want ${want}`);
    const clientHash = String(req.headers['x-chunk-sha256'] || '').toLowerCase();
    const actual = hash.digest('hex');
    if (!/^[0-9a-f]{64}$/.test(clientHash)) return fail(400, 'missing x-chunk-sha256 header');
    if (clientHash !== actual) return fail(400, `sha256 mismatch: header ${clientHash}, body ${actual}`);
    try {
      fs.renameSync(tmp, partPath(s, idx));
    } catch (e) {
      return fail(500, `rename failed: ${e.message}`);
    }
    settled = true;
    s.received[idx] = true;
    s.hashes[idx] = actual;
    saveMeta(s);
    respond(res, 200, {
      ok: true,
      idx,
      receivedCount: receivedCount(s),
      bytesReceived: receivedBytes(s),
    });
  });
}

// -------------------------------------------------------------- assembly ---

async function assemble(s) {
  const finalPath = finalPathOf(s);
  await fsp.rm(finalPath, { force: true });
  const out = fs.createWriteStream(finalPath);
  const overall = crypto.createHash('sha256');
  let assembled = 0;
  let lastPersist = 0;
  let ended = false;

  try {
    for (let i = 0; i < s.totalChunks; i++) {
      const buf = await fsp.readFile(partPath(s, i));
      const actual = crypto.createHash('sha256').update(buf).digest('hex');
      if (s.hashes[i] !== actual) {
        throw new Error(`part ${i} corrupt on disk (expected ${s.hashes[i]}, got ${actual})`);
      }
      if (!out.write(buf)) await waitDrain(out);
      overall.update(buf);
      assembled += buf.length;
      if (assembled - lastPersist >= 256 * 1024 * 1024) {
        lastPersist = assembled;
        s.assembledBytes = assembled;
        saveMeta(s);
      }
    }
    out.end();
    await finished(out);
    ended = true;
  } finally {
    if (!ended) out.destroy();
  }

  if (assembled !== s.size) throw new Error(`assembled ${assembled} bytes, expected ${s.size}`);

  s.assembledBytes = assembled;
  s.sha256 = overall.digest('hex');
  s.phase = 'done';
  saveMeta(s);

  // Free ~size bytes: parts are no longer needed once the file is assembled.
  await fsp.rm(partsDirOf(s), { recursive: true, force: true });
}

function handleComplete(s, res) {
  if (s.phase === 'done') return respond(res, 200, publicStatus(s));
  if (s.phase === 'assembling') {
    return respond(res, 200, { phase: 'assembling', assembledBytes: s.assembledBytes });
  }
  if (receivedCount(s) !== s.totalChunks) {
    return respond(res, 409, {
      error: 'not all chunks received',
      receivedCount: receivedCount(s),
      totalChunks: s.totalChunks,
    });
  }
  // Verify on-disk part sizes before starting.
  let sum = 0;
  for (let i = 0; i < s.totalChunks; i++) {
    try {
      sum += fs.statSync(partPath(s, i)).size;
    } catch {
      return respond(res, 409, { error: `part ${i} missing on disk` });
    }
  }
  if (sum !== s.size) return respond(res, 409, { error: `parts sum ${sum} != size ${s.size}` });

  s.phase = 'assembling';
  s.error = null;
  saveMeta(s);
  respond(res, 202, { phase: 'assembling' });

  assemble(s).catch((err) => {
    s.phase = 'error';
    s.error = String((err && err.message) || err);
    saveMeta(s);
  });
}

function handleDelete(s, res) {
  if (s.phase === 'assembling') {
    respond(res, 409, { error: 'assembly in progress' });
    return;
  }
  sessions.delete(s.id);
  respond(res, 200, { ok: true });
  fs.rm(dirOf(s), { recursive: true, force: true }, () => {});
}

// --------------------------------------------------------------- server ----

const INDEX = fs.readFileSync(INDEX_HTML);

const server = http.createServer(async (req, res) => {
  try {
    const u = new URL(req.url, 'http://localhost');
    const p = u.pathname;

    if (req.method === 'GET' && (p === '/' || p === '/index.html')) {
      res.writeHead(200, {
        'content-type': 'text/html; charset=utf-8',
        'cache-control': 'no-store',
      });
      return res.end(INDEX);
    }
    if (req.method === 'GET' && p === '/favicon.ico') {
      res.writeHead(204);
      return res.end();
    }
    if (req.method === 'GET' && p === '/api/health') {
      return respond(res, 200, { ok: true, sessions: sessions.size });
    }

    if (req.method === 'POST' && p === '/api/session') {
      const body = await readJson(req);
      try {
        const s = createSession(body);
        return respond(res, 201, publicStatus(s));
      } catch (e) {
        return respond(res, e.status || 500, { error: e.message });
      }
    }

    if (req.method === 'GET' && p === '/api/sessions') {
      return respond(res, 200, [...sessions.values()].map((s) => {
        const st = publicStatus(s);
        delete st.received;
        return st;
      }));
    }

    let m;
    if ((m = p.match(/^\/api\/session\/([^/]+)$/))) {
      const s = sessions.get(m[1]);
      if (!s) return respond(res, 404, { error: 'session not found' });
      if (req.method === 'GET') return respond(res, 200, publicStatus(s));
      if (req.method === 'DELETE') return handleDelete(s, res);
      return respond(res, 405, { error: 'method not allowed' });
    }
    if ((m = p.match(/^\/api\/session\/([^/]+)\/chunk\/(\d+)$/))) {
      const s = sessions.get(m[1]);
      if (!s) {
        respond(res, 404, { error: 'session not found' });
        req.resume();
        return;
      }
      if (req.method !== 'POST') return respond(res, 405, { error: 'method not allowed' });
      return receiveChunk(req, res, s, Number(m[2]));
    }
    if ((m = p.match(/^\/api\/session\/([^/]+)\/complete$/))) {
      const s = sessions.get(m[1]);
      if (!s) return respond(res, 404, { error: 'session not found' });
      if (req.method !== 'POST') return respond(res, 405, { error: 'method not allowed' });
      return handleComplete(s, res);
    }

    respond(res, 404, { error: 'not found' });
  } catch (e) {
    if (!res.headersSent) respond(res, e.status || 500, { error: e.message });
    else res.destroy();
  }
});

server.requestTimeout = 0;          // slow clients may take a while per chunk
server.headersTimeout = 120000;
server.keepAliveTimeout = 75000;

server.listen(PORT, '0.0.0.0', () => {
  const n = loadSessions();
  console.log(`[upload] listening on 0.0.0.0:${PORT}`);
  console.log(`[upload] dir=${UPLOAD_DIR} restored_sessions=${n} max_file=${MAX_FILE_BYTES}`);
});

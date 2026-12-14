'use strict';

const http = require('node:http');
const fs = require('node:fs');
const fsp = fs.promises;
const path = require('node:path');
const crypto = require('node:crypto');
const { Transform } = require('node:stream');
const { pipeline } = require('node:stream/promises');
const { createHash } = require('node:crypto');
const { spawn } = require('node:child_process');
const readline = require('node:readline');

const ROOT = __dirname;
const PUBLIC_DIR = path.join(ROOT, 'public');
const DEFAULT_DATA_DIR = path.join(ROOT, 'data');
const DEFAULT_CHUNK_BYTES = 4 * 1024 * 1024;
const MIN_CHUNK_BYTES = 1024 * 1024;
const MAX_CHUNK_BYTES = 32 * 1024 * 1024;
const DEFAULT_MAX_UPLOAD_BYTES = 100 * 1024 * 1024 * 1024;
const DEFAULT_RESERVE_BYTES = 512 * 1024 * 1024;
const MAX_CHUNKS = 100_000;
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const HASH_RE = /^[a-f0-9]{64}$/i;

class HttpError extends Error {
  constructor(statusCode, message, extra = {}) {
    super(message);
    this.statusCode = statusCode;
    this.extra = extra;
  }
}

function positiveInteger(value, fallback) {
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) && parsed >= 0 ? parsed : fallback;
}

function sanitizeFilename(value) {
  let name = String(value || 'upload.bin').replace(/\\/g, '/').split('/').pop() || 'upload.bin';
  name = name.normalize('NFC')
    .replace(/[\u0000-\u001f\u007f<>:"|?*]/g, '_')
    .replace(/[. ]+$/g, '')
    .trim();
  if (!name || name === '.' || name === '..') name = 'upload.bin';
  if (name.length > 180) {
    const ext = path.extname(name).slice(0, 32);
    name = `${name.slice(0, 180 - ext.length)}${ext}`;
  }
  return name;
}

function jsonResponse(res, statusCode, value, extraHeaders = {}) {
  if (res.headersSent || res.destroyed) return;
  const body = Buffer.from(JSON.stringify(value));
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': body.length,
    'Cache-Control': 'no-store',
    ...extraHeaders,
  });
  res.end(body);
}

function errorResponse(res, error) {
  const statusCode = Number.isInteger(error.statusCode) ? error.statusCode : 500;
  const message = statusCode >= 500 ? 'Server error while handling the upload.' : error.message;
  jsonResponse(res, statusCode, { error: message, ...error.extra });
}

async function readJson(req, maxBytes = 16 * 1024) {
  const declared = Number(req.headers['content-length']);
  if (Number.isFinite(declared) && declared > maxBytes) {
    req.resume();
    throw new HttpError(413, 'JSON request is too large.');
  }
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > maxBytes) {
      req.resume();
      throw new HttpError(413, 'JSON request is too large.');
    }
    chunks.push(chunk);
  }
  if (size === 0) return {};
  try {
    return JSON.parse(Buffer.concat(chunks).toString('utf8'));
  } catch {
    throw new HttpError(400, 'Request body must be valid JSON.');
  }
}

function safePublicFile(pathname) {
  if (pathname === '/' || pathname === '/index.html') return path.join(PUBLIC_DIR, 'index.html');
  if (pathname === '/app.js') return path.join(PUBLIC_DIR, 'app.js');
  if (pathname === '/styles.css') return path.join(PUBLIC_DIR, 'styles.css');
  return null;
}

function mimeType(filePath) {
  if (filePath.endsWith('.html')) return 'text/html; charset=utf-8';
  if (filePath.endsWith('.js')) return 'text/javascript; charset=utf-8';
  if (filePath.endsWith('.css')) return 'text/css; charset=utf-8';
  return 'application/octet-stream';
}

function makeServer(options = {}) {
  const dataRoot = path.resolve(options.dataRoot || process.env.UPLOAD_DATA_DIR || DEFAULT_DATA_DIR);
  const uploadsRoot = path.join(dataRoot, 'uploads');
  const stagingRoot = path.join(uploadsRoot, '.staging');
  const receivedRoot = path.join(uploadsRoot, 'received');
  const extractedRoot = path.join(dataRoot, 'extracted');
  const maxUploadBytes = positiveInteger(options.maxUploadBytes ?? process.env.MAX_UPLOAD_BYTES, DEFAULT_MAX_UPLOAD_BYTES);
  const reserveBytes = positiveInteger(options.reserveBytes ?? process.env.UPLOAD_RESERVE_BYTES, DEFAULT_RESERVE_BYTES);
  const extractionReserveBytes = positiveInteger(options.extractionReserveBytes ?? process.env.EXTRACTION_RESERVE_BYTES, reserveBytes);
  const manifests = new Map();
  const manifestQueues = new Map();
  const chunksInFlight = new Set();
  const finalizers = new Map();
  const extractors = new Map();
  let initialized = false;

  const manifestPath = (id) => path.join(stagingRoot, `${id}.json`);
  const stagedFilePath = (id) => path.join(stagingRoot, `${id}.upload`);
  const archiveFilePath = (manifest) => manifest.archiveName ? path.join(receivedRoot, manifest.archiveName) : null;
  const extractionPath = (id) => path.join(extractedRoot, id);
  const relativeDisplayPath = (filePath) => {
    const relative = path.relative(ROOT, filePath);
    return relative.startsWith('..') ? path.basename(filePath) : relative.split(path.sep).join('/');
  };

  async function freeBytes() {
    const stats = await fsp.statfs(dataRoot, { bigint: true });
    return Number(stats.bavail * stats.bsize);
  }

  async function writeManifest(manifest) {
    const previous = manifestQueues.get(manifest.id) || Promise.resolve();
    const operation = previous.catch(() => {}).then(async () => {
      manifest.updatedAt = new Date().toISOString();
      const temporaryPath = `${manifestPath(manifest.id)}.tmp-${crypto.randomUUID()}`;
      await fsp.writeFile(temporaryPath, JSON.stringify(manifest), { mode: 0o600 });
      await fsp.rename(temporaryPath, manifestPath(manifest.id));
    });
    manifestQueues.set(manifest.id, operation);
    try {
      await operation;
    } finally {
      if (manifestQueues.get(manifest.id) === operation) manifestQueues.delete(manifest.id);
    }
  }

  async function initialize() {
    if (initialized) return;
    await fsp.mkdir(stagingRoot, { recursive: true });
    await fsp.mkdir(receivedRoot, { recursive: true });
    await fsp.mkdir(extractedRoot, { recursive: true });

    const entries = await fsp.readdir(stagingRoot, { withFileTypes: true });
    for (const entry of entries) {
      if (!entry.isFile() || !entry.name.endsWith('.json') || entry.name.includes('.tmp-')) continue;
      try {
        const manifest = JSON.parse(await fsp.readFile(path.join(stagingRoot, entry.name), 'utf8'));
        if (!manifest || !UUID_RE.test(manifest.id || '') || entry.name !== `${manifest.id}.json`) continue;
        if (manifest.state === 'verifying') {
          const archivePath = archiveFilePath(manifest);
          const stagePath = stagedFilePath(manifest.id);
          const stageExists = await fsp.access(stagePath).then(() => true, () => false);
          const archiveExists = archivePath ? await fsp.access(archivePath).then(() => true, () => false) : false;
          if (!stageExists && archiveExists && manifest.sha256) {
            manifest.state = 'complete';
            manifest.completedAt ||= new Date().toISOString();
            manifest.verification = null;
          } else {
            manifest.state = 'uploading';
            manifest.verification = null;
          }
        } else if (manifest.state === 'extracting') {
          await fsp.rm(extractionPath(manifest.id), { recursive: true, force: true });
          manifest.state = 'complete';
          manifest.extraction = {
            status: 'interrupted',
            message: 'The previous extraction stopped before it finished. You can safely retry it.',
          };
        }
        if (manifest.state === 'uploading') {
          const stageExists = await fsp.access(stagedFilePath(manifest.id)).then(() => true, () => false);
          if (!stageExists) {
            manifest.state = 'error';
            manifest.error = 'The temporary upload file is missing.';
          }
        }
        manifests.set(manifest.id, manifest);
        if (manifest.state === 'complete' && manifest.extraction?.status === 'interrupted') {
          await writeManifest(manifest);
        }
      } catch (error) {
        console.warn(`Ignoring unreadable upload manifest ${entry.name}: ${error.message}`);
      }
    }
    initialized = true;
  }

  function requireManifest(id) {
    if (!UUID_RE.test(id)) throw new HttpError(400, 'Invalid upload ID.');
    const manifest = manifests.get(id);
    if (!manifest) throw new HttpError(404, 'Upload session not found.');
    return manifest;
  }

  function statusFor(manifest) {
    const chunks = manifest.chunks || {};
    const uploadedIndexes = Object.keys(chunks).map(Number).filter(Number.isInteger).sort((a, b) => a - b);
    let receivedBytes = 0;
    for (const index of uploadedIndexes) {
      if (index >= 0 && index < manifest.totalChunks) {
        receivedBytes += Math.min(manifest.chunkSize, manifest.size - index * manifest.chunkSize);
      }
    }
    const archivePath = archiveFilePath(manifest);
    return {
      uploadId: manifest.id,
      name: manifest.fileName,
      size: manifest.size,
      chunkSize: manifest.chunkSize,
      totalChunks: manifest.totalChunks,
      fingerprint: manifest.fingerprint,
      state: manifest.state,
      receivedBytes,
      uploadedChunks: uploadedIndexes,
      chunkHashes: chunks,
      createdAt: manifest.createdAt,
      updatedAt: manifest.updatedAt,
      completedAt: manifest.completedAt || null,
      sha256: manifest.sha256 || null,
      archivePath: manifest.archiveName && archivePath ? relativeDisplayPath(archivePath) : null,
      extractionPath: manifest.extraction?.status === 'complete' ? relativeDisplayPath(extractionPath(manifest.id)) : null,
      extraction: manifest.extraction || null,
      verification: manifest.verification || null,
      error: manifest.error || null,
    };
  }

  async function createUpload(req, res) {
    const body = await readJson(req);
    const fileName = sanitizeFilename(body.name);
    const size = Number(body.size);
    const chunkSize = Number(body.chunkSize || DEFAULT_CHUNK_BYTES);
    const fingerprint = String(body.fingerprint || '').slice(0, 256);

    if (!Number.isSafeInteger(size) || size < 0) {
      throw new HttpError(400, 'File size must be a non-negative safe integer.');
    }
    if (size > maxUploadBytes) {
      throw new HttpError(413, `File is larger than the server limit of ${maxUploadBytes} bytes.`, { maxUploadBytes });
    }
    if (!Number.isSafeInteger(chunkSize) || chunkSize < MIN_CHUNK_BYTES || chunkSize > MAX_CHUNK_BYTES) {
      throw new HttpError(400, `Chunk size must be between ${MIN_CHUNK_BYTES} and ${MAX_CHUNK_BYTES} bytes.`);
    }
    if (fingerprint && !/^[a-f0-9]{64}$/i.test(fingerprint)) {
      throw new HttpError(400, 'Fingerprint must be a SHA-256 hex string.');
    }
    const totalChunks = Math.ceil(size / chunkSize);
    if (totalChunks > MAX_CHUNKS) throw new HttpError(413, 'This file would require too many chunks.');

    const available = await freeBytes();
    if (size + reserveBytes > available) {
      throw new HttpError(507, 'Not enough free space to accept this file safely.', {
        freeBytes: available,
        reserveBytes,
        requestedBytes: size,
      });
    }

    const id = crypto.randomUUID();
    const manifest = {
      id,
      fileName,
      size,
      chunkSize,
      totalChunks,
      fingerprint,
      chunks: {},
      state: 'uploading',
      extractRequested: false,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };
    const fileHandle = await fsp.open(stagedFilePath(id), 'wx', 0o600);
    try {
      await fileHandle.truncate(size);
      await fileHandle.datasync();
    } catch (error) {
      await fileHandle.close().catch(() => {});
      await fsp.rm(stagedFilePath(id), { force: true }).catch(() => {});
      if (error.code === 'ENOSPC') throw new HttpError(507, 'There is not enough storage space for this upload.');
      throw error;
    }
    await fileHandle.close();
    try {
      await writeManifest(manifest);
    } catch (error) {
      await fsp.rm(stagedFilePath(id), { force: true }).catch(() => {});
      throw error;
    }
    manifests.set(id, manifest);
    jsonResponse(res, 201, statusFor(manifest));
  }

  function chunkLength(manifest, index) {
    return Math.min(manifest.chunkSize, manifest.size - index * manifest.chunkSize);
  }

  async function acceptChunk(req, res, manifest, rawIndex) {
    const index = Number(rawIndex);
    if (!Number.isSafeInteger(index) || index < 0 || index >= manifest.totalChunks) {
      req.resume();
      throw new HttpError(404, 'Chunk index is outside this upload.');
    }
    const expectedBytes = chunkLength(manifest, index);
    const expectedHash = String(req.headers['x-chunk-sha256'] || '').toLowerCase();
    if (!HASH_RE.test(expectedHash)) {
      req.resume();
      throw new HttpError(400, 'Each chunk must include an X-Chunk-SHA256 header.');
    }
    const declaredLength = req.headers['content-length'] === undefined ? null : Number(req.headers['content-length']);
    if (declaredLength !== null && declaredLength !== expectedBytes) {
      req.resume();
      throw new HttpError(400, `Chunk ${index} must contain exactly ${expectedBytes} bytes.`);
    }

    const recordedHash = manifest.chunks[String(index)];
    if (recordedHash) {
      req.resume();
      if (recordedHash === expectedHash) {
        jsonResponse(res, 200, { ok: true, alreadyPresent: true, index, bytes: expectedBytes });
        return;
      }
      throw new HttpError(409, `Chunk ${index} is already stored with different content.`);
    }
    if (manifest.state !== 'uploading') {
      req.resume();
      throw new HttpError(409, `Upload is currently ${manifest.state}.`);
    }

    const lockKey = `${manifest.id}:${index}`;
    if (chunksInFlight.has(lockKey)) {
      req.resume();
      throw new HttpError(409, 'This chunk is already being written. Retry shortly.', { retryable: true });
    }
    chunksInFlight.add(lockKey);

    let receivedBytes = 0;
    const hash = createHash('sha256');
    const validateAndHash = new Transform({
      transform(chunk, encoding, callback) {
        receivedBytes += chunk.length;
        if (receivedBytes > expectedBytes) {
          const error = new Error('Chunk exceeds its expected size.');
          error.code = 'CHUNK_TOO_LARGE';
          callback(error);
          return;
        }
        hash.update(chunk);
        callback(null, chunk);
      },
    });
    const output = fs.createWriteStream(stagedFilePath(manifest.id), {
      flags: 'r+',
      start: index * manifest.chunkSize,
      highWaterMark: 1024 * 1024,
      mode: 0o600,
    });

    try {
      await pipeline(req, validateAndHash, output);
      if (receivedBytes !== expectedBytes) {
        throw new HttpError(400, `Chunk ${index} ended early (${receivedBytes} of ${expectedBytes} bytes).`);
      }
      const actualHash = hash.digest('hex');
      if (actualHash !== expectedHash) {
        throw new HttpError(422, `SHA-256 verification failed for chunk ${index}.`);
      }
      const fileHandle = await fsp.open(stagedFilePath(manifest.id), 'r+');
      try {
        await fileHandle.datasync();
      } finally {
        await fileHandle.close();
      }
      manifest.chunks[String(index)] = actualHash;
      await writeManifest(manifest);
      jsonResponse(res, 200, { ok: true, alreadyPresent: false, index, bytes: expectedBytes });
    } catch (error) {
      if (error.code === 'ENOSPC') throw new HttpError(507, 'The server ran out of disk space while writing a chunk. Free space, then resume the upload.');
      if (error.code === 'CHUNK_TOO_LARGE') throw new HttpError(400, 'Chunk exceeded its expected size.');
      throw error;
    } finally {
      chunksInFlight.delete(lockKey);
    }
  }

  async function hashFile(filePath, onProgress) {
    const hash = createHash('sha256');
    let bytesRead = 0;
    let lastReported = 0;
    const stream = fs.createReadStream(filePath, { highWaterMark: 4 * 1024 * 1024 });
    for await (const chunk of stream) {
      hash.update(chunk);
      bytesRead += chunk.length;
      if (bytesRead - lastReported >= 256 * 1024 * 1024) {
        lastReported = bytesRead;
        onProgress(bytesRead);
      }
    }
    onProgress(bytesRead);
    return { sha256: hash.digest('hex'), bytesRead };
  }

  function startFinalization(manifest) {
    if (finalizers.has(manifest.id)) return finalizers.get(manifest.id);
    const task = (async () => {
      try {
        const temporaryPath = stagedFilePath(manifest.id);
        const stat = await fsp.stat(temporaryPath);
        if (stat.size !== manifest.size) throw new Error(`Temporary file size mismatch (${stat.size} of ${manifest.size} bytes).`);
        manifest.verification = { bytesRead: 0, totalBytes: manifest.size };
        await writeManifest(manifest);
        const digest = await hashFile(temporaryPath, (bytesRead) => {
          manifest.verification = { bytesRead, totalBytes: manifest.size };
          if (bytesRead === manifest.size || bytesRead % (1024 * 1024 * 1024) < 4 * 1024 * 1024) {
            void writeManifest(manifest).catch((error) => console.warn(`Could not update verification progress: ${error.message}`));
          }
        });
        if (digest.bytesRead !== manifest.size) throw new Error(`Verification read ${digest.bytesRead} of ${manifest.size} bytes.`);
        const archiveName = `${manifest.id}-${manifest.fileName}`;
        const destination = path.join(receivedRoot, archiveName);
        manifest.archiveName = archiveName;
        manifest.sha256 = digest.sha256;
        await writeManifest(manifest);
        await fsp.rename(temporaryPath, destination);
        manifest.state = 'complete';
        manifest.verification = null;
        manifest.completedAt = new Date().toISOString();
        manifest.error = null;
        await writeManifest(manifest);
        if (manifest.extractRequested) void startExtraction(manifest.id);
      } catch (error) {
        console.error(`Upload finalization failed (${manifest.id}):`, error);
        const archivePath = archiveFilePath(manifest);
        const archiveExists = archivePath ? await fsp.access(archivePath).then(() => true, () => false) : false;
        const stageExists = await fsp.access(stagedFilePath(manifest.id)).then(() => true, () => false);
        if (archiveExists && !stageExists && manifest.sha256) {
          manifest.state = 'complete';
          manifest.verification = null;
          manifest.completedAt ||= new Date().toISOString();
        } else {
          manifest.state = 'uploading';
          manifest.verification = null;
          manifest.error = error.code === 'ENOSPC' ? 'The server ran out of disk space during verification.' : error.message;
        }
        await writeManifest(manifest).catch((writeError) => console.error('Could not persist upload status:', writeError));
      }
    })().finally(() => finalizers.delete(manifest.id));
    finalizers.set(manifest.id, task);
    return task;
  }

  function startExtraction(id) {
    if (extractors.has(id)) return extractors.get(id);
    const manifest = requireManifest(id);
    if (!['complete', 'extracted'].includes(manifest.state)) {
      return Promise.reject(new HttpError(409, 'Upload must finish before extraction can start.'));
    }
    if (manifest.state === 'extracted' && manifest.extraction?.status === 'complete') return Promise.resolve();

    const task = (async () => {
      const outputPath = extractionPath(id);
      manifest.state = 'extracting';
      manifest.extraction = { status: 'extracting', filesDone: 0, bytesDone: 0, totalBytes: null, format: null };
      manifest.error = null;
      await writeManifest(manifest);
      await fsp.rm(outputPath, { recursive: true, force: true });
      const inputPath = archiveFilePath(manifest);
      if (!inputPath) throw new Error('Completed archive path is missing.');
      const scriptPath = path.join(ROOT, 'scripts', 'safe_extract.py');

      const result = await new Promise((resolve, reject) => {
        const child = spawn(process.env.PYTHON || 'python3', [scriptPath, inputPath, outputPath], {
          stdio: ['ignore', 'pipe', 'pipe'],
          env: { ...process.env, UPLOAD_RESERVE_BYTES: String(extractionReserveBytes) },
        });
        let stderr = '';
        let finalResult = null;
        const outputLines = readline.createInterface({ input: child.stdout });
        outputLines.on('line', (line) => {
          try {
            const event = JSON.parse(line);
            if (event.type === 'progress') {
              manifest.extraction = {
                status: 'extracting',
                filesDone: Number(event.filesDone) || 0,
                bytesDone: Number(event.bytesDone) || 0,
                totalBytes: Number.isFinite(event.totalBytes) ? event.totalBytes : null,
                format: event.format || manifest.extraction?.format || null,
              };
            } else if (event.type === 'result') {
              finalResult = event;
            } else if (event.type === 'start') {
              manifest.extraction = {
                status: 'extracting',
                filesDone: 0,
                bytesDone: 0,
                totalBytes: Number.isFinite(event.totalBytes) ? event.totalBytes : null,
                format: event.format || null,
              };
            }
          } catch {
            // Ignore malformed child output; the process exit status is authoritative.
          }
        });
        child.stderr.on('data', (chunk) => {
          stderr = `${stderr}${chunk.toString('utf8')}`.slice(-12_000);
        });
        child.on('error', reject);
        child.on('close', (code) => {
          if (code === 0 && finalResult?.status === 'complete') resolve(finalResult);
          else if (finalResult?.status === 'unsupported') resolve(finalResult);
          else reject(new Error(finalResult?.message || stderr.trim() || `Extractor exited with code ${code}.`));
        });
      });

      if (result.status === 'unsupported') {
        manifest.state = 'complete';
        manifest.extraction = { status: 'unsupported', message: result.message || 'This archive format is not supported for automatic extraction.' };
        await fsp.rm(outputPath, { recursive: true, force: true });
        await writeManifest(manifest);
        return;
      }
      manifest.state = 'extracted';
      manifest.extraction = {
        status: 'complete',
        format: result.format,
        filesDone: Number(result.filesDone) || 0,
        bytesDone: Number(result.bytesDone) || 0,
        completedAt: new Date().toISOString(),
      };
      await writeManifest(manifest);
    })().catch(async (error) => {
      console.error(`Safe extraction failed (${id}):`, error);
      await fsp.rm(extractionPath(id), { recursive: true, force: true }).catch(() => {});
      manifest.state = 'complete';
      manifest.extraction = { status: 'error', message: error.message };
      await writeManifest(manifest).catch((writeError) => console.error('Could not persist extraction status:', writeError));
    }).finally(() => extractors.delete(id));

    extractors.set(id, task);
    return task;
  }

  async function getHealth(res) {
    const available = await freeBytes();
    jsonResponse(res, 200, {
      ok: true,
      freeBytes: available,
      reserveBytes,
      extractionReserveBytes,
      maxUploadBytes,
      defaultChunkBytes: DEFAULT_CHUNK_BYTES,
      minChunkBytes: MIN_CHUNK_BYTES,
      maxChunkBytes: MAX_CHUNK_BYTES,
      defaultParallelism: 6,
    });
  }

  async function handleApi(req, res, url) {
    if (req.method === 'GET' && url.pathname === '/api/health') return getHealth(res);
    if (req.method === 'POST' && url.pathname === '/api/uploads') return createUpload(req, res);

    const match = url.pathname.match(/^\/api\/uploads\/([0-9a-f-]{36})(?:\/chunks\/(\d+)|\/(complete|extract))?$/i);
    if (!match) throw new HttpError(404, 'API endpoint not found.');
    const [, id, rawChunkIndex, action] = match;
    const manifest = requireManifest(id);

    if (!action && rawChunkIndex === undefined && req.method === 'GET') {
      jsonResponse(res, 200, statusFor(manifest));
      return;
    }
    if (!action && rawChunkIndex === undefined && req.method === 'DELETE') {
      const busy = Array.from(chunksInFlight).some((key) => key.startsWith(`${id}:`));
      if (busy || finalizers.has(id) || extractors.has(id) || !['uploading', 'error'].includes(manifest.state)) {
        throw new HttpError(409, 'This upload can no longer be discarded safely. Wait for current work to finish.');
      }
      await fsp.rm(stagedFilePath(id), { force: true });
      await fsp.rm(manifestPath(id), { force: true });
      manifests.delete(id);
      jsonResponse(res, 200, { ok: true, deleted: true });
      return;
    }
    if (rawChunkIndex !== undefined && req.method === 'PUT') {
      await acceptChunk(req, res, manifest, rawChunkIndex);
      return;
    }
    if (action === 'complete' && req.method === 'POST') {
      const body = await readJson(req, 4 * 1024);
      if (body.extract === true) manifest.extractRequested = true;
      if (manifest.state === 'complete' || manifest.state === 'extracted' || manifest.state === 'extracting') {
        if (manifest.extractRequested && manifest.state === 'complete' && manifest.extraction?.status !== 'unsupported') {
          void startExtraction(id);
        }
        jsonResponse(res, 202, statusFor(manifest));
        return;
      }
      if (manifest.state === 'verifying') {
        jsonResponse(res, 202, statusFor(manifest));
        return;
      }
      if (manifest.state !== 'uploading') throw new HttpError(409, `Upload is currently ${manifest.state}.`);
      const receivedIndexes = new Set(Object.keys(manifest.chunks).map(Number));
      const missing = [];
      for (let i = 0; i < manifest.totalChunks; i += 1) {
        if (!receivedIndexes.has(i)) {
          missing.push(i);
          if (missing.length >= 100) break;
        }
      }
      if (missing.length) {
        throw new HttpError(409, 'Some chunks have not arrived yet.', { missingChunks: missing, totalMissing: manifest.totalChunks - receivedIndexes.size });
      }
      manifest.state = 'verifying';
      manifest.error = null;
      await writeManifest(manifest);
      void startFinalization(manifest);
      jsonResponse(res, 202, statusFor(manifest));
      return;
    }
    if (action === 'extract' && req.method === 'POST') {
      await readJson(req, 4 * 1024);
      if (!['complete', 'extracted', 'extracting'].includes(manifest.state)) {
        throw new HttpError(409, 'Upload must finish before extraction can start.');
      }
      void startExtraction(id);
      jsonResponse(res, 202, statusFor(manifest));
      return;
    }
    throw new HttpError(405, 'Method not allowed.');
  }

  async function serveStatic(req, res, pathname) {
    const filePath = safePublicFile(pathname);
    if (!filePath) throw new HttpError(404, 'Page not found.');
    const body = await fsp.readFile(filePath);
    res.writeHead(200, {
      'Content-Type': mimeType(filePath),
      'Content-Length': body.length,
      'Cache-Control': filePath.endsWith('.html') ? 'no-store' : 'public, max-age=300',
      'X-Content-Type-Options': 'nosniff',
      'Referrer-Policy': 'no-referrer',
      'Cross-Origin-Resource-Policy': 'same-origin',
      'Content-Security-Policy': "default-src 'self'; connect-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; object-src 'none'; base-uri 'none'; form-action 'self'",
    });
    if (req.method === 'HEAD') res.end();
    else res.end(body);
  }

  const server = http.createServer(async (req, res) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'no-referrer');
    try {
      if (!initialized) await initialize();
      const url = new URL(req.url, 'http://upload.local');
      if (url.pathname.startsWith('/api/')) {
        await handleApi(req, res, url);
        return;
      }
      if (req.method !== 'GET' && req.method !== 'HEAD') throw new HttpError(405, 'Method not allowed.');
      await serveStatic(req, res, url.pathname);
    } catch (error) {
      if (!(error instanceof HttpError)) console.error('Request failed:', error);
      errorResponse(res, error);
    }
  });

  server.requestTimeout = 15 * 60 * 1000;
  server.headersTimeout = 60 * 1000;
  server.keepAliveTimeout = 5 * 1000;

  return { server, initialize, dataRoot, reserveBytes, extractionReserveBytes, maxUploadBytes };
}

async function main() {
  const app = makeServer();
  await app.initialize();
  const port = positiveInteger(process.env.PORT, 4173) || 4173;
  const host = process.env.HOST || '0.0.0.0';
  app.server.listen(port, host, () => {
    console.log(`EEKZ chunk upload server listening on http://${host}:${port}`);
    console.log(`Upload data directory: ${app.dataRoot}`);
    console.log('Chunked uploads: SHA-256 verified, resumable, and written directly to the final file.');
  });
}

if (require.main === module) {
  main().catch((error) => {
    console.error(error);
    process.exitCode = 1;
  });
}

module.exports = { makeServer, sanitizeFilename, MIN_CHUNK_BYTES, MAX_CHUNK_BYTES, DEFAULT_CHUNK_BYTES };

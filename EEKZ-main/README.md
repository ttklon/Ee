# EEKZ large-archive transfer

A small, dependency-free Node.js server and browser uploader for large files. Uploads are split into independently retriable chunks, sent in parallel, verified with SHA-256 on the server, and written directly at their final offsets in one sparse temporary file. This avoids needing a second full-size copy just to assemble the archive.

## Run

```sh
npm start
```

The server listens on `0.0.0.0:4173` by default. Override `PORT`, `HOST`, `UPLOAD_DATA_DIR`, `MAX_UPLOAD_BYTES`, `UPLOAD_RESERVE_BYTES`, or `EXTRACTION_RESERVE_BYTES` as needed. The browser UI is served from `/` and talks to the API using same-origin relative URLs.

## Large uploads

- Default: 4 MiB chunks and 6 parallel requests for compatibility with upload proxies. The UI offers 4, 8, 16, or 32 MiB chunks and 2, 4, 6, or 8 workers.
- Failed requests retry with backoff. Completed chunks remain on the server; reselect the same local file in the same browser to resume. Chunk hashes are retained locally when possible and verified against the server manifest.
- Each chunk is size-checked and SHA-256 verified before it is acknowledged. The completed archive is then read back and hashed before it is marked complete.
- The server checks available space before starting and keeps a configurable reserve (512 MiB by default). It also enforces a 100 GiB default file limit.

## Where the files go

Large uploads, raw source archives, and extracted working data live under `data/` and are ignored by Git. Small, explicitly selected deliverables may be added by path when they are intended for publication.

- `data/uploads/received/` — the verified original archive.
- `data/extracted/<upload-id>/` — extracted ZIP or TAR-family contents.

The uploader can automatically unpack ZIP, TAR, TAR.GZ/TGZ, TAR.BZ2, and TAR.XZ archives. Extraction rejects paths that escape the output directory, special device files, and unsafe links. The original archive is kept. Free space must be sufficient for both the archive and its extracted contents; the server leaves a safety reserve and removes partial extraction output if extraction fails.

## Tests

```sh
npm test
```

# Split archive backup

The original archive is stored as 88 Git-tracked binary parts because GitHub rejects individual Git files over 100 MiB. Each part is 90 MiB or smaller.

Reassemble in numeric order:

```sh
cat archive-parts/8353fef0-dff2-46cb-99e9-4938558f82c9-EKZ-arena-025be5bd-ekz.zip.part* > 8353fef0-dff2-46cb-99e9-4938558f82c9-EKZ-arena-025be5bd-ekz.zip
sha256sum 8353fef0-dff2-46cb-99e9-4938558f82c9-EKZ-arena-025be5bd-ekz.zip
```

Expected SHA-256: `f2187b570b34cf939ad6cbeaeabe07d27a10dcc529a6164a78a376d837601303`. Per-part sizes and SHA-256 hashes are recorded in `manifest.json`.

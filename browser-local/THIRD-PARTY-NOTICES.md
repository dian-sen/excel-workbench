# Third-party notices

## JSZip 3.10.1 — runtime

- Upstream: https://github.com/Stuk/jszip
- Pinned browser distribution: https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js
- Distribution SHA256: acc7e41455a80765b5fd9c7ee1b8078a6d160bbbca455aeae854de65c947d59e
- Upstream offers MIT OR GPL-3.0-or-later; this distribution chooses MIT.
- Full upstream license: [vendor/LICENSE-jszip.txt](vendor/LICENSE-jszip.txt).
- Runtime use is local only; no request is made to the CDN.

## Acorn 8.14.1 — verification only

- Upstream: https://github.com/acornjs/acorn
- Pinned distribution: https://cdn.jsdelivr.net/npm/acorn@8.14.1/dist/acorn.js
- License: MIT, full text at [verification/LICENSE-acorn.txt](verification/LICENSE-acorn.txt).
- Used only to parse runtime JavaScript with ecmaVersion:5; it is not embedded in the user-facing HTML.

The XLSX reader/writer is the project's own bounded XML implementation using JSZip for ZIP data. SheetJS is not a runtime dependency of this edition.

# Security Policy

## Privacy & Local-First Architecture

**Dr. Farooq Research Studio** is built with a strict **100% offline, zero-telemetry** design:

- **No network telemetry or analytics:** Your file names, PDFs, notes, citations, and search history never leave your machine. Optional Urdu OCR language data (`urd.traineddata`) is downloaded only when you explicitly launch OCR and lack a local copy.
- **Loopback-only local bridge with database allowlist:** The companion HTTP bridge binds exclusively to `127.0.0.1` (localhost), requires a per-user cryptographically random 256-bit token sent strictly via the `X-Studio-Token` header (`.studio_bridge_token`, mode `0600` on POSIX), validates `Origin` against local loopback / `file://` origins, and restricts file read/move/delete/note actions strictly to files indexed in the active library database.
- **Offline Content Security Policy & output sanitization:** Generated HTML interfaces (`My_Ultimate_Library.html`, Bibliography exports, and `Conceptual_Research_Dossier.html`) enforce strict offline `Content-Security-Policy` headers, sanitize thumbnail payloads and URLs (`file://` only), and escape script embeddings safely.
- **Safe file operations:** Deleted files are moved to a recoverable `Deleted_Files_Bin` folder inside your OS user-data directory, and verified duplicates are moved to `Duplicate_Books_Quarantine` rather than permanently erased.

---

## Verifying Download Integrity (SHA-256)

Every official release published via GitHub Actions includes a `.sha256` checksum file alongside each binary, as well as a combined `SHA256SUMS.txt` file. Always verify your downloaded binary before running it.

### Windows (PowerShell)

```powershell
Get-FileHash .\DrFarooq-Research-Studio-Windows-x64.exe -Algorithm SHA256
Get-Content .\DrFarooq-Research-Studio-Windows-x64.exe.sha256
```

Compare the two 64-character hex strings (case-insensitive). They must match identically.

### macOS (Terminal)

```bash
shasum -a 256 -c DrFarooq-Research-Studio-macOS.zip.sha256
```

Expected output: `DrFarooq-Research-Studio-macOS.zip: OK`

### Linux (Terminal)

```bash
sha256sum -c DrFarooq-Research-Studio-Linux-x86_64.bin.sha256
```

Expected output: `DrFarooq-Research-Studio-Linux-x86_64.bin: OK`

---

## Supported Versions

| Version | Supported |
| ------- | --------- |
| `2.x`   | Yes       |
| `< 2.0` | No        |

---

## Reporting a Vulnerability

If you discover a security vulnerability (for example, in the localhost bridge, file-path handling, or HTML escaping), please **do not** open a public issue with exploit details.

Instead, report it privately via **GitHub Security Advisories** (*Security* tab -> *Report a vulnerability*) or contact the repository maintainer directly. Please include:

1. A clear description of the vulnerability and its potential impact.
2. Steps to reproduce or a minimal proof of concept.
3. Your operating system and application version.

We aim to acknowledge reports within **72 hours** and release a fix as promptly as possible.

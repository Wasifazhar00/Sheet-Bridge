# SheetBridge

Offline-first PDF-to-Excel master sheet extractor that supports **English**, **Urdu (RTL)**, and **side-by-side bilingual (Urdu + English)** flat PDFs.

## Key Features

- **100% Offline PDF Extraction & Visual Review**: Parses flat English, Urdu (RTL), and side-by-side bilingual PDFs locally via bundled `pdfjs-dist` worker—zero customer documents leave your PC.
- **Built-in Offline Mini AI**: Smart label/value extraction, contradiction checks (CNIC gender check, IBAN MOD-97 check, mobile normalization, spacing typos), and workbook column auto-study with zero internet required.
- **Surgical Multi-Sheet Excel Filling**: Reads `.xlsx` master workbooks (including formula cells), writes approved fields only into target cells, preserves all other sheets and formulas byte-for-byte, and stores local SHA-256 verified backups.
- **AOF Desk Workflow**: Applicant roles (Primary / Joint), confidence scoring, visual PDF source highlighting, Teach & Remember learning rules, Compare & Update diff selection, batch approval register, and activity history.
- **Desktop Ready**: Determinate progress bars for PDF parsing, workbook study, and Excel zip export; single-instance Windows shell with custom offline `app://` protocol; keyboard shortcuts (`Ctrl+1..7` views, `Ctrl+S` export).

## Build Portable Windows `.exe` via GitHub Actions

This repository includes a verified workflow at `.github/workflows/build-windows-portable.yml`:

1. Push this repository to GitHub (`main` branch).
2. Open the **Actions** tab → **Build Portable Windows App** (runs automatically on push to `main` or manually via **Run workflow**).
3. The workflow runs TypeScript checks, validates Electron scripts, builds the offline desktop bundle (`ELECTRON_BUILD=true`), verifies `dist/pdf.worker.min.mjs` and relative `./assets/` paths, and packages `SheetBridge-Portable-1.0.0-x64.exe`.
4. Download the **`SheetBridge-Windows-Portable`** artifact zip from the completed workflow run.
5. To publish a permanent GitHub Release download link, push a version tag:
   ```bash
   git tag v1.0.0
   git push origin v1.0.0
   ```

## Local Development & Testing

```bash
npm install
npm run dev
```

Build the offline Electron bundle locally:

```bash
npm run build:electron
```

Package locally on Windows (requires dev install of Electron tooling):

```bash
npm install --no-save electron electron-builder
npm run package:win
```

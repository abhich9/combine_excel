# Excel & CSV Combiner & Splitter v2.0.0

An ultralightweight, high-performance **desktop** (`egui`) and **client-side web** (Rust + WebAssembly) toolset for combining and splitting Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`) and CSV/TSV files.

Both the Desktop App and the Web App compile from the **exact same Rust processing core** (`src/common.rs`, `src/config.rs`, `src/combiner.rs`, `src/splitter.rs`), ensuring identical behavior, speeds, and output formatting across platforms.

---

## Key Features (Desktop & Web Parity)

### 0. Appearance & Theming
- **Light, Dark & Auto Modes**: Switch between **Auto** (follows OS/browser preference), **Light**, and **Dark** themes from the top bar in both the Desktop App and Web App, persisted across sessions.

### 1. Combiner
- **Full Header Union (No Lost Columns)**: Automatically aggregates all unique headers across all files when aligning by header name.
- **Column Mismatch Warnings**: Live alerts inform you when files introduce new columns or omit expected columns.
- **Multi-Sheet Extraction**: Choose between **First sheet only** (with optional sheet selector), **All sheets in each file**, or **Specific / Multi-select** with interactive checkboxes.
- **Source Tracking**: Toggleable `Source_File` and `Source_Sheet` origin columns.
- **Configurable Output Formats**: Export directly to `.xlsx` (Excel) or fast `.csv`.
- **CSV & TSV Input Support**: Seamlessly combine `.csv` and `.tsv` files alongside `.xlsx`/`.xls`/`.xlsm`/`.xlsb` workbooks.
- **Template Tokens**: Use `{date}` or `{datetime}` in the output filename.
- **Live Progress, Timing & Cancellation**: Real-time elapsed/remaining timing and instant Stop control.
- **Desktop Quick Launch / Web Ephemeral Download**: Desktop opens output file/folder directly; Web streams one file at a time in a Web Worker (`FileReaderSync`), triggers transient `blob:` downloads, and supports direct-to-disk saving via **Combine & Save As…** on Chromium (`showSaveFilePicker`).

### 2. Splitter
- **Split by Sheet or by Column Value**:
  - **By Sheet**: Extract every sheet (or a chosen subset) into individual `.xlsx` or `.csv` files.
  - **By Column Value**: Split any tab (or `.csv`/`.tsv` file) by unique values in a user-specified column (defaulting to Column `A`, selectable by header dropdown or column letter/1-based number), exporting either **Separate Files** (`.xlsx`/`.csv`) or **Separate Tabs in One `.xlsx`**.
- **Header Row & Skip Rows Controls**: Configure **Skip Top Rows** (`0` by default) and **Header Row No** (`1`-based, `1` by default) for both split modes, automatically copying the active header row into every split output.
- **Blank Key Handling**: Group empty split-key cells into `(Blank)` or skip blank-key rows.
- **First-10-Rows Data Preview**: Inspect the selected tab's top 10 rows with skipped rows and the active header row highlighted before splitting.
- **CSV & TSV Support**: Split `.csv` and `.tsv` files alongside `.xlsx`, `.xls`, `.xlsm`, and `.xlsb` workbooks.
- **Customizable Output Filenames**: Name extracted files using `{sheet_name}`, `{column_value}`, `{source_name}`, `{date}`, or `{datetime}`.
- **Web ZIP Export**: Streams all split files directly into an in-memory `.zip` archive (with on-demand per-file extraction and **Split & Save ZIP As…** on Chromium).

---

## Architecture & Keeping Desktop + Web on Par

```text
src/                  Shared Rust core (common, config, combiner, splitter)
├── gui.rs            Native desktop UI (eframe/egui, enabled by default `desktop` feature)
crates/wasm/          wasm-bindgen wrapper exposing the shared core to browsers
web/                  Vite + TypeScript frontend + Web Worker + Desktop download view
```

To keep both apps synchronized on future updates:
1. Implement spreadsheet logic, alignment rules, and config fields in `src/common.rs`, `src/config.rs`, `src/combiner.rs`, or `src/splitter.rs` once.
2. Add any new UI option in both `src/gui.rs` (desktop) and `web/index.html` + `web/src/main.ts` (web).
3. Run both test suites before releasing:
   ```powershell
   cargo test --no-default-features
   cargo test --workspace
   ```

---

## Running & Building

### Desktop App (Windows)
Run the pre-compiled native portable binary (when present) at `dist\ExcelCombine-v1.0.0.exe`, or build from source:
```powershell
cargo build --release
```
The optimized binary is generated at `target\release\excel_combine.exe`.

Install a Windows Start Menu shortcut:
```powershell
powershell -ExecutionPolicy Bypass -File scripts\install_start_menu_shortcut.ps1
```

### Web App (Local Development & Production Bundle)
Prerequisites: Rust with `wasm32-unknown-unknown`, `wasm-pack`, and Node.js.
```powershell
# 1. Build the WebAssembly bindings + static site (optionally bundling the Windows .exe)
powershell -ExecutionPolicy Bypass -File scripts\build_web.ps1 -RebuildDesktop -IncludeDesktopBundle

# 2. Or start the local Vite dev server after building WASM
wasm-pack build crates/wasm --target web --out-dir ../../web/src/wasm
cd web
npm install
npm run dev
```

---

## Free Zero-Storage Hosting (GitHub Pages & GitHub Releases)

Because all spreadsheet parsing and generation runs 100% client-side in WebAssembly, the web app deploys as static files with **no backend server and zero file storage**:

- **GitHub Pages + Automated Desktop Releases**:
  - Enable **GitHub Pages** in repository settings with **Source: GitHub Actions**.
  - `.github/workflows/deploy-and-release.yml` automatically:
    1. Runs `cargo test --no-default-features` and `cargo test --workspace` (including cross-target desktop/WASM parity tests).
    2. Builds `excel_combine.exe`, packages `ExcelCombine-Windows-x64.exe` + `SHA256SUMS.txt`, and embeds them into the web app's **Desktop App** download tab and footer link.
    3. Compiles the `-Oz` WASM binary and enforces an **850 KB gzipped** size budget.
    4. Deploys `web/dist` to **GitHub Pages** on pushes to `master`/`main`, and publishes a **GitHub Release** on `v*` tags.
  - Content Security Policy in `web/index.html` restricts outbound requests to `'self'` only (`connect-src 'self'`).

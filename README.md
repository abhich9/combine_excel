# Excel & CSV Combiner & Splitter v2.2.0

An ultralightweight, high-performance **desktop** (`egui`) and **client-side web** (Rust + WebAssembly) toolset for combining and splitting Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`) and CSV/TSV files.

Both the Desktop App and the Web App compile from the **exact same Rust processing core** (`src/common.rs`, `src/config.rs`, `src/combiner.rs`, `src/splitter.rs`), ensuring identical behavior, speeds, and output formatting across platforms.

---

## Key Features (Desktop & Web Parity)

### 0. Appearance, Navigation & Productivity
- **Light, Dark & Auto Modes**: Switch between **Auto** (follows OS/browser preference), **Light**, and **Dark** themes from the top bar in both the Desktop App and Web App, persisted across sessions.
- **Saved Config Presets / Profiles**: Save, load, and delete named workflow presets (`localStorage` on Web, `presets.json` on Desktop).
- **Keyboard Shortcuts**:
  - `Space` — Quick preview the selected input file (when not typing inside an input).
  - `↑` / `↓` — Cycle between queued input files while the preview popup is open (plus **Prev / Next** buttons).
  - `←` / `→` — Cycle between sheets/tabs inside the preview popup.
  - `Esc` — Close any open preview or configuration modal.
  - `Ctrl+Enter` / `Cmd+Enter` — Run Combine or Split on the active tab.
- **Pure Mouse Drag-to-Reorder**: Drag queued input files via the `⠿` handle to set combine/tab order (no keyboard Move Up/Down shortcuts).

### 1. Combiner
- **Smart Common-Text Default Filename (`v2.1.0+`)**: Automatically suggests `Combined <common tokens>.<ext>` from input filenames (case-insensitive, preserves order, strips leading/trailing `_`, `-`, and spaces, ignores 1-char noise, prevents existing `Combined*` files from skewing the name). Includes a one-click **Auto** reset button next to the filename input.
- **Lightweight File & Output Previews (`v2.2.0`)**:
  - Click any input filename in the queue to open a fast, early-stop scrollable preview popup with **all sheet tabs**, search filtering, `Skip`/`Header` row highlighting, **Load more (200 rows)**, and an LRU cache of the last 5 previews for instant `↑`/`↓` cycling.
  - **Fixed-height top-right Output Preview card** (always shown at the top of the right pane, blank when no files are queued, never resizes when files are added). Samples the first `5` data rows per file by default (configurable `1–50`, excluding header). Clicking opens a full scrollable popup with all projected output tabs.
- **Separate-Tabs Combining Mode (`v2.2.0`)**:
  - Export into a **Single Sheet** (default) or **Separate Tabs (`.xlsx` only)**.
  - Two-option grouping toggle: **Per `(file, sheet)`** (default) or **Per file**.
  - **Use Unique ID for tab names** toggle (**ON by default**), with safe 31-character Excel truncation and automatic deduplication (`_2`, `_3`, …).
  - Optional **Add Summary / Index tab** (**OFF by default**) listing each tab name (clickable Excel internal hyperlink), source, data row count, and a bold Total row.
- **Unique Identifier Column from Filenames (`v2.2.0`)**:
  - Optionally add a filename-derived ID column (default header `File_ID`) with 5 extraction modes: **Auto (Distinct Tokens)**, **First Token**, **Last Token**, **Token Index** (1-based or negative from end, e.g., `-1`), and **Custom Regex** (`regex-lite`, uses capture group 1 if present; safe fallback on no match / invalid regex).
  - On-demand **Preview IDs** modal showing `Filename → Extracted ID → Tab Name (max 31)` with collision, truncation, and no-match badges.
- **Full Header Union & Mismatch Badges**: Aggregates all unique headers when aligning **By Header Name**, flags mismatched queued files inline (`+N/-M` badge with column diff tooltip), and emits live warnings.
- **Multi-Sheet Extraction**: **First sheet only** (with optional sheet override), **All sheets in each file**, or **Specific / Multi-select** with checkboxes.
- **Source Tracking**: Toggleable `Source_File` and `Source_Sheet` columns alongside the optional Unique ID column.
- **Data Shaping Pipeline (Combiner & Splitter)**:
  - **Exclude Top Rows**, **Header Row No** (1-based), and **Exclude Bottom Rows** (streaming ring-buffer footer skip).
  - **Multiple Row Filters** (`AND` / `OR` logic, 12 operators, optional case sensitivity) evaluated against original source headers before renaming/dropping.
  - **Column Rename / Drop Mapping** modal to normalize header names or exclude unneeded columns.
  - **Optional Safe CSV Type Conversion** (**OFF by default**): converts safe 53-bit integers, decimal floats, and strict ISO-8601 dates to **`DD-MM-YYYY`**, with a toggle to **only convert columns without leading zeros** (emitting a warning and keeping leading-zero ID columns as text).
- **Configurable Output Formats & Execution**: Export to `.xlsx` or `.csv`, template tokens (`{date}`, `{datetime}`), live progress/timing/cancellation, and Chromium direct-to-disk **Combine & Save As…**.

### 2. Splitter
- **Split by Sheet or by Column Value**:
  - **By Sheet**: Extract every sheet (or a chosen subset) into individual `.xlsx` or `.csv` files.
  - **By Column Value**: Split any tab (or `.csv`/`.tsv`) by a single column or **Multi-Column Split Key** (e.g., `Region - Year` with configurable separator), exporting either **Separate Files** (`.xlsx`/`.csv`) or **Tabs in One `.xlsx`** (with optional **Summary / Index tab**, **OFF by default**).
- **Lightweight Previews & Group Inspector (`v2.2.0`)**:
  - Clickable **Preview Source** modal (all sheets, search, `Skip`/`Header` highlights).
  - **Fixed-height top-right Output Preview card** showing projected files/tabs and sample rows per group; clickable to open a full scrollable popup.
  - On-demand **Preview Groups** modal showing unique group keys, output names, row counts, blank-key counts, and truncation/dedup flags.
  - Click any **Generated File** in the results list to preview it directly (extracted from the in-memory ZIP on Web or read from disk on Desktop).
- **Blank Key Handling**: 3-way selector — **Group into `(Blank)`**, **Skip if all key cols blank**, or **Skip if any key col blank**.
- **Template Presets & Shared Data Shaping**: One-click filename template presets (`{sheet_name}`, `{source_name} - {sheet_name}`, `{column_value}`, `{source_name} - {column_value}`), plus **Exclude Bottom Rows**, **Multiple Row Filters**, **Column Rename/Drop**, and optional **Safe CSV Type Conversion (`DD-MM-YYYY`)**.
- **Web ZIP Export**: Streams all split files directly into an in-memory `.zip` archive (with on-demand per-file extraction/preview and **Split & Save ZIP As…** on Chromium).

---

## Architecture & Keeping Desktop + Web on Par

```text
src/                  Shared Rust core (common, config, combiner, splitter)
├── gui.rs            Native desktop UI (eframe/egui, enabled by default `desktop` feature)
crates/wasm/          wasm-bindgen wrapper exposing the shared core to browsers
web/                  Vite + TypeScript frontend + Web Worker + Desktop download view
tests/                Cross-target desktop vs. in-memory/WASM parity tests
```

To keep both apps synchronized on future updates:
1. Implement spreadsheet logic, alignment rules, and config fields in `src/common.rs`, `src/config.rs`, `src/combiner.rs`, or `src/splitter.rs` once.
2. Add any new WASM binding in `crates/wasm/src/lib.rs` and mirror the UI in both `src/gui.rs` (desktop) and `web/index.html` + `web/src/main.ts` (web).
3. Run both test suites and verify the WASM gzipped size budget (`<= 850 KB`) before releasing:
   ```powershell
   cargo test --no-default-features
   cargo test --workspace
   powershell -ExecutionPolicy Bypass -File scripts\build_web.ps1
   ```

---

## Running & Building

### Desktop App (Windows)
Download the latest portable executable from GitHub Releases or build from source:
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
    3. Compiles the `-Oz` WASM binary (`regex-lite` + `wasm-opt -Oz --strip-debug --strip-producers`) and enforces an **850 KB gzipped** size budget (`v2.2.0` is ~833 kB gzipped).
    4. Deploys `web/dist` to **GitHub Pages** on pushes to `master`/`main`, and publishes a **GitHub Release** on `v*` tags.
  - Content Security Policy in `web/index.html` restricts outbound requests to `'self'` only (`connect-src 'self'`).

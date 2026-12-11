# Excel & CSV Combiner & Splitter v1.1.0

An ultralightweight, high-performance desktop application for combining and splitting Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`) and CSV/TSV files with hardware-accelerated immediate-mode GUI (`egui`).

---

## 🚀 Key Features

### 1. 📊 Combiner
- **Full Header Union (No Lost Columns)**: Automatically aggregates all unique headers across all files. No columns are silently dropped when header names mismatch.
- **Column Mismatch Warnings**: Live alerts inform you when files introduce new columns or omit expected columns.
- **Multi-Sheet Extraction**: Choose between **First sheet only**, **All sheets in each file**, or **Specific / Multi-select** with interactive checkboxes.
- **Source Tracking**: Add toggleable `Source_File` and `Source_Sheet` origin columns.
- **Configurable Output Formats**: Export directly to `.xlsx` (Excel) or fast `.csv` for massive datasets.
- **CSV & TSV Input Support**: Seamlessly combine `.csv` and `.tsv` files alongside `.xlsx`/`.xls`/`.xlsm`/`.xlsb` workbooks.
- **Template Tokens**: Use `{date}` or `{datetime}` in the output filename to prevent overwriting past runs.
- **Live Progress & Timing**: Displays real-time elapsed time, estimated remaining time while processing, and total time taken upon completion.
- **Job Control & Cancellation**: Stop running tasks at any point with the `🛑 Stop` button.
- **Quick Launch**: One-click `📊 Open File` and `📁 Open Folder` shortcuts upon completion.

### 2. ✂ Splitter
- **Split Multi-Sheet Workbooks**: Extract every sheet (or a chosen subset) into individual `.xlsx` or `.csv` files.
- **Live Sheet Inspector**: Auto-detects all sheet names and estimated row counts for instant preview and selection.
- **Customizable Output Filenames**: Name extracted files using templates like `{sheet_name}`, `{source_name}`, `{date}`, or `{datetime}`.
- **Format Choices**: Save split sheets as formatted Excel workbooks or lightweight CSVs.

---

## 📦 Running & Building

### Running Standalone Executable
Run the pre-compiled native portable binary located at:
```powershell
dist\ExcelCombine-v1.0.0.exe
```
*(Zero runtime dependencies, instant startup)*

### Building from Source (Rust)
```powershell
cargo build --release
```
The optimized binary will be generated at:
```powershell
target\release\excel_combine.exe
```

### Installing Start Menu Shortcut (Windows)
After building the release binary, create a Start Menu shortcut with the embedded application icon:
```powershell
powershell -ExecutionPolicy Bypass -File scripts\install_start_menu_shortcut.ps1
```

### Running Automated Tests
```powershell
cargo test
```
*(Legacy Python test suite can also be run via `python -m unittest test_combine.py`)*

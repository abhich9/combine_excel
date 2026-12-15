use calamine::{open_workbook_auto_from_rs, Data, Reader, Sheets};
use rust_xlsxwriter::{Format, Worksheet, XlsxError};
use serde::{Deserialize, Serialize};
use std::io::{Cursor, Read, SeekFrom, Seek};
use std::path::Path;
use std::sync::Arc;

#[cfg(feature = "desktop")]
use calamine::open_workbook_auto;
#[cfg(feature = "desktop")]
use std::fs::File;
#[cfg(feature = "desktop")]
use std::io::BufReader;
#[cfg(feature = "desktop")]
use std::path::PathBuf;

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum CellValue {
    Empty,
    String(String),
    Int(i64),
    Float(u64), // f64 bits
    Bool(bool),
    DateTime(String),
}

impl CellValue {
    pub fn from_calamine(data: &Data, trim: bool) -> Self {
        match data {
            Data::Empty => CellValue::Empty,
            Data::String(s) => {
                let text = if trim { s.trim() } else { s.as_str() };
                if text.is_empty() {
                    CellValue::Empty
                } else {
                    CellValue::String(text.to_string())
                }
            }
            Data::Int(i) => CellValue::Int(*i),
            Data::Float(f) => CellValue::Float(f.to_bits()),
            Data::DateTime(dt) => CellValue::DateTime(format!("{}", dt)),
            Data::DateTimeIso(s) => CellValue::DateTime(s.clone()),
            Data::DurationIso(s) => CellValue::String(s.clone()),
            Data::Bool(b) => CellValue::Bool(*b),
            Data::Error(e) => CellValue::String(format!("{:?}", e)),
        }
    }

    pub fn from_csv_field(field: &str, trim: bool) -> Self {
        let text = if trim { field.trim() } else { field };
        if text.is_empty() {
            CellValue::Empty
        } else {
            CellValue::String(text.to_string())
        }
    }

    pub fn to_display_string(&self) -> String {
        match self {
            CellValue::Empty => String::new(),
            CellValue::String(s) => s.clone(),
            CellValue::Int(i) => i.to_string(),
            CellValue::Float(u) => f64::from_bits(*u).to_string(),
            CellValue::Bool(b) => b.to_string(),
            CellValue::DateTime(d) => d.clone(),
        }
    }

    /// Returns the byte length of `to_display_string()` without heap-allocating
    /// for Empty, String, DateTime, Bool, or Int.
    pub fn display_len(&self) -> usize {
        match self {
            CellValue::Empty => 0,
            CellValue::String(s) | CellValue::DateTime(s) => s.len(),
            CellValue::Bool(b) => {
                if *b {
                    4 // "true"
                } else {
                    5 // "false"
                }
            }
            CellValue::Int(i) => {
                if *i == 0 {
                    1
                } else {
                    let sign = if *i < 0 { 1 } else { 0 };
                    let digits = i.unsigned_abs().ilog10() as usize + 1;
                    sign + digits
                }
            }
            CellValue::Float(u) => f64::from_bits(*u).to_string().len(),
        }
    }

    pub fn is_empty(&self) -> bool {
        matches!(self, CellValue::Empty)
    }

    pub fn write_to_sheet(
        &self,
        sheet: &mut Worksheet,
        row: u32,
        col: u16,
        format: Option<&Format>,
    ) -> Result<(), XlsxError> {
        match self {
            CellValue::Empty => Ok(()),
            CellValue::String(s) | CellValue::DateTime(s) => {
                if let Some(fmt) = format {
                    sheet.write_string_with_format(row, col, s, fmt)?;
                } else {
                    sheet.write_string(row, col, s)?;
                }
                Ok(())
            }
            CellValue::Int(i) => {
                if let Some(fmt) = format {
                    sheet.write_number_with_format(row, col, *i as f64, fmt)?;
                } else {
                    sheet.write_number(row, col, *i as f64)?;
                }
                Ok(())
            }
            CellValue::Float(u) => {
                let val = f64::from_bits(*u);
                if let Some(fmt) = format {
                    sheet.write_number_with_format(row, col, val, fmt)?;
                } else {
                    sheet.write_number(row, col, val)?;
                }
                Ok(())
            }
            CellValue::Bool(b) => {
                if let Some(fmt) = format {
                    sheet.write_boolean_with_format(row, col, *b, fmt)?;
                } else {
                    sheet.write_boolean(row, col, *b)?;
                }
                Ok(())
            }
        }
    }
}

fn extension_lowercase(name: &str) -> Option<String> {
    Path::new(name)
        .extension()
        .and_then(|e| e.to_str())
        .map(|s| s.to_ascii_lowercase())
}

pub fn is_supported_filename(name: &str) -> bool {
    matches!(
        extension_lowercase(name).as_deref(),
        Some("xlsx" | "xls" | "xlsm" | "xlsb" | "csv" | "tsv")
    )
}

pub fn is_csv_or_tsv_name(name: &str) -> bool {
    matches!(extension_lowercase(name).as_deref(), Some("csv" | "tsv"))
}

pub fn csv_delimiter_for_name(name: &str) -> u8 {
    match extension_lowercase(name).as_deref() {
        Some("tsv") => b'\t',
        _ => b',',
    }
}

pub fn is_csv_or_tsv(path: &Path) -> bool {
    matches!(
        path.extension()
            .and_then(|e| e.to_str())
            .map(|s| s.to_ascii_lowercase())
            .as_deref(),
        Some("csv" | "tsv")
    )
}

pub fn csv_delimiter_for(path: &Path) -> u8 {
    match path
        .extension()
        .and_then(|e| e.to_str())
        .map(|s| s.to_ascii_lowercase())
        .as_deref()
    {
        Some("tsv") => b'\t',
        _ => b',',
    }
}

pub fn sanitize_filename(name: &str) -> String {
    let invalid_chars = ['<', '>', ':', '"', '/', '\\', '|', '?', '*'];
    name.chars()
        .map(|c| if invalid_chars.contains(&c) { '_' } else { c })
        .collect()
}

/// Sanitizes an Excel worksheet name and safely truncates to at most 31 Unicode
/// scalar values (never slicing mid-UTF-8 codepoint).
pub fn sanitize_sheet_name_31(name: &str) -> String {
    let invalid_chars = ['\\', '/', '?', '*', '[', ']', ':'];
    let cleaned: String = name
        .chars()
        .map(|c| if invalid_chars.contains(&c) { '_' } else { c })
        .take(31)
        .collect();
    if cleaned.trim().is_empty() {
        "Sheet1".to_string()
    } else {
        cleaned
    }
}

pub enum WorkbookSource {
    #[cfg(feature = "desktop")]
    ExcelFile(Sheets<BufReader<File>>),
    ExcelMemory(Sheets<Cursor<Arc<[u8]>>>),
    #[cfg(feature = "desktop")]
    CsvFile {
        path: PathBuf,
        delimiter: u8,
    },
    CsvMemory {
        stream: Cursor<Arc<[u8]>>,
        delimiter: u8,
    },
}

fn read_excel_rows<RS, F>(
    sheets: &mut Sheets<RS>,
    sheet_name: &str,
    trim: bool,
    row_buf: &mut Vec<CellValue>,
    callback: &mut F,
) -> Result<(), String>
where
    RS: Read + Seek,
    F: FnMut(usize, &[CellValue]) -> bool,
{
    let range = sheets
        .worksheet_range(sheet_name)
        .map_err(|e| format!("Sheet error ('{}'): {}", sheet_name, e))?;
    for (r_idx, row) in range.rows().enumerate() {
        row_buf.clear();
        row_buf.extend(row.iter().map(|d| CellValue::from_calamine(d, trim)));
        if !callback(r_idx, row_buf) {
            break;
        }
    }
    Ok(())
}

fn read_csv_rows<R, F>(
    mut rdr: csv::Reader<R>,
    trim: bool,
    row_buf: &mut Vec<CellValue>,
    callback: &mut F,
) -> Result<(), String>
where
    R: Read,
    F: FnMut(usize, &[CellValue]) -> bool,
{
    let mut record = csv::StringRecord::new();
    let mut r_idx = 0usize;
    loop {
        match rdr.read_record(&mut record) {
            Ok(true) => {
                row_buf.clear();
                row_buf.extend(
                    record
                        .iter()
                        .map(|field| CellValue::from_csv_field(field, trim)),
                );
                if !callback(r_idx, row_buf) {
                    break;
                }
                r_idx += 1;
            }
            Ok(false) => break,
            Err(e) => return Err(format!("CSV read error at row {}: {}", r_idx + 1, e)),
        }
    }
    Ok(())
}

fn collect_excel_sheet_info<RS: Read + Seek>(sheets: &mut Sheets<RS>) -> Vec<SheetInfo> {
    let names = sheets.sheet_names().to_vec();
    let mut info = Vec::with_capacity(names.len());
    for name in names {
        let row_count = match sheets.worksheet_range(&name) {
            Ok(range) => range.height(),
            Err(_) => 0,
        };
        info.push(SheetInfo { name, row_count });
    }
    info
}

impl WorkbookSource {
    #[cfg(feature = "desktop")]
    pub fn open(path: &Path) -> Result<Self, String> {
        if is_csv_or_tsv(path) {
            if !path.exists() {
                return Err(format!("File does not exist: {:?}", path));
            }
            Ok(WorkbookSource::CsvFile {
                path: path.to_path_buf(),
                delimiter: csv_delimiter_for(path),
            })
        } else {
            open_workbook_auto(path)
                .map(WorkbookSource::ExcelFile)
                .map_err(|e| format!("Open error: {}", e))
        }
    }

    pub fn open_bytes(filename: &str, bytes: Arc<[u8]>) -> Result<Self, String> {
        let stream = Cursor::new(bytes);
        if is_csv_or_tsv_name(filename) {
            Ok(WorkbookSource::CsvMemory {
                stream,
                delimiter: csv_delimiter_for_name(filename),
            })
        } else {
            open_workbook_auto_from_rs(stream)
                .map(WorkbookSource::ExcelMemory)
                .map_err(|e| format!("Open error: {}", e))
        }
    }

    pub fn sheet_names(&self) -> Vec<String> {
        match self {
            #[cfg(feature = "desktop")]
            WorkbookSource::ExcelFile(sheets) => sheets.sheet_names().to_vec(),
            WorkbookSource::ExcelMemory(sheets) => sheets.sheet_names().to_vec(),
            #[cfg(feature = "desktop")]
            WorkbookSource::CsvFile { .. } => vec!["CSV".to_string()],
            WorkbookSource::CsvMemory { .. } => vec!["CSV".to_string()],
        }
    }

    pub fn sheet_info(&mut self) -> Vec<SheetInfo> {
        match self {
            #[cfg(feature = "desktop")]
            WorkbookSource::ExcelFile(sheets) => collect_excel_sheet_info(sheets),
            WorkbookSource::ExcelMemory(sheets) => collect_excel_sheet_info(sheets),
            #[cfg(feature = "desktop")]
            WorkbookSource::CsvFile { .. } => {
                let mut count = 0usize;
                let _ = self.for_each_row("CSV", false, |_, _| {
                    count += 1;
                    true
                });
                vec![SheetInfo {
                    name: "CSV".to_string(),
                    row_count: count,
                }]
            }
            WorkbookSource::CsvMemory { .. } => {
                let mut count = 0usize;
                let _ = self.for_each_row("CSV", false, |_, _| {
                    count += 1;
                    true
                });
                vec![SheetInfo {
                    name: "CSV".to_string(),
                    row_count: count,
                }]
            }
        }
    }

    /// Streams rows from the specified sheet into `callback(row_idx, row_cells)`.
    /// Returning `false` from `callback` stops iteration early without reading
    /// remaining rows.
    pub fn for_each_row<F>(
        &mut self,
        sheet_name: &str,
        trim: bool,
        mut callback: F,
    ) -> Result<(), String>
    where
        F: FnMut(usize, &[CellValue]) -> bool,
    {
        let mut row_buf: Vec<CellValue> = Vec::new();
        match self {
            #[cfg(feature = "desktop")]
            WorkbookSource::ExcelFile(sheets) => {
                read_excel_rows(sheets, sheet_name, trim, &mut row_buf, &mut callback)
            }
            WorkbookSource::ExcelMemory(sheets) => {
                read_excel_rows(sheets, sheet_name, trim, &mut row_buf, &mut callback)
            }
            #[cfg(feature = "desktop")]
            WorkbookSource::CsvFile { path, delimiter } => {
                let rdr = csv::ReaderBuilder::new()
                    .has_headers(false)
                    .flexible(true)
                    .delimiter(*delimiter)
                    .from_path(path)
                    .map_err(|e| format!("CSV open error: {}", e))?;
                read_csv_rows(rdr, trim, &mut row_buf, &mut callback)
            }
            WorkbookSource::CsvMemory { stream, delimiter } => {
                stream
                    .seek(SeekFrom::Start(0))
                    .map_err(|e| format!("CSV seek error: {}", e))?;
                let rdr = csv::ReaderBuilder::new()
                    .has_headers(false)
                    .flexible(true)
                    .delimiter(*delimiter)
                    .from_reader(&mut *stream);
                read_csv_rows(rdr, trim, &mut row_buf, &mut callback)
            }
        }
    }
}

pub fn col_index_to_letters(mut idx: usize) -> String {
    let mut letters = Vec::new();
    loop {
        let rem = idx % 26;
        letters.push((b'A' + rem as u8) as char);
        if idx < 26 {
            break;
        }
        idx = idx / 26 - 1;
    }
    letters.into_iter().rev().collect()
}

/// Parses a column reference: either Excel column letters ("A", "AA") or 1-based
/// column number ("1", "2"), returning a 0-based column index.
pub fn parse_column_ref(spec: &str) -> Result<usize, String> {
    let trimmed = spec.trim();
    if trimmed.is_empty() {
        return Ok(0);
    }
    if trimmed.chars().all(|c| c.is_ascii_digit()) {
        let one_based = trimmed
            .parse::<usize>()
            .map_err(|_| format!("Invalid column number: '{}'", trimmed))?;
        if one_based == 0 {
            return Err("Column number must be 1 or greater (1 = Column A).".to_string());
        }
        return Ok(one_based - 1);
    }
    if trimmed.chars().all(|c| c.is_ascii_alphabetic()) {
        let mut idx = 0usize;
        for ch in trimmed.chars() {
            let val = (ch.to_ascii_uppercase() as u8 - b'A') as usize + 1;
            idx = idx
                .checked_mul(26)
                .and_then(|v| v.checked_add(val))
                .ok_or_else(|| format!("Column reference too large: '{}'", trimmed))?;
        }
        return Ok(idx - 1);
    }
    Err(format!(
        "Invalid column reference '{}'. Use a column letter (e.g. A, B, AA) or 1-based number (e.g. 1, 2).",
        trimmed
    ))
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SheetInfo {
    pub name: String,
    pub row_count: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct WorkbookInspection {
    pub sheet_names: Vec<String>,
    pub sheets: Vec<SheetInfo>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SheetPreview {
    pub sheet_name: String,
    pub rows: Vec<Vec<String>>,
    pub total_rows: usize,
}

impl WorkbookSource {
    pub fn preview_sheet(
        &mut self,
        sheet_name: &str,
        trim: bool,
        max_rows: usize,
    ) -> Result<SheetPreview, String> {
        let names = self.sheet_names();
        if names.is_empty() {
            return Err("No sheets found in workbook.".to_string());
        }
        let target = if sheet_name.trim().is_empty() {
            names[0].clone()
        } else if names.iter().any(|n| n == sheet_name) {
            sheet_name.to_string()
        } else {
            names[0].clone()
        };

        let mut rows: Vec<Vec<String>> = Vec::with_capacity(max_rows.min(64));
        let mut total_rows = 0usize;
        self.for_each_row(&target, trim, |_r_idx, row| {
            total_rows += 1;
            if rows.len() < max_rows {
                rows.push(row.iter().map(CellValue::to_display_string).collect());
            }
            true
        })?;

        Ok(SheetPreview {
            sheet_name: target,
            rows,
            total_rows,
        })
    }
}

/// Fast inspection for file lists (combiner): returns sheet names without
/// materializing every worksheet range.
pub fn inspect_sheet_names_bytes(filename: &str, bytes: &[u8]) -> Result<Vec<String>, String> {
    if is_csv_or_tsv_name(filename) {
        return Ok(vec!["(CSV)".to_string()]);
    }
    let arc: Arc<[u8]> = Arc::from(bytes);
    let source = WorkbookSource::open_bytes(filename, arc)?;
    Ok(source.sheet_names())
}

/// Full inspection (splitter): returns every sheet name and its row count.
pub fn inspect_workbook_bytes(filename: &str, bytes: &[u8]) -> Result<WorkbookInspection, String> {
    let arc: Arc<[u8]> = Arc::from(bytes);
    let mut source = WorkbookSource::open_bytes(filename, arc)?;
    let sheet_names = source.sheet_names();
    let sheets = source.sheet_info();
    Ok(WorkbookInspection {
        sheet_names,
        sheets,
    })
}

pub fn preview_sheet_bytes(
    filename: &str,
    bytes: &[u8],
    sheet_name: &str,
    max_rows: usize,
) -> Result<SheetPreview, String> {
    let arc: Arc<[u8]> = Arc::from(bytes);
    let mut source = WorkbookSource::open_bytes(filename, arc)?;
    source.preview_sheet(sheet_name, false, max_rows)
}

fn current_time_ms() -> u64 {
    #[cfg(target_arch = "wasm32")]
    {
        js_sys::Date::now() as u64
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        use std::sync::OnceLock;
        use std::time::Instant;
        static START: OnceLock<Instant> = OnceLock::new();
        START.get_or_init(Instant::now).elapsed().as_millis() as u64
    }
}

pub struct ProgressThrottler {
    interval_ms: u64,
    last_emit_ms: Option<u64>,
}

impl ProgressThrottler {
    pub fn new(interval_ms: u64) -> Self {
        Self {
            interval_ms,
            last_emit_ms: None,
        }
    }

    pub fn should_emit(&mut self) -> bool {
        let now = current_time_ms();
        match self.last_emit_ms {
            None => {
                self.last_emit_ms = Some(now);
                true
            }
            Some(prev) if now.saturating_sub(prev) >= self.interval_ms => {
                self.last_emit_ms = Some(now);
                true
            }
            _ => false,
        }
    }

    pub fn mark_emitted(&mut self) {
        self.last_emit_ms = Some(current_time_ms());
    }
}

use calamine::{open_workbook_auto, Data, Reader, Sheets};
use rust_xlsxwriter::{Format, Worksheet, XlsxError};
use std::fs::File;
use std::io::BufReader;
use std::path::{Path, PathBuf};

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
    Excel(Sheets<BufReader<File>>),
    Csv { path: PathBuf, delimiter: u8 },
}

impl WorkbookSource {
    pub fn open(path: &Path) -> Result<Self, String> {
        if is_csv_or_tsv(path) {
            if !path.exists() {
                return Err(format!("File does not exist: {:?}", path));
            }
            Ok(WorkbookSource::Csv {
                path: path.to_path_buf(),
                delimiter: csv_delimiter_for(path),
            })
        } else {
            open_workbook_auto(path)
                .map(WorkbookSource::Excel)
                .map_err(|e| format!("Open error: {}", e))
        }
    }

    pub fn sheet_names(&self) -> Vec<String> {
        match self {
            WorkbookSource::Excel(sheets) => sheets.sheet_names().to_vec(),
            WorkbookSource::Csv { .. } => vec!["CSV".to_string()],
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
            WorkbookSource::Excel(sheets) => {
                let range = sheets
                    .worksheet_range(sheet_name)
                    .map_err(|e| format!("Sheet error ('{}'): {}", sheet_name, e))?;
                for (r_idx, row) in range.rows().enumerate() {
                    row_buf.clear();
                    row_buf.extend(row.iter().map(|d| CellValue::from_calamine(d, trim)));
                    if !callback(r_idx, &row_buf) {
                        break;
                    }
                }
                Ok(())
            }
            WorkbookSource::Csv { path, delimiter } => {
                let mut rdr = csv::ReaderBuilder::new()
                    .has_headers(false)
                    .flexible(true)
                    .delimiter(*delimiter)
                    .from_path(path)
                    .map_err(|e| format!("CSV open error: {}", e))?;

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
                            if !callback(r_idx, &row_buf) {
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
        }
    }
}

use crate::config::{ColumnRule, RowFilterLogic, RowFilterOperator, RowFilterRule};
use calamine::{open_workbook_auto_from_rs, Data, Reader, Sheets};
use rust_xlsxwriter::{Format, Url, Workbook, Worksheet, XlsxError};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet, VecDeque};
use std::io::{Cursor, Read, Seek, SeekFrom};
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

    /// Detects strings representing numeric values with a leading zero (e.g. "00741",
    /// "01", "-012", "00.5"). Exact "0", "0.5", and "-0.5" are NOT leading-zero IDs.
    pub fn has_leading_zero_numeric(text: &str) -> bool {
        let s = text.trim();
        let s = s.strip_prefix(['+', '-']).unwrap_or(s);
        if s.len() < 2 {
            return false;
        }
        let bytes = s.as_bytes();
        if bytes[0] != b'0' || bytes[1] == b'.' {
            return false;
        }
        // Starts with '0' followed by a digit, and remaining chars are digits (optionally one '.')
        let mut seen_dot = false;
        for &b in &bytes[1..] {
            if b == b'.' {
                if seen_dot {
                    return false;
                }
                seen_dot = true;
            } else if !b.is_ascii_digit() {
                return false;
            }
        }
        true
    }

    /// Converts strict unambiguous ISO-8601 dates (`YYYY-MM-DD`, optionally
    /// `YYYY-MM-DD[ T]HH:MM:SS`) to `DD-MM-YYYY` (preserving time if present).
    /// Returns `None` if not a valid ISO-8601 date.
    pub fn try_format_iso_date_dmy(text: &str) -> Option<String> {
        let s = text.trim();
        if s.len() < 10 {
            return None;
        }
        let b = s.as_bytes();
        if b[4] != b'-' || b[7] != b'-' {
            return None;
        }
        let year_str = &s[0..4];
        let month_str = &s[5..7];
        let day_str = &s[8..10];
        if !year_str.bytes().all(|c| c.is_ascii_digit())
            || !month_str.bytes().all(|c| c.is_ascii_digit())
            || !day_str.bytes().all(|c| c.is_ascii_digit())
        {
            return None;
        }
        let year: u32 = year_str.parse().ok()?;
        let month: u32 = month_str.parse().ok()?;
        let day: u32 = day_str.parse().ok()?;
        if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || !(1..=31).contains(&day) {
            return None;
        }
        let max_day = match month {
            1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
            4 | 6 | 9 | 11 => 30,
            2 => {
                let leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
                if leap { 29 } else { 28 }
            }
            _ => return None,
        };
        if day > max_day {
            return None;
        }
        if s.len() == 10 {
            return Some(format!("{:02}-{:02}-{:04}", day, month, year));
        }
        let rest = &s[10..];
        let sep = rest.as_bytes()[0];
        if (sep == b' ' || sep == b'T') && rest.len() >= 9 {
            let t = &rest[1..9];
            let tb = t.as_bytes();
            if tb[2] == b':'
                && tb[5] == b':'
                && tb[0..2].iter().all(|c| c.is_ascii_digit())
                && tb[3..5].iter().all(|c| c.is_ascii_digit())
                && tb[6..8].iter().all(|c| c.is_ascii_digit())
                && (rest.len() == 9 || rest.as_bytes().get(9) == Some(&b'Z'))
            {
                return Some(format!("{:02}-{:02}-{:04} {}", day, month, year, t));
            }
        }
        None
    }

    /// Safe typed conversion for CSV string cells (E8):
    /// - Converts integers only if no leading zero and within exact 53-bit Excel precision.
    /// - Converts plain decimal floats only if no leading zero and finite.
    /// - Converts strict ISO-8601 dates to `DD-MM-YYYY` output format.
    pub fn from_csv_field_typed(field: &str, trim: bool, allow_numeric: bool) -> Self {
        let text = if trim { field.trim() } else { field };
        if text.is_empty() {
            return CellValue::Empty;
        }
        if let Some(dmy) = Self::try_format_iso_date_dmy(text) {
            return CellValue::DateTime(dmy);
        }
        if allow_numeric && !Self::has_leading_zero_numeric(text) {
            // Exact 53-bit integer range supported losslessly by Excel IEEE-754 floats
            const MAX_SAFE_INT: i64 = 9_007_199_254_740_991;
            let unsigned = text.strip_prefix(['+', '-']).unwrap_or(text);
            if !unsigned.is_empty() && unsigned.bytes().all(|b| b.is_ascii_digit()) {
                if let Ok(v) = text.parse::<i64>() {
                    if (-MAX_SAFE_INT..=MAX_SAFE_INT).contains(&v) {
                        return CellValue::Int(v);
                    }
                }
            } else if unsigned.contains('.')
                && unsigned.bytes().filter(|&b| b == b'.').count() == 1
                && unsigned
                    .bytes()
                    .all(|b| b.is_ascii_digit() || b == b'.')
                && unsigned != "."
            {
                if let Ok(v) = text.parse::<f64>() {
                    if v.is_finite() {
                        return CellValue::Float(v.to_bits());
                    }
                }
            }
        }
        CellValue::String(text.to_string())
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

/// Sanitizes an Excel worksheet name to <= 31 Unicode scalar values and guarantees
/// case-insensitive uniqueness within `used_lower`, appending `_2`, `_3`, etc.
/// Returns `(unique_sheet_name, was_truncated, was_deduplicated)`.
pub fn dedup_sheet_name_31(raw: &str, used_lower: &mut HashSet<String>) -> (String, bool, bool) {
    let invalid_chars = ['\\', '/', '?', '*', '[', ']', ':'];
    let sanitized: String = raw
        .chars()
        .map(|c| if invalid_chars.contains(&c) { '_' } else { c })
        .collect();
    let trimmed = sanitized.trim();
    let base = if trimmed.is_empty() { "Sheet1" } else { trimmed };
    let base_chars: Vec<char> = base.chars().collect();
    let was_truncated = base_chars.len() > 31;

    let first_candidate: String = base_chars.iter().take(31).collect();
    let first_key = first_candidate.to_lowercase();
    if used_lower.insert(first_key) {
        return (first_candidate, was_truncated, false);
    }

    let mut suffix_num = 2usize;
    loop {
        let suffix = format!("_{}", suffix_num);
        let suffix_len = suffix.chars().count();
        let prefix_len = 31usize.saturating_sub(suffix_len);
        let mut candidate: String = base_chars.iter().take(prefix_len).collect();
        candidate.push_str(&suffix);
        let key = candidate.to_lowercase();
        if used_lower.insert(key) {
            return (candidate, was_truncated, true);
        }
        suffix_num += 1;
    }
}

/// Streaming ring buffer that skips the last `skip_count` raw items without
/// loading the entire input stream into memory.
pub struct BottomSkipBuffer<T> {
    skip_count: usize,
    buf: VecDeque<T>,
}

impl<T> BottomSkipBuffer<T> {
    pub fn new(skip_count: usize) -> Self {
        Self {
            skip_count,
            buf: VecDeque::with_capacity(skip_count.min(256)),
        }
    }

    /// Pushes an incoming item and returns the oldest item ready for processing,
    /// or `None` while still filling the trailing window.
    pub fn push(&mut self, item: T) -> Option<T> {
        if self.skip_count == 0 {
            return Some(item);
        }
        self.buf.push_back(item);
        if self.buf.len() > self.skip_count {
            self.buf.pop_front()
        } else {
            None
        }
    }
}

fn parse_comparable_number(s: &str) -> Option<f64> {
    let trimmed = s.trim();
    if trimmed.is_empty() {
        return None;
    }
    trimmed.parse::<f64>().ok().filter(|v| v.is_finite())
}

fn eval_single_filter(cell: &CellValue, rule: &RowFilterRule) -> bool {
    let raw = cell.to_display_string();
    let target = rule.value.as_str();

    match rule.operator {
        RowFilterOperator::IsEmpty => raw.trim().is_empty(),
        RowFilterOperator::IsNotEmpty => !raw.trim().is_empty(),
        RowFilterOperator::Equals => {
            if rule.case_sensitive {
                raw == target
            } else {
                raw.eq_ignore_ascii_case(target)
            }
        }
        RowFilterOperator::NotEquals => {
            if rule.case_sensitive {
                raw != target
            } else {
                !raw.eq_ignore_ascii_case(target)
            }
        }
        RowFilterOperator::Contains => {
            if rule.case_sensitive {
                raw.contains(target)
            } else {
                raw.to_lowercase().contains(&target.to_lowercase())
            }
        }
        RowFilterOperator::NotContains => {
            if rule.case_sensitive {
                !raw.contains(target)
            } else {
                !raw.to_lowercase().contains(&target.to_lowercase())
            }
        }
        RowFilterOperator::StartsWith => {
            if rule.case_sensitive {
                raw.starts_with(target)
            } else {
                raw.to_lowercase().starts_with(&target.to_lowercase())
            }
        }
        RowFilterOperator::EndsWith => {
            if rule.case_sensitive {
                raw.ends_with(target)
            } else {
                raw.to_lowercase().ends_with(&target.to_lowercase())
            }
        }
        RowFilterOperator::GreaterThan
        | RowFilterOperator::LessThan
        | RowFilterOperator::GreaterOrEqual
        | RowFilterOperator::LessOrEqual => {
            let (Some(a), Some(b)) = (parse_comparable_number(&raw), parse_comparable_number(target))
            else {
                return false;
            };
            match rule.operator {
                RowFilterOperator::GreaterThan => a > b,
                RowFilterOperator::LessThan => a < b,
                RowFilterOperator::GreaterOrEqual => a >= b,
                RowFilterOperator::LessOrEqual => a <= b,
                _ => unreachable!(),
            }
        }
    }
}

/// Evaluates multiple row filters against the original source headers.
/// Returns `true` when the row should be KEPT.
pub fn matches_row_filters(
    headers: &[String],
    row: &[CellValue],
    rules: &[RowFilterRule],
    logic: RowFilterLogic,
) -> bool {
    let active_rules: Vec<&RowFilterRule> = rules
        .iter()
        .filter(|r| !r.column.trim().is_empty())
        .collect();
    if active_rules.is_empty() {
        return true;
    }

    let empty = CellValue::Empty;
    let mut header_map: HashMap<String, usize> = HashMap::with_capacity(headers.len());
    for (idx, h) in headers.iter().enumerate() {
        header_map.entry(h.trim().to_lowercase()).or_insert(idx);
    }

    let eval = |rule: &RowFilterRule| -> bool {
        let col_spec = rule.column.trim();
        let col_idx = header_map
            .get(&col_spec.to_lowercase())
            .copied()
            .or_else(|| parse_column_ref(col_spec).ok());
        let cell = col_idx.and_then(|i| row.get(i)).unwrap_or(&empty);
        eval_single_filter(cell, rule)
    };

    match logic {
        RowFilterLogic::And => active_rules.iter().all(|r| eval(r)),
        RowFilterLogic::Or => active_rules.iter().any(|r| eval(r)),
    }
}

/// Builds a map of kept column indices and their final (possibly renamed) headers.
pub fn build_column_projection(
    headers: &[String],
    rules: &[ColumnRule],
) -> (Vec<usize>, Vec<String>) {
    if rules.is_empty() {
        return ((0..headers.len()).collect(), headers.to_vec());
    }
    let mut rule_map: HashMap<String, &ColumnRule> = HashMap::with_capacity(rules.len());
    for r in rules {
        let key = r.source_name.trim().to_lowercase();
        if !key.is_empty() {
            rule_map.insert(key, r);
        }
    }
    let mut kept_indices = Vec::with_capacity(headers.len());
    let mut out_headers = Vec::with_capacity(headers.len());
    for (idx, h) in headers.iter().enumerate() {
        if let Some(rule) = rule_map.get(&h.trim().to_lowercase()) {
            if rule.drop {
                continue;
            }
            let final_name = if rule.rename_to.trim().is_empty() {
                h.clone()
            } else {
                rule.rename_to.trim().to_string()
            };
            kept_indices.push(idx);
            out_headers.push(final_name);
        } else {
            kept_indices.push(idx);
            out_headers.push(h.clone());
        }
    }
    (kept_indices, out_headers)
}

/// Applies a previously computed column projection to a data row.
pub fn project_row(row: &[CellValue], kept_indices: &[usize], out_buf: &mut Vec<CellValue>) {
    out_buf.clear();
    out_buf.reserve(kept_indices.len());
    for &idx in kept_indices {
        out_buf.push(row.get(idx).cloned().unwrap_or(CellValue::Empty));
    }
}

/// Applies CSV typed conversion (E8) to a row using optional per-column leading-zero guards.
pub fn apply_csv_typing_to_row(
    row: &[CellValue],
    blocked_cols: &HashSet<usize>,
    out_buf: &mut Vec<CellValue>,
) {
    out_buf.clear();
    out_buf.reserve(row.len());
    for (c_idx, cell) in row.iter().enumerate() {
        if let CellValue::String(s) = cell {
            let allow_numeric = !blocked_cols.contains(&c_idx);
            out_buf.push(CellValue::from_csv_field_typed(s, false, allow_numeric));
        } else {
            out_buf.push(cell.clone());
        }
    }
}

/// Scans a CSV source to find columns that contain at least one leading-zero numeric
/// string (e.g. "00741") after the header row. Used when `only_convert_columns_without_leading_zeros`
/// is enabled (E8).
pub fn detect_csv_leading_zero_columns(
    source: &mut WorkbookSource,
    sheet_name: &str,
    header_abs_idx: usize,
    trim: bool,
) -> (HashSet<usize>, Vec<String>) {
    let mut blocked: HashSet<usize> = HashSet::new();
    let mut headers: Vec<String> = Vec::new();
    let _ = source.for_each_row(sheet_name, trim, |r_idx, row| {
        if r_idx == header_abs_idx {
            headers = row
                .iter()
                .enumerate()
                .map(|(i, c)| {
                    let s = c.to_display_string();
                    if s.trim().is_empty() {
                        format!("Column_{}", i + 1)
                    } else {
                        s.trim().to_string()
                    }
                })
                .collect();
            return true;
        }
        if r_idx < header_abs_idx {
            return true;
        }
        for (c_idx, cell) in row.iter().enumerate() {
            if blocked.contains(&c_idx) {
                continue;
            }
            if let CellValue::String(s) = cell {
                if CellValue::has_leading_zero_numeric(s) {
                    blocked.insert(c_idx);
                }
            }
        }
        true
    });
    let mut blocked_names: Vec<String> = blocked
        .iter()
        .map(|&idx| {
            headers
                .get(idx)
                .cloned()
                .unwrap_or_else(|| format!("Column {}", col_index_to_letters(idx)))
        })
        .collect();
    blocked_names.sort();
    (blocked, blocked_names)
}

#[derive(Debug, Clone)]
pub struct IndexSheetEntry {
    pub tab_name: String,
    pub source_label: String,
    pub row_count: usize,
}

/// Populates a pre-created Index/Summary worksheet (tab 0) with clickable Excel
/// internal hyperlinks, source labels, row counts, and a bold total row.
pub fn write_index_sheet(
    workbook: &mut Workbook,
    index_sheet_name: &str,
    entries: &[IndexSheetEntry],
    style_headers: bool,
) {
    let Ok(ws) = workbook.worksheet_from_name(index_sheet_name) else {
        return;
    };
    let header_fmt = if style_headers {
        Some(Format::new().set_bold())
    } else {
        None
    };
    let link_fmt = Format::new().set_font_color(rust_xlsxwriter::Color::RGB(0x2563EB)).set_underline(rust_xlsxwriter::FormatUnderline::Single);
    let bold_fmt = Format::new().set_bold();

    let headers = ["Tab Name", "Source", "Data Rows"];
    for (c, h) in headers.iter().enumerate() {
        if let Some(fmt) = header_fmt.as_ref() {
            let _ = ws.write_string_with_format(0, c as u16, *h, fmt);
        } else {
            let _ = ws.write_string(0, c as u16, *h);
        }
    }

    let mut max_tab_len = headers[0].len();
    let mut max_src_len = headers[1].len();
    let mut total_rows = 0usize;

    for (idx, entry) in entries.iter().enumerate() {
        let row = (idx + 1) as u32;
        let escaped = entry.tab_name.replace('\'', "''");
        let target = format!("internal:'{}'!A1", escaped);
        let url = Url::new(&target).set_text(&entry.tab_name);
        if ws.write_url_with_format(row, 0, url, &link_fmt).is_err() {
            let _ = ws.write_string(row, 0, &entry.tab_name);
        }
        let _ = ws.write_string(row, 1, &entry.source_label);
        let _ = ws.write_number(row, 2, entry.row_count as f64);

        max_tab_len = max_tab_len.max(entry.tab_name.len());
        max_src_len = max_src_len.max(entry.source_label.len());
        total_rows += entry.row_count;
    }

    let total_row = (entries.len() + 1) as u32;
    let _ = ws.write_string_with_format(total_row, 0, "Total", &bold_fmt);
    let _ = ws.write_string_with_format(
        total_row,
        1,
        format!("{} tabs", entries.len()),
        &bold_fmt,
    );
    let _ = ws.write_number_with_format(total_row, 2, total_rows as f64, &bold_fmt);

    if style_headers {
        let _ = ws.set_column_width(0, (max_tab_len + 4).clamp(14, 40) as f64);
        let _ = ws.set_column_width(1, (max_src_len + 4).clamp(16, 60) as f64);
        let _ = ws.set_column_width(2, 14.0);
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
    #[serde(default)]
    pub has_more: bool,
    #[serde(default)]
    pub total_cols: usize,
}

impl WorkbookSource {
    pub fn preview_sheet(
        &mut self,
        sheet_name: &str,
        trim: bool,
        max_rows: usize,
    ) -> Result<SheetPreview, String> {
        self.preview_sheet_bounded(sheet_name, trim, max_rows, 50, true)
    }

    pub fn preview_sheet_bounded(
        &mut self,
        sheet_name: &str,
        trim: bool,
        max_rows: usize,
        max_cols: usize,
        count_total_rows: bool,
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

        let mut rows: Vec<Vec<String>> = Vec::with_capacity(max_rows.min(128));
        let mut total_rows = 0usize;
        let mut has_more = false;
        let mut total_cols = 0usize;
        let col_cap = max_cols.max(1);

        self.for_each_row(&target, trim, |_r_idx, row| {
            total_rows += 1;
            total_cols = total_cols.max(row.len());
            if rows.len() < max_rows {
                rows.push(
                    row.iter()
                        .take(col_cap)
                        .map(CellValue::to_display_string)
                        .collect(),
                );
                true
            } else {
                has_more = true;
                count_total_rows
            }
        })?;

        Ok(SheetPreview {
            sheet_name: target,
            rows,
            total_rows,
            has_more,
            total_cols,
        })
    }

    /// Reads only the requested header row (stops immediately after reading it).
    pub fn read_header_row(
        &mut self,
        sheet_name: &str,
        header_abs_idx: usize,
        trim: bool,
    ) -> Result<Vec<String>, String> {
        let names = self.sheet_names();
        if names.is_empty() {
            return Ok(Vec::new());
        }
        let target = if sheet_name.trim().is_empty() || !names.iter().any(|n| n == sheet_name) {
            names[0].clone()
        } else {
            sheet_name.to_string()
        };

        let mut out = Vec::new();
        self.for_each_row(&target, trim, |r_idx, row| {
            if r_idx == header_abs_idx {
                out = row
                    .iter()
                    .enumerate()
                    .map(|(i, c)| {
                        let s = c.to_display_string();
                        if s.trim().is_empty() {
                            format!("Column_{}", i + 1)
                        } else {
                            s.trim().to_string()
                        }
                    })
                    .collect();
                return false;
            }
            r_idx < header_abs_idx
        })?;
        Ok(out)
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

pub fn preview_sheet_bytes_bounded(
    filename: &str,
    bytes: &[u8],
    sheet_name: &str,
    max_rows: usize,
    max_cols: usize,
    fast_mode: bool,
) -> Result<SheetPreview, String> {
    let arc: Arc<[u8]> = Arc::from(bytes);
    let mut source = WorkbookSource::open_bytes(filename, arc)?;
    source.preview_sheet_bounded(sheet_name, false, max_rows, max_cols, !fast_mode)
}

pub fn read_header_row_bytes(
    filename: &str,
    bytes: &[u8],
    sheet_name: &str,
    header_abs_idx: usize,
    trim: bool,
) -> Result<Vec<String>, String> {
    let arc: Arc<[u8]> = Arc::from(bytes);
    let mut source = WorkbookSource::open_bytes(filename, arc)?;
    source.read_header_row(sheet_name, header_abs_idx, trim)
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

use crate::common::{sanitize_sheet_name_31, CellValue, ProgressThrottler, WorkbookSource};
use crate::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode};
use chrono::Local;
use rust_xlsxwriter::{Format, Workbook, Worksheet};
use serde::Serialize;
use std::collections::{HashMap, HashSet};
use std::io::{self, Write};
use std::sync::Arc;

#[cfg(feature = "desktop")]
use crossbeam_channel::Sender;
#[cfg(feature = "desktop")]
use std::fs::{self, File};
#[cfg(feature = "desktop")]
use std::path::{Path, PathBuf};
#[cfg(feature = "desktop")]
use std::sync::atomic::{AtomicBool, Ordering};

#[cfg(feature = "desktop")]
#[derive(Debug, Clone)]
pub enum CombineProgress {
    FileStarted {
        index: usize,
        total: usize,
        filename: String,
    },
    FileCompleted {
        index: usize,
        total: usize,
        filename: String,
        rows_added: usize,
    },
    FileFailed {
        filename: String,
        error: String,
    },
    Warning {
        message: String,
    },
    Finished {
        total_rows: usize,
        output_path: PathBuf,
        failed_files: Vec<(String, String)>,
        warnings: Vec<String>,
    },
    Cancelled,
    FatalError {
        error: String,
    },
}

#[derive(Debug, Clone, Serialize)]
#[serde(tag = "type")]
pub enum CombineEvent {
    FileStarted {
        index: usize,
        total: usize,
        filename: String,
    },
    RowProgress {
        index: usize,
        total: usize,
        filename: String,
        rows_processed: usize,
    },
    FileCompleted {
        index: usize,
        total: usize,
        filename: String,
        rows_added: usize,
    },
    FileFailed {
        filename: String,
        error: String,
    },
    Warning {
        message: String,
    },
    Cancelled,
}

pub struct MemoryFileInput {
    pub name: String,
    pub bytes: Vec<u8>,
}

pub struct CombineMemoryOutput {
    pub filename: String,
    pub bytes: Vec<u8>,
    pub total_rows: usize,
    pub failed_files: Vec<(String, String)>,
    pub warnings: Vec<String>,
}

trait CombineInputProvider {
    fn len(&self) -> usize;
    fn file_name(&self, idx: usize) -> &str;
    fn open(&self, idx: usize) -> Result<WorkbookSource, String>;
}

struct MemoryInputsProvider(Vec<(String, Arc<[u8]>)>);

impl CombineInputProvider for MemoryInputsProvider {
    fn len(&self) -> usize {
        self.0.len()
    }
    fn file_name(&self, idx: usize) -> &str {
        &self.0[idx].0
    }
    fn open(&self, idx: usize) -> Result<WorkbookSource, String> {
        WorkbookSource::open_bytes(&self.0[idx].0, Arc::clone(&self.0[idx].1))
    }
}

struct PullBytesProvider<'a, R>
where
    R: Fn(usize) -> Result<Vec<u8>, String>,
{
    names: &'a [String],
    reader: R,
}

impl<'a, R> CombineInputProvider for PullBytesProvider<'a, R>
where
    R: Fn(usize) -> Result<Vec<u8>, String>,
{
    fn len(&self) -> usize {
        self.names.len()
    }
    fn file_name(&self, idx: usize) -> &str {
        &self.names[idx]
    }
    fn open(&self, idx: usize) -> Result<WorkbookSource, String> {
        let bytes = (self.reader)(idx)?;
        WorkbookSource::open_bytes(&self.names[idx], Arc::from(bytes))
    }
}

#[cfg(feature = "desktop")]
struct PathInputsProvider(Vec<(PathBuf, String)>);

#[cfg(feature = "desktop")]
impl CombineInputProvider for PathInputsProvider {
    fn len(&self) -> usize {
        self.0.len()
    }
    fn file_name(&self, idx: usize) -> &str {
        &self.0[idx].1
    }
    fn open(&self, idx: usize) -> Result<WorkbookSource, String> {
        WorkbookSource::open(&self.0[idx].0)
    }
}

struct ChunkForwardWriter<'a> {
    buf: Vec<u8>,
    on_chunk: &'a mut dyn FnMut(&[u8]) -> Result<(), String>,
}

impl<'a> ChunkForwardWriter<'a> {
    const CHUNK_CAP: usize = 64 * 1024;

    fn new(on_chunk: &'a mut dyn FnMut(&[u8]) -> Result<(), String>) -> Self {
        Self {
            buf: Vec::with_capacity(Self::CHUNK_CAP),
            on_chunk,
        }
    }

    fn flush_buf(&mut self) -> io::Result<()> {
        if !self.buf.is_empty() {
            (self.on_chunk)(&self.buf).map_err(io::Error::other)?;
            self.buf.clear();
        }
        Ok(())
    }
}

impl<'a> Write for ChunkForwardWriter<'a> {
    fn write(&mut self, data: &[u8]) -> io::Result<usize> {
        self.buf.extend_from_slice(data);
        if self.buf.len() >= Self::CHUNK_CAP {
            self.flush_buf()?;
        }
        Ok(data.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        self.flush_buf()
    }
}

enum SinkTarget<'a> {
    #[cfg(feature = "desktop")]
    File(&'a Path),
    Memory,
    CsvStream(&'a mut dyn FnMut(&[u8]) -> Result<(), String>),
}

pub const DEFAULT_COMBINE_FILENAME_STEM: &str = "Combined_Output";

pub fn is_default_combine_filename(name: &str) -> bool {
    let trimmed = name.trim().to_lowercase();
    trimmed.is_empty()
        || trimmed == "combined_output"
        || trimmed == "combined_output.xlsx"
        || trimmed == "combined_output.csv"
}

fn file_stem_from_name(name: &str) -> &str {
    let base = name
        .rsplit(['/', '\\'])
        .next()
        .unwrap_or(name);
    match base.rfind('.') {
        Some(idx) if idx > 0 => &base[..idx],
        _ => base,
    }
}

fn is_filename_delimiter(c: char) -> bool {
    c.is_whitespace() || matches!(c, '_' | '-' | '.' | ',' | ';' | '(' | ')' | '[' | ']' | '{' | '}')
}

fn tokenize_stem(stem: &str) -> Vec<String> {
    stem.trim_matches(|c: char| c.is_whitespace() || matches!(c, '_' | '-'))
        .split(is_filename_delimiter)
        .map(|s| s.trim_matches(|c: char| c.is_whitespace() || matches!(c, '_' | '-')))
        .filter(|s| !s.is_empty())
        .map(|s| s.to_string())
        .collect()
}

fn has_combined_prefix(stem: &str) -> bool {
    let trimmed = stem.trim_start_matches(|c: char| c.is_whitespace() || matches!(c, '_' | '-'));
    let lower = trimmed.to_lowercase();
    if lower == "combined" {
        return true;
    }
    if let Some(rest) = lower.strip_prefix("combined") {
        if let Some(first) = rest.chars().next() {
            return first.is_whitespace() || matches!(first, '_' | '-');
        }
    }
    false
}

fn strip_leading_combined_tokens(tokens: &[String]) -> Vec<String> {
    let mut start = 0;
    while start < tokens.len() && tokens[start].eq_ignore_ascii_case("combined") {
        start += 1;
    }
    tokens[start..].to_vec()
}

fn is_default_combined_output_tokens(tokens: &[String]) -> bool {
    tokens.len() == 1 && tokens[0].eq_ignore_ascii_case("output")
}

/// Suggests a default combine output filename of the form `"Combined <common tokens>.<ext>"`.
///
/// - Case-insensitive token matching preserving original casing from the first effective file.
/// - Preserves common token order across all effective files (respecting duplicate counts).
/// - Ignores very short accidental tokens (length < 2) when matching across multiple files.
/// - Strips leading/trailing `_`, `-`, and spaces.
/// - Prevents existing `Combined*` output files from skewing the common text.
/// - Falls back to `"Combined_Output.<ext>"` when no common text remains.
pub fn suggest_combine_filename(filenames: &[String], format: OutputFormat) -> String {
    let ext = match format {
        OutputFormat::Xlsx => ".xlsx",
        OutputFormat::Csv => ".csv",
    };
    let fallback = format!("{}{}", DEFAULT_COMBINE_FILENAME_STEM, ext);

    if filenames.is_empty() {
        return fallback;
    }

    let parsed: Vec<(bool, Vec<String>)> = filenames
        .iter()
        .map(|name| {
            let stem = file_stem_from_name(name);
            let is_combined = has_combined_prefix(stem);
            let tokens = tokenize_stem(stem);
            (is_combined, tokens)
        })
        .filter(|(_, tokens)| !tokens.is_empty())
        .collect();

    if parsed.is_empty() {
        return fallback;
    }

    let non_combined_count = parsed.iter().filter(|(is_c, _)| !*is_c).count();

    let effective: Vec<Vec<String>> = if non_combined_count >= 2 {
        parsed
            .into_iter()
            .filter(|(is_c, _)| !*is_c)
            .map(|(_, tokens)| tokens)
            .collect()
    } else if non_combined_count == 1 {
        parsed
            .into_iter()
            .filter_map(|(is_c, tokens)| {
                if !is_c {
                    return Some(tokens);
                }
                let stripped = strip_leading_combined_tokens(&tokens);
                if stripped.is_empty() || is_default_combined_output_tokens(&stripped) {
                    None
                } else {
                    Some(stripped)
                }
            })
            .collect()
    } else {
        parsed
            .into_iter()
            .map(|(_, tokens)| strip_leading_combined_tokens(&tokens))
            .filter(|tokens| !tokens.is_empty() && !is_default_combined_output_tokens(tokens))
            .collect()
    };

    if effective.is_empty() {
        return fallback;
    }

    let common_tokens: Vec<String> = if effective.len() == 1 {
        effective[0].clone()
    } else {
        let mut remaining: HashMap<String, usize> = HashMap::new();
        for tok in &effective[0] {
            if tok.chars().count() >= 2 {
                *remaining.entry(tok.to_lowercase()).or_insert(0) += 1;
            }
        }

        for tokens in &effective[1..] {
            let mut counts: HashMap<String, usize> = HashMap::new();
            for tok in tokens {
                if tok.chars().count() >= 2 {
                    *counts.entry(tok.to_lowercase()).or_insert(0) += 1;
                }
            }
            remaining.retain(|k, v| {
                if let Some(&other) = counts.get(k) {
                    *v = (*v).min(other);
                    *v > 0
                } else {
                    false
                }
            });
            if remaining.is_empty() {
                break;
            }
        }

        let mut ordered = Vec::new();
        for tok in &effective[0] {
            if tok.chars().count() < 2 {
                continue;
            }
            let key = tok.to_lowercase();
            if let Some(count) = remaining.get_mut(&key) {
                if *count > 0 {
                    ordered.push(tok.clone());
                    *count -= 1;
                }
            }
        }
        ordered
    };

    let joined = common_tokens
        .join(" ")
        .trim_matches(|c: char| c.is_whitespace() || matches!(c, '_' | '-'))
        .to_string();

    if joined.is_empty() {
        fallback
    } else {
        format!("Combined {}{}", joined, ext)
    }
}

pub fn resolve_combine_filename(filename_template: &str, format: OutputFormat) -> String {
    let now = Local::now();
    let date_str = now.format("%Y-%m-%d").to_string();
    let datetime_str = now.format("%Y-%m-%d_%H-%M-%S").to_string();

    let clean = if filename_template.trim().is_empty() {
        DEFAULT_COMBINE_FILENAME_STEM
    } else {
        filename_template.trim()
    };

    let mut out = clean
        .replace("{date}", &date_str)
        .replace("{datetime}", &datetime_str);

    let ext = match format {
        OutputFormat::Xlsx => ".xlsx",
        OutputFormat::Csv => ".csv",
    };

    if !out.to_lowercase().ends_with(ext) {
        out.push_str(ext);
    }
    out
}

fn determine_sheets_for_file(sheet_names: &[String], config: &AppConfig) -> Vec<String> {
    if sheet_names.is_empty() {
        return Vec::new();
    }
    match &config.sheet_mode {
        SheetMode::AllSheets => sheet_names.to_vec(),
        SheetMode::SelectedSubset(subset) => {
            if subset.is_empty() {
                vec![sheet_names[0].clone()]
            } else {
                sheet_names
                    .iter()
                    .filter(|s| subset.contains(s))
                    .cloned()
                    .collect()
            }
        }
        SheetMode::SpecificByName(spec) => {
            let spec_trim = spec.trim();
            if spec_trim.is_empty() {
                vec![sheet_names[0].clone()]
            } else if let Ok(idx) = spec_trim.parse::<usize>() {
                if idx < sheet_names.len() {
                    vec![sheet_names[idx].clone()]
                } else {
                    vec![sheet_names[0].clone()]
                }
            } else if let Some(found) = sheet_names.iter().find(|s| s.eq_ignore_ascii_case(spec_trim))
            {
                vec![found.clone()]
            } else {
                vec![sheet_names[0].clone()]
            }
        }
        SheetMode::FirstOnly => {
            let sel = config.sheet_selector.trim();
            if !sel.is_empty() {
                if let Ok(idx) = sel.parse::<usize>() {
                    if idx < sheet_names.len() {
                        return vec![sheet_names[idx].clone()];
                    }
                } else if let Some(found) = sheet_names.iter().find(|s| s.eq_ignore_ascii_case(sel))
                {
                    return vec![found.clone()];
                }
            }
            vec![sheet_names[0].clone()]
        }
    }
}

fn header_name_for_cell(cell: &CellValue, col_idx: usize) -> String {
    let text = cell.to_display_string();
    if text.trim().is_empty() {
        format!("Column_{}", col_idx + 1)
    } else {
        text
    }
}

enum CsvWriterTarget<'a> {
    #[cfg(feature = "desktop")]
    File(csv::Writer<File>),
    Memory(csv::Writer<Vec<u8>>),
    Stream(csv::Writer<ChunkForwardWriter<'a>>),
}

enum CombineSink<'a> {
    Xlsx {
        workbook: Workbook,
        sheet_name: String,
        header_fmt: Option<Format>,
        col_max_len: Vec<usize>,
        current_row: u32,
        style_headers: bool,
    },
    Csv {
        writer: CsvWriterTarget<'a>,
        record_buf: Vec<String>,
    },
}

impl<'a> CombineSink<'a> {
    fn new(
        format: OutputFormat,
        target: SinkTarget<'a>,
        sheet_name: &str,
        style_headers: bool,
    ) -> Result<Self, String> {
        match format {
            OutputFormat::Xlsx => {
                let mut workbook = Workbook::new();
                let safe_sheet = sanitize_sheet_name_31(sheet_name);
                workbook
                    .add_worksheet()
                    .set_name(&safe_sheet)
                    .map_err(|e| format!("Failed to create worksheet '{}': {}", safe_sheet, e))?;

                let header_fmt = if style_headers {
                    Some(Format::new().set_bold())
                } else {
                    None
                };

                Ok(CombineSink::Xlsx {
                    workbook,
                    sheet_name: safe_sheet,
                    header_fmt,
                    col_max_len: Vec::new(),
                    current_row: 0,
                    style_headers,
                })
            }
            OutputFormat::Csv => {
                let writer = match target {
                    #[cfg(feature = "desktop")]
                    SinkTarget::File(output_filepath) => {
                        let w = csv::Writer::from_path(output_filepath).map_err(|e| {
                            format!(
                                "Failed to create output CSV file {:?}: {}",
                                output_filepath, e
                            )
                        })?;
                        CsvWriterTarget::File(w)
                    }
                    SinkTarget::Memory => {
                        CsvWriterTarget::Memory(csv::Writer::from_writer(Vec::new()))
                    }
                    SinkTarget::CsvStream(cb) => {
                        CsvWriterTarget::Stream(csv::Writer::from_writer(ChunkForwardWriter::new(cb)))
                    }
                };
                Ok(CombineSink::Csv {
                    writer,
                    record_buf: Vec::new(),
                })
            }
        }
    }

    fn update_col_len(col_max_len: &mut Vec<usize>, col: usize, len: usize) {
        if col >= col_max_len.len() {
            col_max_len.resize(col + 1, 0);
        }
        if len > col_max_len[col] {
            col_max_len[col] = len;
        }
    }

    fn xlsx_worksheet<'b>(workbook: &'b mut Workbook, sheet_name: &str) -> &'b mut Worksheet {
        workbook
            .worksheet_from_name(sheet_name)
            .expect("worksheet was created in CombineSink::new")
    }

    fn write_header(&mut self, headers: &[String]) {
        match self {
            CombineSink::Xlsx {
                workbook,
                sheet_name,
                header_fmt,
                col_max_len,
                current_row,
                ..
            } => {
                let ws = Self::xlsx_worksheet(workbook, sheet_name);
                for (col_idx, h_name) in headers.iter().enumerate() {
                    let col = col_idx as u16;
                    if let Some(fmt) = header_fmt.as_ref() {
                        let _ = ws.write_string_with_format(*current_row, col, h_name, fmt);
                    } else {
                        let _ = ws.write_string(*current_row, col, h_name);
                    }
                    Self::update_col_len(col_max_len, col_idx, h_name.len());
                }
                *current_row += 1;
            }
            CombineSink::Csv { writer, .. } => match writer {
                #[cfg(feature = "desktop")]
                CsvWriterTarget::File(w) => {
                    let _ = w.write_record(headers);
                }
                CsvWriterTarget::Memory(w) => {
                    let _ = w.write_record(headers);
                }
                CsvWriterTarget::Stream(w) => {
                    let _ = w.write_record(headers);
                }
            },
        }
    }

    fn write_data_row(
        &mut self,
        source_file: Option<&str>,
        source_sheet: Option<&str>,
        cells: &[CellValue],
    ) {
        match self {
            CombineSink::Xlsx {
                workbook,
                sheet_name,
                col_max_len,
                current_row,
                ..
            } => {
                let ws = Self::xlsx_worksheet(workbook, sheet_name);
                let row = *current_row;
                let mut col_out = 0usize;

                if let Some(f) = source_file {
                    let _ = ws.write_string(row, col_out as u16, f);
                    Self::update_col_len(col_max_len, col_out, f.len());
                    col_out += 1;
                }
                if let Some(s) = source_sheet {
                    let _ = ws.write_string(row, col_out as u16, s);
                    Self::update_col_len(col_max_len, col_out, s.len());
                    col_out += 1;
                }

                for (offset, cell) in cells.iter().enumerate() {
                    let actual_col = col_out + offset;
                    let _ = cell.write_to_sheet(ws, row, actual_col as u16, None);
                    Self::update_col_len(col_max_len, actual_col, cell.display_len());
                }
                *current_row += 1;
            }
            CombineSink::Csv { writer, record_buf } => {
                record_buf.clear();
                if let Some(f) = source_file {
                    record_buf.push(f.to_string());
                }
                if let Some(s) = source_sheet {
                    record_buf.push(s.to_string());
                }
                for cell in cells {
                    record_buf.push(cell.to_display_string());
                }
                match writer {
                    #[cfg(feature = "desktop")]
                    CsvWriterTarget::File(w) => {
                        let _ = w.write_record(record_buf.iter());
                    }
                    CsvWriterTarget::Memory(w) => {
                        let _ = w.write_record(record_buf.iter());
                    }
                    CsvWriterTarget::Stream(w) => {
                        let _ = w.write_record(record_buf.iter());
                    }
                }
            }
        }
    }

    fn finish(self, dest_path: Option<&std::path::Path>) -> Result<Option<Vec<u8>>, String> {
        match self {
            CombineSink::Xlsx {
                mut workbook,
                sheet_name,
                col_max_len,
                style_headers,
                ..
            } => {
                if style_headers {
                    let ws = Self::xlsx_worksheet(&mut workbook, &sheet_name);
                    for (col_idx, &max_len) in col_max_len.iter().enumerate() {
                        let width = (max_len + 3).clamp(10, 60) as f64;
                        let _ = ws.set_column_width(col_idx as u16, width);
                    }
                }
                #[cfg(feature = "desktop")]
                if let Some(output_filepath) = dest_path {
                    workbook.save(output_filepath).map_err(|e| {
                        format!(
                            "Failed to save output Excel file {:?}: {}",
                            output_filepath, e
                        )
                    })?;
                    return Ok(None);
                }
                #[cfg(not(feature = "desktop"))]
                let _ = dest_path;

                let buf = workbook
                    .save_to_buffer()
                    .map_err(|e| format!("Failed to build output Excel buffer: {}", e))?;
                Ok(Some(buf))
            }
            CombineSink::Csv { writer, .. } => match writer {
                #[cfg(feature = "desktop")]
                CsvWriterTarget::File(mut w) => {
                    w.flush().map_err(|e| format!("Failed to flush CSV file: {}", e))?;
                    Ok(None)
                }
                CsvWriterTarget::Memory(mut w) => {
                    w.flush()
                        .map_err(|e| format!("Failed to flush CSV buffer: {}", e))?;
                    let buf = w
                        .into_inner()
                        .map_err(|e| format!("Failed to finalize CSV buffer: {}", e))?;
                    Ok(Some(buf))
                }
                CsvWriterTarget::Stream(mut w) => {
                    w.flush()
                        .map_err(|e| format!("Failed to flush CSV stream: {}", e))?;
                    Ok(Some(Vec::new()))
                }
            },
        }
    }
}

enum CoreOutcome {
    Finished {
        total_rows: usize,
        bytes: Option<Vec<u8>>,
        failed_files: Vec<(String, String)>,
        warnings: Vec<String>,
    },
    Cancelled,
}

fn combine_core<'a, P: CombineInputProvider>(
    inputs: &P,
    config: &AppConfig,
    sink_target: SinkTarget<'a>,
    dest_path: Option<&std::path::Path>,
    is_cancelled: &dyn Fn() -> bool,
    on_event: &mut dyn FnMut(CombineEvent),
) -> Result<CoreOutcome, String> {
    let total_files = inputs.len();
    if total_files == 0 {
        return Err("No input files selected.".to_string());
    }

    let h_rel_idx = config.header_row_no.saturating_sub(1);
    let header_abs_idx = config.exclude_top_rows.saturating_add(h_rel_idx);

    let mut canonical_headers: Vec<String> = Vec::new();
    let mut canonical_header_map: HashMap<String, usize> = HashMap::new();
    let mut warnings: Vec<String> = Vec::new();
    let mut base_headers_set: Option<HashSet<String>> = None;

    // --- PASS 1: Header Discovery & Union (opens one file at a time, drops immediately) ---
    if config.alignment_strategy == AlignmentStrategy::ByHeaderName {
        for idx in 0..total_files {
            if is_cancelled() {
                on_event(CombineEvent::Cancelled);
                return Ok(CoreOutcome::Cancelled);
            }

            let file_name = inputs.file_name(idx);
            let mut source = match inputs.open(idx) {
                Ok(s) => s,
                Err(_) => continue,
            };

            let sheet_names = source.sheet_names();
            let target_sheets = determine_sheets_for_file(&sheet_names, config);

            for sheet_name in target_sheets {
                let mut found_header: Option<Vec<CellValue>> = None;
                let _ = source.for_each_row(&sheet_name, config.trim_whitespace, |r_idx, row| {
                    if r_idx == header_abs_idx {
                        found_header = Some(row.to_vec());
                        return false; // Stop early without reading rest of sheet
                    }
                    r_idx < header_abs_idx
                });

                if let Some(h_row) = found_header {
                    let mut this_headers_set = HashSet::with_capacity(h_row.len());
                    for (c_idx, cell) in h_row.iter().enumerate() {
                        let header_name = header_name_for_cell(cell, c_idx);
                        let lower = header_name.to_lowercase();
                        this_headers_set.insert(lower.clone());

                        if !canonical_header_map.contains_key(&lower) {
                            let new_idx = canonical_headers.len();
                            canonical_headers.push(header_name);
                            canonical_header_map.insert(lower, new_idx);
                        }
                    }

                    if let Some(ref base_set) = base_headers_set {
                        let missing_count = base_set.difference(&this_headers_set).count();
                        let added_count = this_headers_set.difference(base_set).count();

                        if (missing_count > 0 || added_count > 0) && config.warn_on_mismatched_columns
                        {
                            let warn_msg = format!(
                                "Column mismatch in '{}' sheet '{}': {} missing, {} new columns",
                                file_name, sheet_name, missing_count, added_count
                            );
                            warnings.push(warn_msg.clone());
                            on_event(CombineEvent::Warning { message: warn_msg });
                        }
                    } else {
                        base_headers_set = Some(this_headers_set);
                    }
                }
            }
            // `source` and any underlying input buffer are dropped here before reading the next file
        }
    }

    // --- PASS 2: Streaming Output Writing ---
    let sheet_name = if config.combined_sheet_name.trim().is_empty() {
        "Combined"
    } else {
        config.combined_sheet_name.trim()
    };

    let mut sink = CombineSink::new(
        config.output_format,
        sink_target,
        sheet_name,
        config.style_headers,
    )?;

    let mut failed_files = Vec::new();
    let mut total_data_rows_written = 0usize;
    let mut header_written = false;
    let mut seen_rows: HashSet<Vec<CellValue>> = HashSet::new();
    let mut aligned_buf: Vec<CellValue> = Vec::new();
    let mut throttler = ProgressThrottler::new(65);

    for file_idx in 0..total_files {
        if is_cancelled() {
            on_event(CombineEvent::Cancelled);
            return Ok(CoreOutcome::Cancelled);
        }

        let file_name = inputs.file_name(file_idx).to_string();

        if total_files <= 25 || throttler.should_emit() {
            on_event(CombineEvent::FileStarted {
                index: file_idx + 1,
                total: total_files,
                filename: file_name.clone(),
            });
            throttler.mark_emitted();
        }

        let mut source = match inputs.open(file_idx) {
            Ok(s) => s,
            Err(err_str) => {
                failed_files.push((file_name.clone(), err_str.clone()));
                on_event(CombineEvent::FileFailed {
                    filename: file_name,
                    error: err_str,
                });
                continue;
            }
        };

        let sheet_names = source.sheet_names();
        if sheet_names.is_empty() {
            let err_str = "No sheets found in workbook".to_string();
            failed_files.push((file_name.clone(), err_str.clone()));
            on_event(CombineEvent::FileFailed {
                filename: file_name,
                error: err_str,
            });
            continue;
        }

        let target_sheets = determine_sheets_for_file(&sheet_names, config);
        let mut file_rows_added = 0usize;

        for sheet_curr in target_sheets {
            let mut col_mapping: Vec<Option<usize>> = Vec::new();
            let mut has_mapping = false;

            let res = source.for_each_row(&sheet_curr, config.trim_whitespace, |r_idx, row| {
                if is_cancelled() {
                    return false;
                }

                if r_idx < header_abs_idx {
                    return true;
                }

                if r_idx == header_abs_idx {
                    if !header_written {
                        let mut full_headers = Vec::new();
                        if config.add_source_column {
                            full_headers.push("Source_File".to_string());
                        }
                        if config.add_source_sheet_column {
                            full_headers.push("Source_Sheet".to_string());
                        }
                        if config.alignment_strategy == AlignmentStrategy::ByHeaderName
                            && !canonical_headers.is_empty()
                        {
                            full_headers.extend(canonical_headers.iter().cloned());
                        } else {
                            for (c_idx, cell) in row.iter().enumerate() {
                                full_headers.push(header_name_for_cell(cell, c_idx));
                            }
                        }
                        sink.write_header(&full_headers);
                        header_written = true;
                    }

                    if config.alignment_strategy == AlignmentStrategy::ByHeaderName {
                        col_mapping = row
                            .iter()
                            .enumerate()
                            .map(|(orig_idx, cell)| {
                                let h_name = header_name_for_cell(cell, orig_idx);
                                canonical_header_map.get(&h_name.to_lowercase()).copied()
                            })
                            .collect();
                        has_mapping = true;
                    }
                    return true;
                }

                // Data row (after header_abs_idx)
                if config.skip_empty_rows && row.iter().all(|c| c.is_empty()) {
                    return true;
                }

                let src_file = if config.add_source_column {
                    Some(file_name.as_str())
                } else {
                    None
                };
                let src_sheet = if config.add_source_sheet_column {
                    Some(sheet_curr.as_str())
                } else {
                    None
                };

                if config.alignment_strategy == AlignmentStrategy::ByHeaderName
                    && !canonical_headers.is_empty()
                    && has_mapping
                {
                    aligned_buf.clear();
                    aligned_buf.resize(canonical_headers.len(), CellValue::Empty);
                    for (orig_c_idx, cell) in row.iter().enumerate() {
                        if let Some(target_idx) = col_mapping.get(orig_c_idx).copied().flatten() {
                            if target_idx < aligned_buf.len() {
                                aligned_buf[target_idx] = cell.clone();
                            }
                        }
                    }

                    if config.deduplicate_rows {
                        if seen_rows.contains(&aligned_buf) {
                            return true;
                        }
                        seen_rows.insert(aligned_buf.clone());
                    }

                    sink.write_data_row(src_file, src_sheet, &aligned_buf);
                } else {
                    if config.deduplicate_rows {
                        if seen_rows.contains(row) {
                            return true;
                        }
                        seen_rows.insert(row.to_vec());
                    }

                    sink.write_data_row(src_file, src_sheet, row);
                }

                file_rows_added += 1;
                total_data_rows_written += 1;

                if (file_rows_added & 0x7FF) == 0 && throttler.should_emit() {
                    on_event(CombineEvent::RowProgress {
                        index: file_idx + 1,
                        total: total_files,
                        filename: file_name.clone(),
                        rows_processed: file_rows_added,
                    });
                }

                true
            });

            if is_cancelled() {
                on_event(CombineEvent::Cancelled);
                return Ok(CoreOutcome::Cancelled);
            }

            if let Err(err_str) = res {
                let warn = format!("{}: {}", file_name, err_str);
                warnings.push(warn.clone());
                on_event(CombineEvent::Warning { message: warn });
            }
        }

        on_event(CombineEvent::FileCompleted {
            index: file_idx + 1,
            total: total_files,
            filename: file_name,
            rows_added: file_rows_added,
        });
        throttler.mark_emitted();
        // `source` is dropped here before opening the next file
    }

    let bytes = sink.finish(dest_path)?;
    Ok(CoreOutcome::Finished {
        total_rows: total_data_rows_written,
        bytes,
        failed_files,
        warnings,
    })
}

pub fn run_combine_in_memory<C, F>(
    files: Vec<MemoryFileInput>,
    config: &AppConfig,
    is_cancelled: C,
    mut on_event: F,
) -> Result<Option<CombineMemoryOutput>, String>
where
    C: Fn() -> bool,
    F: FnMut(CombineEvent),
{
    let filename = resolve_combine_filename(&config.output_filename, config.output_format);
    let provider = MemoryInputsProvider(
        files
            .into_iter()
            .map(|f| (f.name, Arc::from(f.bytes)))
            .collect(),
    );

    match combine_core(
        &provider,
        config,
        SinkTarget::Memory,
        None,
        &is_cancelled,
        &mut on_event,
    )? {
        CoreOutcome::Cancelled => Ok(None),
        CoreOutcome::Finished {
            total_rows,
            bytes,
            failed_files,
            warnings,
        } => Ok(Some(CombineMemoryOutput {
            filename,
            bytes: bytes.unwrap_or_default(),
            total_rows,
            failed_files,
            warnings,
        })),
    }
}

pub fn run_combine_with_reader<R, C, F>(
    names: &[String],
    config: &AppConfig,
    read_file: R,
    is_cancelled: C,
    mut on_event: F,
    on_csv_chunk: Option<&mut dyn FnMut(&[u8]) -> Result<(), String>>,
) -> Result<Option<CombineMemoryOutput>, String>
where
    R: Fn(usize) -> Result<Vec<u8>, String>,
    C: Fn() -> bool,
    F: FnMut(CombineEvent),
{
    let filename = resolve_combine_filename(&config.output_filename, config.output_format);
    let provider = PullBytesProvider {
        names,
        reader: read_file,
    };

    let sink_target = match (config.output_format, on_csv_chunk) {
        (OutputFormat::Csv, Some(cb)) => SinkTarget::CsvStream(cb),
        _ => SinkTarget::Memory,
    };

    match combine_core(
        &provider,
        config,
        sink_target,
        None,
        &is_cancelled,
        &mut on_event,
    )? {
        CoreOutcome::Cancelled => Ok(None),
        CoreOutcome::Finished {
            total_rows,
            bytes,
            failed_files,
            warnings,
        } => Ok(Some(CombineMemoryOutput {
            filename,
            bytes: bytes.unwrap_or_default(),
            total_rows,
            failed_files,
            warnings,
        })),
    }
}

#[cfg(feature = "desktop")]
pub fn run_combine(
    files: Vec<PathBuf>,
    config: AppConfig,
    progress_tx: Sender<CombineProgress>,
    cancel_flag: Arc<AtomicBool>,
) {
    if files.is_empty() {
        let _ = progress_tx.send(CombineProgress::FatalError {
            error: "No input files selected.".to_string(),
        });
        return;
    }

    let out_dir = if config.output_folder.trim().is_empty() {
        files[0]
            .parent()
            .unwrap_or_else(|| Path::new("."))
            .to_path_buf()
    } else {
        PathBuf::from(&config.output_folder)
    };

    if !out_dir.exists() {
        if let Err(e) = fs::create_dir_all(&out_dir) {
            let _ = progress_tx.send(CombineProgress::FatalError {
                error: format!("Cannot create output directory {:?}: {}", out_dir, e),
            });
            return;
        }
    }

    let out_filename = resolve_combine_filename(&config.output_filename, config.output_format);
    let output_filepath = out_dir.join(&out_filename);

    // Collision & lock check
    if output_filepath.exists() {
        if let Err(e) = fs::OpenOptions::new().write(true).open(&output_filepath) {
            let _ = progress_tx.send(CombineProgress::FatalError {
                error: format!(
                    "Output file is locked or open in Excel/another program: {:?} ({})",
                    output_filepath, e
                ),
            });
            return;
        }
    }

    let provider = PathInputsProvider(
        files
            .into_iter()
            .enumerate()
            .map(|(idx, path)| {
                let name = path
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_else(|| format!("file_{}", idx + 1));
                (path, name)
            })
            .collect(),
    );

    let mut forward_event = |ev: CombineEvent| {
        let msg = match ev {
            CombineEvent::FileStarted {
                index,
                total,
                filename,
            } => CombineProgress::FileStarted {
                index,
                total,
                filename,
            },
            CombineEvent::RowProgress { .. } => return,
            CombineEvent::FileCompleted {
                index,
                total,
                filename,
                rows_added,
            } => CombineProgress::FileCompleted {
                index,
                total,
                filename,
                rows_added,
            },
            CombineEvent::FileFailed { filename, error } => {
                CombineProgress::FileFailed { filename, error }
            }
            CombineEvent::Warning { message } => CombineProgress::Warning { message },
            CombineEvent::Cancelled => CombineProgress::Cancelled,
        };
        let _ = progress_tx.send(msg);
    };

    let is_cancelled = || cancel_flag.load(Ordering::Relaxed);

    match combine_core(
        &provider,
        &config,
        SinkTarget::File(&output_filepath),
        Some(&output_filepath),
        &is_cancelled,
        &mut forward_event,
    ) {
        Ok(CoreOutcome::Cancelled) => {}
        Ok(CoreOutcome::Finished {
            total_rows,
            failed_files,
            warnings,
            ..
        }) => {
            if config.auto_open_output {
                let _ = open::that(&out_dir);
            }
            let _ = progress_tx.send(CombineProgress::Finished {
                total_rows,
                output_path: output_filepath,
                failed_files,
                warnings,
            });
        }
        Err(error) => {
            let _ = progress_tx.send(CombineProgress::FatalError { error });
        }
    }
}

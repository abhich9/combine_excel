use crate::common::{
    apply_csv_typing_to_row, build_column_projection, dedup_sheet_name_31,
    detect_csv_leading_zero_columns, is_csv_or_tsv_name, matches_row_filters, project_row,
    sanitize_sheet_name_31, write_index_sheet, BottomSkipBuffer, CellValue, IndexSheetEntry,
    ProgressThrottler, WorkbookSource,
};
use crate::config::{
    AlignmentStrategy, AppConfig, CombineOutputLayout, OutputFormat, SeparateTabsGrouping,
    SheetMode, UniqueIdMode,
};
use chrono::Local;
use rust_xlsxwriter::{Format, Workbook, Worksheet};
use serde::{Deserialize, Serialize};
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

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct FileIdMapping {
    pub filename: String,
    pub unique_id: String,
    pub suggested_tab_name: String,
    pub was_disambiguated: bool,
    pub was_truncated: bool,
    pub regex_matched: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct UniqueIdExtractionResult {
    pub mappings: Vec<FileIdMapping>,
    pub regex_error: Option<String>,
}

fn compute_common_token_counts(parsed: &[(bool, Vec<String>)]) -> HashMap<String, usize> {
    let non_combined_count = parsed.iter().filter(|(is_c, _)| !*is_c).count();
    let effective: Vec<Vec<String>> = if non_combined_count >= 2 {
        parsed
            .iter()
            .filter(|(is_c, _)| !*is_c)
            .map(|(_, tokens)| tokens.clone())
            .collect()
    } else if non_combined_count == 1 {
        parsed
            .iter()
            .filter_map(|(is_c, tokens)| {
                if !*is_c {
                    return Some(tokens.clone());
                }
                let stripped = strip_leading_combined_tokens(tokens);
                if stripped.is_empty() || is_default_combined_output_tokens(&stripped) {
                    None
                } else {
                    Some(stripped)
                }
            })
            .collect()
    } else {
        parsed
            .iter()
            .map(|(_, tokens)| strip_leading_combined_tokens(tokens))
            .filter(|tokens| !tokens.is_empty() && !is_default_combined_output_tokens(tokens))
            .collect()
    };

    if effective.len() < 2 {
        return HashMap::new();
    }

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
    remaining
}

/// Extracts a unique identifier for each input filename using the selected mode:
/// - `AutoDistinctTokens`: exact complement of `suggest_combine_filename` (subtracts shared tokens).
/// - `FirstToken` / `LastToken`: picks first/last token of the cleaned stem.
/// - `TokenIndex`: 1-based from start when positive, or from end when negative (e.g. -1 = last).
/// - `Regex`: uses capture group 1 if present, else full match; falls back to cleaned stem if no match or invalid regex.
pub fn extract_unique_ids(
    filenames: &[String],
    mode: UniqueIdMode,
    token_index: i32,
    regex_pattern: &str,
) -> UniqueIdExtractionResult {
    let parsed: Vec<(bool, Vec<String>)> = filenames
        .iter()
        .map(|name| {
            let stem = file_stem_from_name(name);
            (has_combined_prefix(stem), tokenize_stem(stem))
        })
        .collect();

    let common_counts = if mode == UniqueIdMode::AutoDistinctTokens {
        compute_common_token_counts(&parsed)
    } else {
        HashMap::new()
    };

    let (compiled_regex, regex_error) = if mode == UniqueIdMode::Regex {
        let pat = regex_pattern.trim();
        if pat.is_empty() {
            (None, None)
        } else {
            match regex_lite::Regex::new(pat) {
                Ok(re) => (Some(re), None),
                Err(e) => (None, Some(format!("Invalid regex: {}", e))),
            }
        }
    } else {
        (None, None)
    };

    let mut used_ids: HashMap<String, usize> = HashMap::new();
    let mut used_tabs: HashSet<String> = HashSet::new();
    let mut mappings = Vec::with_capacity(filenames.len());

    for (idx, filename) in filenames.iter().enumerate() {
        let stem = file_stem_from_name(filename);
        let tokens = &parsed[idx].1;
        let fallback_stem = if tokens.is_empty() {
            format!("File {}", idx + 1)
        } else {
            tokens.join(" ")
        };

        let mut regex_matched = true;
        let raw_id = match mode {
            UniqueIdMode::AutoDistinctTokens => {
                if tokens.is_empty() {
                    fallback_stem.clone()
                } else if common_counts.is_empty() {
                    fallback_stem.clone()
                } else {
                    let mut to_strip = common_counts.clone();
                    let mut diff = Vec::new();
                    for tok in tokens {
                        let key = tok.to_lowercase();
                        if tok.chars().count() >= 2 {
                            if let Some(cnt) = to_strip.get_mut(&key) {
                                if *cnt > 0 {
                                    *cnt -= 1;
                                    continue;
                                }
                            }
                        }
                        diff.push(tok.clone());
                    }
                    let joined = diff
                        .join(" ")
                        .trim_matches(|c: char| c.is_whitespace() || matches!(c, '_' | '-'))
                        .to_string();
                    if joined.is_empty() {
                        fallback_stem.clone()
                    } else {
                        joined
                    }
                }
            }
            UniqueIdMode::FirstToken => tokens
                .first()
                .cloned()
                .unwrap_or_else(|| fallback_stem.clone()),
            UniqueIdMode::LastToken => tokens
                .last()
                .cloned()
                .unwrap_or_else(|| fallback_stem.clone()),
            UniqueIdMode::TokenIndex => {
                let picked = if token_index > 0 {
                    tokens.get((token_index as usize).saturating_sub(1))
                } else if token_index < 0 {
                    let from_end = token_index.unsigned_abs() as usize;
                    if from_end <= tokens.len() {
                        tokens.get(tokens.len() - from_end)
                    } else {
                        None
                    }
                } else {
                    tokens.first()
                };
                picked.cloned().unwrap_or_else(|| fallback_stem.clone())
            }
            UniqueIdMode::Regex => {
                if let Some(ref re) = compiled_regex {
                    if let Some(caps) = re.captures(stem) {
                        let m = caps.get(1).or_else(|| caps.get(0));
                        let val = m
                            .map(|m| {
                                m.as_str()
                                    .trim_matches(|c: char| {
                                        c.is_whitespace() || matches!(c, '_' | '-')
                                    })
                                    .to_string()
                            })
                            .unwrap_or_default();
                        if val.is_empty() {
                            regex_matched = false;
                            fallback_stem.clone()
                        } else {
                            val
                        }
                    } else {
                        regex_matched = false;
                        fallback_stem.clone()
                    }
                } else {
                    regex_matched = regex_pattern.trim().is_empty();
                    fallback_stem.clone()
                }
            }
        };

        let id_key = raw_id.to_lowercase();
        let entry = used_ids.entry(id_key).or_insert(0);
        *entry += 1;
        let (unique_id, was_disambiguated) = if *entry == 1 {
            (raw_id.clone(), false)
        } else {
            (format!("{} ({})", raw_id, *entry), true)
        };

        let (suggested_tab_name, was_truncated, tab_dedup) =
            dedup_sheet_name_31(&raw_id, &mut used_tabs);

        mappings.push(FileIdMapping {
            filename: filename.clone(),
            unique_id,
            suggested_tab_name,
            was_disambiguated: was_disambiguated || tab_dedup,
            was_truncated,
            regex_matched,
        });
    }

    UniqueIdExtractionResult {
        mappings,
        regex_error,
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct OutputTabPreview {
    pub tab_name: String,
    pub headers: Vec<String>,
    pub rows: Vec<Vec<String>>,
    pub source_count: usize,
    pub has_more: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct CombineOutputPreview {
    pub output_filename: String,
    pub output_layout: CombineOutputLayout,
    pub tabs: Vec<OutputTabPreview>,
    pub total_tabs: usize,
    pub warnings: Vec<String>,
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
        index_sheet_name: Option<String>,
        index_entries: Vec<IndexSheetEntry>,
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
        create_initial_sheet: bool,
        index_sheet_name: Option<String>,
    ) -> Result<Self, String> {
        match format {
            OutputFormat::Xlsx => {
                let mut workbook = Workbook::new();
                if let Some(ref idx_name) = index_sheet_name {
                    workbook
                        .add_worksheet()
                        .set_name(idx_name)
                        .map_err(|e| format!("Failed to create index worksheet '{}': {}", idx_name, e))?;
                }
                let safe_sheet = if create_initial_sheet {
                    let s = sanitize_sheet_name_31(sheet_name);
                    workbook
                        .add_worksheet()
                        .set_name(&s)
                        .map_err(|e| format!("Failed to create worksheet '{}': {}", s, e))?;
                    s
                } else {
                    String::new()
                };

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
                    index_sheet_name,
                    index_entries: Vec::new(),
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

    fn flush_current_sheet_widths(&mut self) {
        if let CombineSink::Xlsx {
            workbook,
            sheet_name,
            col_max_len,
            style_headers,
            ..
        } = self
        {
            if *style_headers && !sheet_name.is_empty() {
                if let Ok(ws) = workbook.worksheet_from_name(sheet_name) {
                    for (col_idx, &max_len) in col_max_len.iter().enumerate() {
                        let width = (max_len + 3).clamp(10, 60) as f64;
                        let _ = ws.set_column_width(col_idx as u16, width);
                    }
                }
            }
            col_max_len.clear();
        }
    }

    fn start_new_sheet(&mut self, next_sheet_name: &str) -> Result<(), String> {
        self.flush_current_sheet_widths();
        if let CombineSink::Xlsx {
            workbook,
            sheet_name,
            current_row,
            ..
        } = self
        {
            workbook
                .add_worksheet()
                .set_name(next_sheet_name)
                .map_err(|e| format!("Failed to create worksheet '{}': {}", next_sheet_name, e))?;
            *sheet_name = next_sheet_name.to_string();
            *current_row = 0;
        }
        Ok(())
    }

    fn record_index_entry(&mut self, tab_name: String, source_label: String, row_count: usize) {
        if let CombineSink::Xlsx { index_entries, .. } = self {
            index_entries.push(IndexSheetEntry {
                tab_name,
                source_label,
                row_count,
            });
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
            .expect("worksheet was created in CombineSink")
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
        unique_id: Option<&str>,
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
                if let Some(uid) = unique_id {
                    let _ = ws.write_string(row, col_out as u16, uid);
                    Self::update_col_len(col_max_len, col_out, uid.len());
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
                if let Some(uid) = unique_id {
                    record_buf.push(uid.to_string());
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

    fn finish(mut self, dest_path: Option<&std::path::Path>) -> Result<Option<Vec<u8>>, String> {
        self.flush_current_sheet_widths();
        match self {
            CombineSink::Xlsx {
                mut workbook,
                style_headers,
                index_sheet_name,
                index_entries,
                ..
            } => {
                if let Some(idx_name) = index_sheet_name.as_deref() {
                    write_index_sheet(&mut workbook, idx_name, &index_entries, style_headers);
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

fn build_meta_header_prefix(config: &AppConfig) -> Vec<String> {
    let mut prefix = Vec::new();
    if config.add_source_column {
        prefix.push("Source_File".to_string());
    }
    if config.add_source_sheet_column {
        prefix.push("Source_Sheet".to_string());
    }
    if config.add_unique_id_column {
        let col_name = config.unique_id_column_name.trim();
        prefix.push(if col_name.is_empty() {
            "File_ID".to_string()
        } else {
            col_name.to_string()
        });
    }
    prefix
}

fn tab_base_name_for_entry(
    file_name: &str,
    unique_id: &str,
    sheet_name: &str,
    include_sheet_suffix: bool,
    use_unique_id: bool,
) -> String {
    let base = if use_unique_id {
        unique_id.to_string()
    } else {
        let stem = file_stem_from_name(file_name);
        let tokens = tokenize_stem(stem);
        if tokens.is_empty() {
            stem.to_string()
        } else {
            tokens.join(" ")
        }
    };
    if include_sheet_suffix {
        format!("{}_{}", base, sheet_name)
    } else {
        base
    }
}

fn header_vec_from_row(row: &[CellValue]) -> Vec<String> {
    row.iter()
        .enumerate()
        .map(|(c_idx, cell)| header_name_for_cell(cell, c_idx))
        .collect()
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

    if config.output_layout == CombineOutputLayout::SeparateTabs
        && config.output_format == OutputFormat::Csv
    {
        return Err(
            "Separate tabs layout requires XLSX output format. Switch Output Format to XLSX or Output Layout to Single Sheet."
                .to_string(),
        );
    }

    let h_rel_idx = config.header_row_no.saturating_sub(1);
    let header_abs_idx = config.exclude_top_rows.saturating_add(h_rel_idx);

    let all_names: Vec<String> = (0..total_files)
        .map(|i| inputs.file_name(i).to_string())
        .collect();

    let needs_uid = config.add_unique_id_column
        || (config.output_layout == CombineOutputLayout::SeparateTabs
            && config.use_unique_id_for_tab_names);

    let uid_result = if needs_uid {
        Some(extract_unique_ids(
            &all_names,
            config.unique_id_mode,
            config.unique_id_token_index,
            &config.unique_id_regex,
        ))
    } else {
        None
    };

    let mut warnings: Vec<String> = Vec::new();
    if let Some(ref res) = uid_result {
        if let Some(ref re_err) = res.regex_error {
            warnings.push(re_err.clone());
            on_event(CombineEvent::Warning {
                message: re_err.clone(),
            });
        }
    }

    let meta_prefix = build_meta_header_prefix(config);
    let is_separate_tabs = config.output_layout == CombineOutputLayout::SeparateTabs
        && config.output_format == OutputFormat::Xlsx;

    // --- PASS 1: Header Discovery & Union (SingleSheet + ByHeaderName only) ---
    let mut canonical_headers: Vec<String> = Vec::new();
    let mut canonical_header_map: HashMap<String, usize> = HashMap::new();
    let mut base_headers_set: Option<HashSet<String>> = None;

    if !is_separate_tabs && config.alignment_strategy == AlignmentStrategy::ByHeaderName {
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
                        return false;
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
        }
    }

    // --- PASS 2: Streaming Output Writing ---
    let mut used_tab_names: HashSet<String> = HashSet::new();
    let index_sheet_name = if is_separate_tabs && config.add_index_sheet {
        let (idx_name, _, _) = dedup_sheet_name_31("Index", &mut used_tab_names);
        Some(idx_name)
    } else {
        None
    };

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
        !is_separate_tabs,
        index_sheet_name,
    )?;

    let mut failed_files = Vec::new();
    let mut total_data_rows_written = 0usize;
    let mut header_written = false;
    let mut seen_rows: HashSet<Vec<CellValue>> = HashSet::new();
    let mut aligned_buf: Vec<CellValue> = Vec::new();
    let mut typed_buf: Vec<CellValue> = Vec::new();
    let mut projected_buf: Vec<CellValue> = Vec::new();
    let mut throttler = ProgressThrottler::new(65);

    // Precompute global column projection for SingleSheet + ByHeaderName
    let global_union_projection = if !is_separate_tabs
        && config.alignment_strategy == AlignmentStrategy::ByHeaderName
        && !canonical_headers.is_empty()
    {
        Some(build_column_projection(&canonical_headers, &config.column_rules))
    } else {
        None
    };

    for file_idx in 0..total_files {
        if is_cancelled() {
            on_event(CombineEvent::Cancelled);
            return Ok(CoreOutcome::Cancelled);
        }

        let file_name = inputs.file_name(file_idx).to_string();
        let file_uid = uid_result
            .as_ref()
            .and_then(|r| r.mappings.get(file_idx))
            .map(|m| m.unique_id.as_str())
            .unwrap_or(file_name.as_str());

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
        let is_csv = is_csv_or_tsv_name(&file_name);
        let mut file_rows_added = 0usize;

        // Per-file tab state when SeparateTabs + PerFile
        let mut file_tab_created = false;
        let mut current_tab_name = String::new();
        let mut current_tab_rows = 0usize;
        let mut current_tab_source = String::new();
        let mut per_file_header_written = false;

        if is_separate_tabs && config.separate_tabs_grouping == SeparateTabsGrouping::PerFile {
            let raw_tab = tab_base_name_for_entry(
                &file_name,
                file_uid,
                "",
                false,
                config.use_unique_id_for_tab_names,
            );
            let (unique_tab, _, _) = dedup_sheet_name_31(&raw_tab, &mut used_tab_names);
            sink.start_new_sheet(&unique_tab)?;
            current_tab_name = unique_tab;
            current_tab_source = file_name.clone();
            current_tab_rows = 0;
            file_tab_created = true;
            if config.deduplicate_rows {
                seen_rows.clear();
            }
        }

        let include_sheet_suffix = target_sheets.len() > 1
            || !matches!(config.sheet_mode, SheetMode::FirstOnly);

        for sheet_curr in &target_sheets {
            // Optional leading-zero scan for CSV files when E8 typed conversion is enabled
            let blocked_csv_cols: HashSet<usize> = if is_csv
                && config.parse_csv_types
                && config.only_convert_columns_without_leading_zeros
            {
                let (blocked, blocked_names) = detect_csv_leading_zero_columns(
                    &mut source,
                    sheet_curr,
                    header_abs_idx,
                    config.trim_whitespace,
                );
                if !blocked_names.is_empty() {
                    let warn = format!(
                        "CSV type conversion skipped for leading-zero column(s) in '{}': {}",
                        file_name,
                        blocked_names.join(", ")
                    );
                    warnings.push(warn.clone());
                    on_event(CombineEvent::Warning { message: warn });
                }
                blocked
            } else {
                HashSet::new()
            };

            if is_separate_tabs
                && config.separate_tabs_grouping == SeparateTabsGrouping::PerFileAndSheet
            {
                let raw_tab = tab_base_name_for_entry(
                    &file_name,
                    file_uid,
                    sheet_curr,
                    include_sheet_suffix,
                    config.use_unique_id_for_tab_names,
                );
                let (unique_tab, _, _) = dedup_sheet_name_31(&raw_tab, &mut used_tab_names);
                sink.start_new_sheet(&unique_tab)?;
                current_tab_name = unique_tab;
                current_tab_source = if include_sheet_suffix {
                    format!("{} [{}]", file_name, sheet_curr)
                } else {
                    file_name.clone()
                };
                current_tab_rows = 0;
                per_file_header_written = false;
                if config.deduplicate_rows {
                    seen_rows.clear();
                }
            }

            let mut col_mapping: Vec<Option<usize>> = Vec::new();
            let mut has_mapping = false;
            let mut source_headers: Vec<String> = Vec::new();
            let mut local_projection: Option<(Vec<usize>, Vec<String>)> = None;
            let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
                BottomSkipBuffer::new(config.exclude_bottom_rows);

            let res = source.for_each_row(sheet_curr, config.trim_whitespace, |r_idx, row| {
                if is_cancelled() {
                    return false;
                }

                if r_idx < header_abs_idx {
                    return true;
                }

                if r_idx == header_abs_idx {
                    source_headers = header_vec_from_row(row);

                    if is_separate_tabs {
                        if !per_file_header_written {
                            let (kept, renamed) =
                                build_column_projection(&source_headers, &config.column_rules);
                            let mut full_headers = meta_prefix.clone();
                            full_headers.extend(renamed.iter().cloned());
                            sink.write_header(&full_headers);
                            local_projection = Some((kept, renamed));
                            per_file_header_written = true;
                        } else {
                            let (kept, renamed) =
                                build_column_projection(&source_headers, &config.column_rules);
                            local_projection = Some((kept, renamed));
                        }
                    } else {
                        if !header_written {
                            let mut full_headers = meta_prefix.clone();
                            if let Some((_, ref renamed)) = global_union_projection {
                                full_headers.extend(renamed.iter().cloned());
                            } else {
                                let (kept, renamed) =
                                    build_column_projection(&source_headers, &config.column_rules);
                                full_headers.extend(renamed.iter().cloned());
                                local_projection = Some((kept, renamed));
                            }
                            sink.write_header(&full_headers);
                            header_written = true;
                        } else if global_union_projection.is_none() {
                            local_projection = Some(build_column_projection(
                                &source_headers,
                                &config.column_rules,
                            ));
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
                    }
                    return true;
                }

                // Buffer trailing rows when exclude_bottom_rows > 0 (E1)
                let Some(active_row) = bottom_buf.push(row.to_vec()) else {
                    return true;
                };

                // Skip empty rows
                if config.skip_empty_rows && active_row.iter().all(|c| c.is_empty()) {
                    return true;
                }

                // Apply safe CSV typed parsing (E8) before filtering/writing
                let row_ref: &[CellValue] = if is_csv && config.parse_csv_types {
                    apply_csv_typing_to_row(&active_row, &blocked_csv_cols, &mut typed_buf);
                    &typed_buf
                } else {
                    &active_row
                };

                // Evaluate multiple row filters against original source headers (E9)
                if !config.row_filters.is_empty()
                    && !matches_row_filters(
                        &source_headers,
                        row_ref,
                        &config.row_filters,
                        config.row_filter_logic,
                    )
                {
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
                let uid_val = if config.add_unique_id_column {
                    Some(file_uid)
                } else {
                    None
                };

                let final_cells: &[CellValue] = if !is_separate_tabs
                    && config.alignment_strategy == AlignmentStrategy::ByHeaderName
                    && !canonical_headers.is_empty()
                    && has_mapping
                {
                    aligned_buf.clear();
                    aligned_buf.resize(canonical_headers.len(), CellValue::Empty);
                    for (orig_c_idx, cell) in row_ref.iter().enumerate() {
                        if let Some(target_idx) = col_mapping.get(orig_c_idx).copied().flatten() {
                            if target_idx < aligned_buf.len() {
                                aligned_buf[target_idx] = cell.clone();
                            }
                        }
                    }
                    if let Some((ref kept, _)) = global_union_projection {
                        if kept.len() != canonical_headers.len() {
                            project_row(&aligned_buf, kept, &mut projected_buf);
                            &projected_buf
                        } else {
                            &aligned_buf
                        }
                    } else {
                        &aligned_buf
                    }
                } else if let Some((ref kept, _)) = local_projection {
                    if !config.column_rules.is_empty() {
                        project_row(row_ref, kept, &mut projected_buf);
                        &projected_buf
                    } else {
                        row_ref
                    }
                } else {
                    row_ref
                };

                if config.deduplicate_rows {
                    if seen_rows.contains(final_cells) {
                        return true;
                    }
                    seen_rows.insert(final_cells.to_vec());
                }

                sink.write_data_row(src_file, src_sheet, uid_val, final_cells);

                file_rows_added += 1;
                current_tab_rows += 1;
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

            if is_separate_tabs
                && config.separate_tabs_grouping == SeparateTabsGrouping::PerFileAndSheet
            {
                sink.record_index_entry(
                    current_tab_name.clone(),
                    current_tab_source.clone(),
                    current_tab_rows,
                );
            }
        }

        if is_separate_tabs
            && file_tab_created
            && config.separate_tabs_grouping == SeparateTabsGrouping::PerFile
        {
            sink.record_index_entry(current_tab_name, current_tab_source, current_tab_rows);
        }

        on_event(CombineEvent::FileCompleted {
            index: file_idx + 1,
            total: total_files,
            filename: file_name,
            rows_added: file_rows_added,
        });
        throttler.mark_emitted();
    }

    let bytes = sink.finish(dest_path)?;
    Ok(CoreOutcome::Finished {
        total_rows: total_data_rows_written,
        bytes,
        failed_files,
        warnings,
    })
}

/// Generates a lightweight, bounded preview of the projected combined output
/// without creating an `.xlsx` buffer or scanning full input files.
fn build_combine_output_preview<P: CombineInputProvider>(
    inputs: &P,
    config: &AppConfig,
    rows_per_file: usize,
    max_cols: usize,
) -> Result<CombineOutputPreview, String> {
    let total_files = inputs.len();
    let out_filename = resolve_combine_filename(&config.output_filename, config.output_format);
    if total_files == 0 {
        return Ok(CombineOutputPreview {
            output_filename: out_filename,
            output_layout: config.output_layout,
            tabs: Vec::new(),
            total_tabs: 0,
            warnings: Vec::new(),
        });
    }

    let per_file_cap = rows_per_file.clamp(1, 50);
    let col_cap = max_cols.clamp(4, 50);
    let h_rel_idx = config.header_row_no.saturating_sub(1);
    let header_abs_idx = config.exclude_top_rows.saturating_add(h_rel_idx);

    let all_names: Vec<String> = (0..total_files)
        .map(|i| inputs.file_name(i).to_string())
        .collect();
    let uid_result = extract_unique_ids(
        &all_names,
        config.unique_id_mode,
        config.unique_id_token_index,
        &config.unique_id_regex,
    );

    let mut warnings = Vec::new();
    if let Some(ref re_err) = uid_result.regex_error {
        warnings.push(re_err.clone());
    }

    let is_separate_tabs = config.output_layout == CombineOutputLayout::SeparateTabs
        && config.output_format == OutputFormat::Xlsx;
    if config.output_layout == CombineOutputLayout::SeparateTabs
        && config.output_format == OutputFormat::Csv
    {
        warnings.push("Separate tabs layout requires XLSX format.".to_string());
    }

    let meta_prefix = build_meta_header_prefix(config);
    let mut tabs: Vec<OutputTabPreview> = Vec::new();
    let mut used_tab_names: HashSet<String> = HashSet::new();

    if is_separate_tabs && config.add_index_sheet {
        let (idx_name, _, _) = dedup_sheet_name_31("Index", &mut used_tab_names);
        tabs.push(OutputTabPreview {
            tab_name: idx_name,
            headers: vec!["Tab Name".into(), "Source".into(), "Data Rows".into()],
            rows: Vec::new(),
            source_count: total_files,
            has_more: false,
        });
    }

    // For SingleSheet preview, collect headers from sampled files first (for ByHeaderName union)
    let mut canonical_headers: Vec<String> = Vec::new();
    let mut canonical_map: HashMap<String, usize> = HashMap::new();
    let mut single_rows: Vec<Vec<String>> = Vec::new();
    let mut single_has_more = false;
    let mut single_headers: Vec<String> = Vec::new();
    let mut base_set: Option<HashSet<String>> = None;

    for file_idx in 0..total_files {
        let file_name = inputs.file_name(file_idx).to_string();
        let file_uid = uid_result
            .mappings
            .get(file_idx)
            .map(|m| m.unique_id.as_str())
            .unwrap_or(file_name.as_str());

        let mut source = match inputs.open(file_idx) {
            Ok(s) => s,
            Err(e) => {
                warnings.push(format!("{}: {}", file_name, e));
                continue;
            }
        };

        let sheet_names = source.sheet_names();
        if sheet_names.is_empty() {
            continue;
        }
        let target_sheets = determine_sheets_for_file(&sheet_names, config);
        let include_sheet_suffix =
            target_sheets.len() > 1 || !matches!(config.sheet_mode, SheetMode::FirstOnly);
        let is_csv = is_csv_or_tsv_name(&file_name);

        let mut per_file_tab: Option<OutputTabPreview> = if is_separate_tabs
            && config.separate_tabs_grouping == SeparateTabsGrouping::PerFile
        {
            let raw_tab = tab_base_name_for_entry(
                &file_name,
                file_uid,
                "",
                false,
                config.use_unique_id_for_tab_names,
            );
            let (unique_tab, _, _) = dedup_sheet_name_31(&raw_tab, &mut used_tab_names);
            Some(OutputTabPreview {
                tab_name: unique_tab,
                headers: Vec::new(),
                rows: Vec::new(),
                source_count: 1,
                has_more: false,
            })
        } else {
            None
        };

        for sheet_curr in &target_sheets {
            let mut src_headers = Vec::new();
            let mut sampled: Vec<Vec<CellValue>> = Vec::new();
            let mut sheet_has_more = false;
            let mut typed_buf = Vec::new();
            let empty_set: HashSet<usize> = HashSet::new();
            let mut projected_buf = Vec::new();

            let _ = source.for_each_row(sheet_curr, config.trim_whitespace, |r_idx, row| {
                if r_idx < header_abs_idx {
                    return true;
                }
                if r_idx == header_abs_idx {
                    src_headers = header_vec_from_row(row);
                    return true;
                }
                if config.skip_empty_rows && row.iter().all(|c| c.is_empty()) {
                    return true;
                }
                let row_ref: &[CellValue] = if is_csv && config.parse_csv_types {
                    apply_csv_typing_to_row(row, &empty_set, &mut typed_buf);
                    &typed_buf
                } else {
                    row
                };
                if !config.row_filters.is_empty()
                    && !matches_row_filters(
                        &src_headers,
                        row_ref,
                        &config.row_filters,
                        config.row_filter_logic,
                    )
                {
                    return true;
                }
                if sampled.len() < per_file_cap {
                    sampled.push(row_ref.to_vec());
                    true
                } else {
                    sheet_has_more = true;
                    false
                }
            });

            if !is_separate_tabs && config.alignment_strategy == AlignmentStrategy::ByHeaderName {
                let this_set: HashSet<String> = src_headers
                    .iter()
                    .map(|h| h.to_lowercase())
                    .collect();
                for h in &src_headers {
                    let lower = h.to_lowercase();
                    if !canonical_map.contains_key(&lower) {
                        canonical_map.insert(lower, canonical_headers.len());
                        canonical_headers.push(h.clone());
                    }
                }
                if let Some(ref b) = base_set {
                    let missing = b.difference(&this_set).count();
                    let added = this_set.difference(b).count();
                    if (missing > 0 || added > 0) && config.warn_on_mismatched_columns {
                        warnings.push(format!(
                            "Column mismatch in '{}': {} missing, {} new",
                            file_name, missing, added
                        ));
                    }
                } else {
                    base_set = Some(this_set);
                }
            }

            let (kept, renamed) = build_column_projection(&src_headers, &config.column_rules);
            let mut full_headers = meta_prefix.clone();
            full_headers.extend(renamed);

            let mut rendered_rows = Vec::with_capacity(sampled.len());
            for row in sampled {
                project_row(&row, &kept, &mut projected_buf);
                let mut out_row = Vec::with_capacity(meta_prefix.len() + projected_buf.len());
                if config.add_source_column {
                    out_row.push(file_name.clone());
                }
                if config.add_source_sheet_column {
                    out_row.push(sheet_curr.clone());
                }
                if config.add_unique_id_column {
                    out_row.push(file_uid.to_string());
                }
                for c in projected_buf.iter().take(col_cap) {
                    out_row.push(c.to_display_string());
                }
                rendered_rows.push(out_row);
            }

            if is_separate_tabs {
                if let Some(ref mut pf_tab) = per_file_tab {
                    if pf_tab.headers.is_empty() {
                        pf_tab.headers = full_headers.into_iter().take(col_cap).collect();
                    }
                    pf_tab.rows.extend(rendered_rows);
                    pf_tab.has_more |= sheet_has_more;
                } else {
                    let raw_tab = tab_base_name_for_entry(
                        &file_name,
                        file_uid,
                        sheet_curr,
                        include_sheet_suffix,
                        config.use_unique_id_for_tab_names,
                    );
                    let (unique_tab, _, _) = dedup_sheet_name_31(&raw_tab, &mut used_tab_names);
                    tabs.push(OutputTabPreview {
                        tab_name: unique_tab,
                        headers: full_headers.into_iter().take(col_cap).collect(),
                        rows: rendered_rows,
                        source_count: 1,
                        has_more: sheet_has_more,
                    });
                }
            } else {
                if single_headers.is_empty() {
                    single_headers = full_headers;
                }
                single_rows.extend(rendered_rows);
                single_has_more |= sheet_has_more;
            }
        }

        if let Some(pf_tab) = per_file_tab {
            tabs.push(pf_tab);
        }
    }

    if is_separate_tabs {
        // Fill preview rows for Index tab if enabled
        if config.add_index_sheet && !tabs.is_empty() {
            let idx_rows: Vec<Vec<String>> = tabs[1..]
                .iter()
                .map(|t| {
                    vec![
                        t.tab_name.clone(),
                        format!("{} source(s)", t.source_count),
                        if t.has_more {
                            format!("{}+", t.rows.len())
                        } else {
                            t.rows.len().to_string()
                        },
                    ]
                })
                .collect();
            tabs[0].rows = idx_rows;
        }
        let total_tabs = tabs.len();
        Ok(CombineOutputPreview {
            output_filename: out_filename,
            output_layout: config.output_layout,
            tabs,
            total_tabs,
            warnings,
        })
    } else {
        let final_headers = if config.alignment_strategy == AlignmentStrategy::ByHeaderName
            && !canonical_headers.is_empty()
        {
            let (_, renamed) = build_column_projection(&canonical_headers, &config.column_rules);
            let mut h = meta_prefix;
            h.extend(renamed);
            h.into_iter().take(col_cap).collect()
        } else {
            single_headers.into_iter().take(col_cap).collect()
        };
        let tab_title = if config.combined_sheet_name.trim().is_empty() {
            "Combined".to_string()
        } else {
            config.combined_sheet_name.trim().to_string()
        };
        Ok(CombineOutputPreview {
            output_filename: out_filename,
            output_layout: CombineOutputLayout::SingleSheet,
            tabs: vec![OutputTabPreview {
                tab_name: tab_title,
                headers: final_headers,
                rows: single_rows,
                source_count: total_files,
                has_more: single_has_more,
            }],
            total_tabs: 1,
            warnings,
        })
    }
}

pub fn preview_combine_output_with_reader<R>(
    names: &[String],
    config: &AppConfig,
    read_file: R,
    rows_per_file: usize,
    max_cols: usize,
) -> Result<CombineOutputPreview, String>
where
    R: Fn(usize) -> Result<Vec<u8>, String>,
{
    let provider = PullBytesProvider {
        names,
        reader: read_file,
    };
    build_combine_output_preview(&provider, config, rows_per_file, max_cols)
}

#[cfg(feature = "desktop")]
pub fn preview_combine_output_paths(
    paths: &[PathBuf],
    config: &AppConfig,
    rows_per_file: usize,
    max_cols: usize,
) -> Result<CombineOutputPreview, String> {
    let provider = PathInputsProvider(
        paths
            .iter()
            .enumerate()
            .map(|(idx, path)| {
                let name = path
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_else(|| format!("file_{}", idx + 1));
                (path.clone(), name)
            })
            .collect(),
    );
    build_combine_output_preview(&provider, config, rows_per_file, max_cols)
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

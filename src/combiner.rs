use crate::common::{sanitize_sheet_name_31, CellValue, WorkbookSource};
use crate::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode};
use chrono::Local;
use crossbeam_channel::Sender;
use rust_xlsxwriter::{Format, Workbook, Worksheet};
use std::collections::{HashMap, HashSet};
use std::fs::{self, File};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;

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

pub fn resolve_combine_filename(filename_template: &str, format: OutputFormat) -> String {
    let now = Local::now();
    let date_str = now.format("%Y-%m-%d").to_string();
    let datetime_str = now.format("%Y-%m-%d_%H-%M-%S").to_string();

    let clean = if filename_template.trim().is_empty() {
        "Combined_Output"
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

enum CombineSink {
    Xlsx {
        workbook: Workbook,
        sheet_name: String,
        header_fmt: Option<Format>,
        col_max_len: Vec<usize>,
        current_row: u32,
        style_headers: bool,
    },
    Csv {
        writer: csv::Writer<File>,
        record_buf: Vec<String>,
    },
}

impl CombineSink {
    fn new(
        format: OutputFormat,
        output_filepath: &Path,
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
                let writer = csv::Writer::from_path(output_filepath).map_err(|e| {
                    format!("Failed to create output CSV file {:?}: {}", output_filepath, e)
                })?;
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

    fn xlsx_worksheet<'a>(workbook: &'a mut Workbook, sheet_name: &str) -> &'a mut Worksheet {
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
            CombineSink::Csv { writer, .. } => {
                let _ = writer.write_record(headers);
            }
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
                let _ = writer.write_record(record_buf.iter());
            }
        }
    }

    fn finish(self, output_filepath: &Path) -> Result<(), String> {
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
                workbook.save(output_filepath).map_err(|e| {
                    format!(
                        "Failed to save output Excel file {:?}: {}",
                        output_filepath, e
                    )
                })
            }
            CombineSink::Csv { mut writer, .. } => writer
                .flush()
                .map_err(|e| format!("Failed to flush CSV file {:?}: {}", output_filepath, e)),
        }
    }
}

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

    let h_rel_idx = config.header_row_no.saturating_sub(1);
    let header_abs_idx = config.exclude_top_rows.saturating_add(h_rel_idx);

    let mut canonical_headers: Vec<String> = Vec::new();
    let mut canonical_header_map: HashMap<String, usize> = HashMap::new();
    let mut warnings: Vec<String> = Vec::new();
    let mut base_headers_set: Option<HashSet<String>> = None;

    // --- PASS 1: Header Discovery & Union (only reads up to header_abs_idx per sheet) ---
    if config.alignment_strategy == AlignmentStrategy::ByHeaderName {
        for file_path in &files {
            if cancel_flag.load(Ordering::Relaxed) {
                let _ = progress_tx.send(CombineProgress::Cancelled);
                return;
            }

            let file_name = file_path
                .file_name()
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_else(|| "file".to_string());

            let mut source = match WorkbookSource::open(file_path) {
                Ok(s) => s,
                Err(_) => continue,
            };

            let sheet_names = source.sheet_names();
            let target_sheets = determine_sheets_for_file(&sheet_names, &config);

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
                            let _ = progress_tx.send(CombineProgress::Warning { message: warn_msg });
                        }
                    } else {
                        base_headers_set = Some(this_headers_set);
                    }
                }
            }
        }
    }

    // --- PASS 2: Streaming Output Writing ---
    let sheet_name = if config.combined_sheet_name.trim().is_empty() {
        "Combined"
    } else {
        config.combined_sheet_name.trim()
    };

    let mut sink = match CombineSink::new(
        config.output_format,
        &output_filepath,
        sheet_name,
        config.style_headers,
    ) {
        Ok(s) => s,
        Err(error) => {
            let _ = progress_tx.send(CombineProgress::FatalError { error });
            return;
        }
    };

    let total_files = files.len();
    let mut failed_files = Vec::new();
    let mut total_data_rows_written = 0usize;
    let mut header_written = false;
    let mut seen_rows: HashSet<Vec<CellValue>> = HashSet::new();
    let mut aligned_buf: Vec<CellValue> = Vec::new();

    for (file_idx, file_path) in files.iter().enumerate() {
        if cancel_flag.load(Ordering::Relaxed) {
            let _ = progress_tx.send(CombineProgress::Cancelled);
            return;
        }

        let file_name = file_path
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_else(|| format!("file_{}", file_idx + 1));

        let _ = progress_tx.send(CombineProgress::FileStarted {
            index: file_idx + 1,
            total: total_files,
            filename: file_name.clone(),
        });

        let mut source = match WorkbookSource::open(file_path) {
            Ok(s) => s,
            Err(err_str) => {
                failed_files.push((file_name.clone(), err_str.clone()));
                let _ = progress_tx.send(CombineProgress::FileFailed {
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
            let _ = progress_tx.send(CombineProgress::FileFailed {
                filename: file_name,
                error: err_str,
            });
            continue;
        }

        let target_sheets = determine_sheets_for_file(&sheet_names, &config);
        let mut file_rows_added = 0usize;

        for sheet_curr in target_sheets {
            let mut col_mapping: Vec<Option<usize>> = Vec::new();
            let mut has_mapping = false;

            let res = source.for_each_row(&sheet_curr, config.trim_whitespace, |r_idx, row| {
                if cancel_flag.load(Ordering::Relaxed) {
                    return false;
                }

                if r_idx < config.exclude_top_rows {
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
                true
            });

            if cancel_flag.load(Ordering::Relaxed) {
                let _ = progress_tx.send(CombineProgress::Cancelled);
                return;
            }

            if let Err(err_str) = res {
                warnings.push(format!("{}: {}", file_name, err_str));
            }
        }

        let _ = progress_tx.send(CombineProgress::FileCompleted {
            index: file_idx + 1,
            total: total_files,
            filename: file_name,
            rows_added: file_rows_added,
        });
    }

    match sink.finish(&output_filepath) {
        Ok(_) => {
            if config.auto_open_output {
                let _ = open::that(&out_dir);
            }
            let _ = progress_tx.send(CombineProgress::Finished {
                total_rows: total_data_rows_written,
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

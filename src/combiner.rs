use crate::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode};
use calamine::{open_workbook_auto, Data, Range, Reader};
use chrono::Local;
use crossbeam_channel::Sender;
use rust_xlsxwriter::{Format, Workbook};
use std::collections::{HashMap, HashSet};
use std::fs;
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

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum CellValue {
    Empty,
    String(String),
    Int(i64),
    Float(u64), // f64 bits
    Bool(bool),
    DateTime(String),
}

impl CellValue {
    fn from_calamine(data: &Data, trim: bool) -> Self {
        match data {
            Data::Empty => CellValue::Empty,
            Data::String(s) => {
                let text = if trim { s.trim().to_string() } else { s.clone() };
                if text.is_empty() {
                    CellValue::Empty
                } else {
                    CellValue::String(text)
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

    fn to_display_string(&self) -> String {
        match self {
            CellValue::Empty => String::new(),
            CellValue::String(s) => s.clone(),
            CellValue::Int(i) => i.to_string(),
            CellValue::Float(u) => f64::from_bits(*u).to_string(),
            CellValue::Bool(b) => b.to_string(),
            CellValue::DateTime(d) => d.clone(),
        }
    }

    fn is_empty(&self) -> bool {
        matches!(self, CellValue::Empty)
    }

    fn write_to_sheet(
        &self,
        sheet: &mut rust_xlsxwriter::Worksheet,
        row: u32,
        col: u16,
        format: Option<&Format>,
    ) -> Result<(), rust_xlsxwriter::XlsxError> {
        match self {
            CellValue::Empty => Ok(()),
            CellValue::String(s) => {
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
            CellValue::DateTime(d) => {
                if let Some(fmt) = format {
                    sheet.write_string_with_format(row, col, d, fmt)?;
                } else {
                    sheet.write_string(row, col, d)?;
                }
                Ok(())
            }
        }
    }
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
            } else if let Some(found) = sheet_names.iter().find(|s| s.eq_ignore_ascii_case(spec_trim)) {
                vec![found.clone()]
            } else {
                vec![sheet_names[0].clone()]
            }
        }
        SheetMode::FirstOnly => {
            // Also check backward compatible sheet_selector
            let sel = config.sheet_selector.trim();
            if !sel.is_empty() {
                if let Ok(idx) = sel.parse::<usize>() {
                    if idx < sheet_names.len() {
                        return vec![sheet_names[idx].clone()];
                    }
                } else if let Some(found) = sheet_names.iter().find(|s| s.eq_ignore_ascii_case(sel)) {
                    return vec![found.clone()];
                }
            }
            vec![sheet_names[0].clone()]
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

    let mut canonical_headers: Vec<String> = Vec::new();
    let mut canonical_header_map: HashMap<String, usize> = HashMap::new();
    let mut warnings: Vec<String> = Vec::new();
    let mut base_headers_set: Option<HashSet<String>> = None;

    // --- PASS 1: Header Discovery & Union (if AlignmentStrategy::ByHeaderName) ---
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

            let mut reader = match open_workbook_auto(file_path) {
                Ok(r) => r,
                Err(_) => continue,
            };

            let sheet_names = reader.sheet_names().to_vec();
            let target_sheets = determine_sheets_for_file(&sheet_names, &config);

            for sheet_name in target_sheets {
                let range: Range<Data> = match reader.worksheet_range(&sheet_name) {
                    Ok(r) => r,
                    Err(_) => continue,
                };

                let rows: Vec<Vec<CellValue>> = range
                    .rows()
                    .map(|r| {
                        r.iter()
                            .map(|d| CellValue::from_calamine(d, config.trim_whitespace))
                            .collect()
                    })
                    .collect();

                let remaining_rows: &[Vec<CellValue>] = if config.exclude_top_rows < rows.len() {
                    &rows[config.exclude_top_rows..]
                } else {
                    &[]
                };

                let h_idx = if config.header_row_no > 0 {
                    config.header_row_no - 1
                } else {
                    0
                };

                if h_idx < remaining_rows.len() {
                    let h_row = &remaining_rows[h_idx];
                    let mut this_file_headers = Vec::new();
                    let mut this_headers_set = HashSet::new();

                    for (c_idx, cell) in h_row.iter().enumerate() {
                        let text = cell.to_display_string();
                        let header_name = if text.trim().is_empty() {
                            format!("Column_{}", c_idx + 1)
                        } else {
                            text
                        };

                        let lower = header_name.to_lowercase();
                        this_headers_set.insert(lower.clone());
                        this_file_headers.push(header_name.clone());

                        if !canonical_header_map.contains_key(&lower) {
                            let new_idx = canonical_headers.len();
                            canonical_headers.push(header_name);
                            canonical_header_map.insert(lower, new_idx);
                        }
                    }

                    // Check for column mismatch warnings
                    if let Some(ref base_set) = base_headers_set {
                        let missing: Vec<_> = base_set
                            .difference(&this_headers_set)
                            .cloned()
                            .collect();
                        let added: Vec<_> = this_headers_set
                            .difference(base_set)
                            .cloned()
                            .collect();

                        if (!missing.is_empty() || !added.is_empty()) && config.warn_on_mismatched_columns {
                            let warn_msg = format!(
                                "Column mismatch in '{}' sheet '{}': {} missing, {} new columns",
                                file_name,
                                sheet_name,
                                missing.len(),
                                added.len()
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

    // --- PASS 2: Output Writing ---
    let total_files = files.len();
    let mut failed_files = Vec::new();
    let mut total_data_rows_written = 0usize;
    let mut header_written = false;
    let mut seen_rows: HashSet<Vec<CellValue>> = HashSet::new();

    let sheet_name = if config.combined_sheet_name.trim().is_empty() {
        "Combined"
    } else {
        config.combined_sheet_name.trim()
    };

    match config.output_format {
        OutputFormat::Xlsx => {
            let mut workbook = Workbook::new();
            let worksheet = match workbook.add_worksheet().set_name(sheet_name) {
                Ok(ws) => ws,
                Err(e) => {
                    let _ = progress_tx.send(CombineProgress::FatalError {
                        error: format!("Failed to create worksheet '{}': {}", sheet_name, e),
                    });
                    return;
                }
            };

            let header_fmt = if config.style_headers {
                Some(Format::new().set_bold())
            } else {
                None
            };

            let mut col_max_len: Vec<usize> = Vec::new();
            let mut current_sheet_row = 0u32;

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

                let mut reader = match open_workbook_auto(file_path) {
                    Ok(r) => r,
                    Err(e) => {
                        let err_str = format!("Open error: {}", e);
                        failed_files.push((file_name.clone(), err_str.clone()));
                        let _ = progress_tx.send(CombineProgress::FileFailed {
                            filename: file_name,
                            error: err_str,
                        });
                        continue;
                    }
                };

                let sheet_names = reader.sheet_names().to_vec();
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
                    let range: Range<Data> = match reader.worksheet_range(&sheet_curr) {
                        Ok(r) => r,
                        Err(e) => {
                            let err_str = format!("Sheet error ('{}'): {}", sheet_curr, e);
                            warnings.push(format!("{}: {}", file_name, err_str));
                            continue;
                        }
                    };

                    let rows: Vec<Vec<CellValue>> = range
                        .rows()
                        .map(|r| {
                            r.iter()
                                .map(|d| CellValue::from_calamine(d, config.trim_whitespace))
                                .collect()
                        })
                        .collect();

                    if rows.is_empty() {
                        continue;
                    }

                    let remaining_rows: &[Vec<CellValue>] = if config.exclude_top_rows < rows.len() {
                        &rows[config.exclude_top_rows..]
                    } else {
                        &[]
                    };

                    if remaining_rows.is_empty() {
                        continue;
                    }

                    let h_idx = if config.header_row_no > 0 {
                        config.header_row_no - 1
                    } else {
                        0
                    };

                    let (this_header, data_slice) = if h_idx < remaining_rows.len() {
                        (Some(&remaining_rows[h_idx]), &remaining_rows[h_idx + 1..])
                    } else {
                        (None, remaining_rows)
                    };

                    // Write Canonical Header once
                    if !header_written {
                        let mut col_out = 0u16;

                        if config.add_source_column {
                            let src_title = "Source_File".to_string();
                            let _ = worksheet.write_string_with_format(
                                0,
                                col_out,
                                &src_title,
                                header_fmt.as_ref().unwrap_or(&Format::new()),
                            );
                            while col_max_len.len() <= col_out as usize {
                                col_max_len.push(0);
                            }
                            col_max_len[col_out as usize] = src_title.len();
                            col_out += 1;
                        }

                        if config.add_source_sheet_column {
                            let src_sheet_title = "Source_Sheet".to_string();
                            let _ = worksheet.write_string_with_format(
                                0,
                                col_out,
                                &src_sheet_title,
                                header_fmt.as_ref().unwrap_or(&Format::new()),
                            );
                            while col_max_len.len() <= col_out as usize {
                                col_max_len.push(0);
                            }
                            col_max_len[col_out as usize] = src_sheet_title.len();
                            col_out += 1;
                        }

                        if config.alignment_strategy == AlignmentStrategy::ByHeaderName {
                            for h_name in &canonical_headers {
                                let _ = worksheet.write_string_with_format(
                                    0,
                                    col_out,
                                    h_name,
                                    header_fmt.as_ref().unwrap_or(&Format::new()),
                                );
                                while col_max_len.len() <= col_out as usize {
                                    col_max_len.push(0);
                                }
                                if h_name.len() > col_max_len[col_out as usize] {
                                    col_max_len[col_out as usize] = h_name.len();
                                }
                                col_out += 1;
                            }
                        } else if let Some(h_row) = this_header {
                            for (c_idx, cell) in h_row.iter().enumerate() {
                                let text = cell.to_display_string();
                                let h_name = if text.trim().is_empty() {
                                    format!("Column_{}", c_idx + 1)
                                } else {
                                    text
                                };
                                let _ = worksheet.write_string_with_format(
                                    0,
                                    col_out,
                                    &h_name,
                                    header_fmt.as_ref().unwrap_or(&Format::new()),
                                );
                                while col_max_len.len() <= col_out as usize {
                                    col_max_len.push(0);
                                }
                                if h_name.len() > col_max_len[col_out as usize] {
                                    col_max_len[col_out as usize] = h_name.len();
                                }
                                col_out += 1;
                            }
                        }

                        header_written = true;
                        current_sheet_row += 1;
                    }

                    // Column Mapping
                    let col_mapping: Vec<Option<usize>> = if config.alignment_strategy
                        == AlignmentStrategy::ByHeaderName
                    {
                        if let Some(h_row) = this_header {
                            h_row
                                .iter()
                                .enumerate()
                                .map(|(orig_idx, cell)| {
                                    let text = cell.to_display_string();
                                    let h_name = if text.trim().is_empty() {
                                        format!("Column_{}", orig_idx + 1)
                                    } else {
                                        text
                                    };
                                    canonical_header_map
                                        .get(&h_name.to_lowercase())
                                        .copied()
                                })
                                .collect()
                        } else {
                            (0..1000).map(Some).collect()
                        }
                    } else {
                        (0..1000).map(Some).collect()
                    };

                    for row in data_slice {
                        if config.skip_empty_rows && row.iter().all(|c| c.is_empty()) {
                            continue;
                        }

                        if config.deduplicate_rows {
                            if seen_rows.contains(row) {
                                continue;
                            }
                            seen_rows.insert(row.clone());
                        }

                        let mut col_out = 0u16;

                        if config.add_source_column {
                            let _ = worksheet.write_string(current_sheet_row, col_out, &file_name);
                            while col_max_len.len() <= col_out as usize {
                                col_max_len.push(0);
                            }
                            if file_name.len() > col_max_len[col_out as usize] {
                                col_max_len[col_out as usize] = file_name.len();
                            }
                            col_out += 1;
                        }

                        if config.add_source_sheet_column {
                            let _ = worksheet.write_string(current_sheet_row, col_out, &sheet_curr);
                            while col_max_len.len() <= col_out as usize {
                                col_max_len.push(0);
                            }
                            if sheet_curr.len() > col_max_len[col_out as usize] {
                                col_max_len[col_out as usize] = sheet_curr.len();
                            }
                            col_out += 1;
                        }

                        if config.alignment_strategy == AlignmentStrategy::ByHeaderName
                            && !canonical_headers.is_empty()
                        {
                            let mut row_payload = vec![CellValue::Empty; canonical_headers.len()];
                            for (orig_c_idx, cell) in row.iter().enumerate() {
                                if let Some(target_idx) = col_mapping.get(orig_c_idx).copied().flatten() {
                                    if target_idx < row_payload.len() {
                                        row_payload[target_idx] = cell.clone();
                                    }
                                }
                            }

                            for (c_offset, cell) in row_payload.iter().enumerate() {
                                let actual_col = col_out + c_offset as u16;
                                let _ = cell.write_to_sheet(worksheet, current_sheet_row, actual_col, None);

                                let disp = cell.to_display_string();
                                while col_max_len.len() <= actual_col as usize {
                                    col_max_len.push(0);
                                }
                                if disp.len() > col_max_len[actual_col as usize] {
                                    col_max_len[actual_col as usize] = disp.len();
                                }
                            }
                        } else {
                            for (orig_c_idx, cell) in row.iter().enumerate() {
                                let actual_col = col_out + orig_c_idx as u16;
                                let _ = cell.write_to_sheet(worksheet, current_sheet_row, actual_col, None);

                                let disp = cell.to_display_string();
                                while col_max_len.len() <= actual_col as usize {
                                    col_max_len.push(0);
                                }
                                if disp.len() > col_max_len[actual_col as usize] {
                                    col_max_len[actual_col as usize] = disp.len();
                                }
                            }
                        }

                        current_sheet_row += 1;
                        file_rows_added += 1;
                        total_data_rows_written += 1;
                    }
                }

                let _ = progress_tx.send(CombineProgress::FileCompleted {
                    index: file_idx + 1,
                    total: total_files,
                    filename: file_name,
                    rows_added: file_rows_added,
                });
            }

            if config.style_headers {
                for (col_idx, &max_len) in col_max_len.iter().enumerate() {
                    let width = (max_len + 3).clamp(10, 60) as f64;
                    let _ = worksheet.set_column_width(col_idx as u16, width);
                }
            }

            match workbook.save(&output_filepath) {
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
                Err(e) => {
                    let _ = progress_tx.send(CombineProgress::FatalError {
                        error: format!("Failed to save output Excel file {:?}: {}", output_filepath, e),
                    });
                }
            }
        }
        OutputFormat::Csv => {
            let mut wtr = match csv::Writer::from_path(&output_filepath) {
                Ok(w) => w,
                Err(e) => {
                    let _ = progress_tx.send(CombineProgress::FatalError {
                        error: format!("Failed to create output CSV file {:?}: {}", output_filepath, e),
                    });
                    return;
                }
            };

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

                let mut reader = match open_workbook_auto(file_path) {
                    Ok(r) => r,
                    Err(e) => {
                        let err_str = format!("Open error: {}", e);
                        failed_files.push((file_name.clone(), err_str.clone()));
                        let _ = progress_tx.send(CombineProgress::FileFailed {
                            filename: file_name,
                            error: err_str,
                        });
                        continue;
                    }
                };

                let sheet_names = reader.sheet_names().to_vec();
                if sheet_names.is_empty() {
                    continue;
                }

                let target_sheets = determine_sheets_for_file(&sheet_names, &config);
                let mut file_rows_added = 0usize;

                for sheet_curr in target_sheets {
                    let range: Range<Data> = match reader.worksheet_range(&sheet_curr) {
                        Ok(r) => r,
                        Err(_) => continue,
                    };

                    let rows: Vec<Vec<CellValue>> = range
                        .rows()
                        .map(|r| {
                            r.iter()
                                .map(|d| CellValue::from_calamine(d, config.trim_whitespace))
                                .collect()
                        })
                        .collect();

                    if rows.is_empty() {
                        continue;
                    }

                    let remaining_rows: &[Vec<CellValue>] = if config.exclude_top_rows < rows.len() {
                        &rows[config.exclude_top_rows..]
                    } else {
                        &[]
                    };

                    if remaining_rows.is_empty() {
                        continue;
                    }

                    let h_idx = if config.header_row_no > 0 {
                        config.header_row_no - 1
                    } else {
                        0
                    };

                    let (this_header, data_slice) = if h_idx < remaining_rows.len() {
                        (Some(&remaining_rows[h_idx]), &remaining_rows[h_idx + 1..])
                    } else {
                        (None, remaining_rows)
                    };

                    // Write Canonical Header once
                    if !header_written {
                        let mut header_record = Vec::new();
                        if config.add_source_column {
                            header_record.push("Source_File".to_string());
                        }
                        if config.add_source_sheet_column {
                            header_record.push("Source_Sheet".to_string());
                        }

                        if config.alignment_strategy == AlignmentStrategy::ByHeaderName {
                            for h in &canonical_headers {
                                header_record.push(h.clone());
                            }
                        } else if let Some(h_row) = this_header {
                            for (c_idx, cell) in h_row.iter().enumerate() {
                                let text = cell.to_display_string();
                                let h_name = if text.trim().is_empty() {
                                    format!("Column_{}", c_idx + 1)
                                } else {
                                    text
                                };
                                header_record.push(h_name);
                            }
                        }

                        let _ = wtr.write_record(&header_record);
                        header_written = true;
                    }

                    let col_mapping: Vec<Option<usize>> = if config.alignment_strategy
                        == AlignmentStrategy::ByHeaderName
                    {
                        if let Some(h_row) = this_header {
                            h_row
                                .iter()
                                .enumerate()
                                .map(|(orig_idx, cell)| {
                                    let text = cell.to_display_string();
                                    let h_name = if text.trim().is_empty() {
                                        format!("Column_{}", orig_idx + 1)
                                    } else {
                                        text
                                    };
                                    canonical_header_map
                                        .get(&h_name.to_lowercase())
                                        .copied()
                                })
                                .collect()
                        } else {
                            (0..1000).map(Some).collect()
                        }
                    } else {
                        (0..1000).map(Some).collect()
                    };

                    for row in data_slice {
                        if config.skip_empty_rows && row.iter().all(|c| c.is_empty()) {
                            continue;
                        }

                        if config.deduplicate_rows {
                            if seen_rows.contains(row) {
                                continue;
                            }
                            seen_rows.insert(row.clone());
                        }

                        let mut record = Vec::new();
                        if config.add_source_column {
                            record.push(file_name.clone());
                        }
                        if config.add_source_sheet_column {
                            record.push(sheet_curr.clone());
                        }

                        if config.alignment_strategy == AlignmentStrategy::ByHeaderName
                            && !canonical_headers.is_empty()
                        {
                            let mut row_payload = vec![String::new(); canonical_headers.len()];
                            for (orig_c_idx, cell) in row.iter().enumerate() {
                                if let Some(target_idx) = col_mapping.get(orig_c_idx).copied().flatten() {
                                    if target_idx < row_payload.len() {
                                        row_payload[target_idx] = cell.to_display_string();
                                    }
                                }
                            }
                            record.extend(row_payload);
                        } else {
                            for cell in row {
                                record.push(cell.to_display_string());
                            }
                        }

                        let _ = wtr.write_record(&record);
                        file_rows_added += 1;
                        total_data_rows_written += 1;
                    }
                }

                let _ = progress_tx.send(CombineProgress::FileCompleted {
                    index: file_idx + 1,
                    total: total_files,
                    filename: file_name,
                    rows_added: file_rows_added,
                });
            }

            let _ = wtr.flush();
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
    }
}

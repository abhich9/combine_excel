use crate::common::{sanitize_filename, sanitize_sheet_name_31, CellValue, WorkbookSource};
use crate::config::{OutputFormat, SplitterConfig};
use calamine::{open_workbook_auto, Reader};
use chrono::Local;
use crossbeam_channel::Sender;
use rust_xlsxwriter::{Format, Workbook};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;

#[derive(Debug, Clone)]
pub enum SplitProgress {
    Started {
        total_sheets: usize,
    },
    SheetStarted {
        index: usize,
        total: usize,
        sheet_name: String,
    },
    SheetCompleted {
        index: usize,
        total: usize,
        sheet_name: String,
        rows_written: usize,
        output_path: PathBuf,
    },
    SheetFailed {
        #[allow(dead_code)]
        index: usize,
        #[allow(dead_code)]
        total: usize,
        sheet_name: String,
        error: String,
    },
    Finished {
        total_sheets: usize,
        output_files: Vec<PathBuf>,
        failed_sheets: Vec<(String, String)>,
    },
    Cancelled,
    FatalError {
        error: String,
    },
}

pub fn get_workbook_sheet_info(path: &Path) -> Result<Vec<(String, usize)>, String> {
    let mut reader = open_workbook_auto(path).map_err(|e| format!("Cannot open workbook: {}", e))?;
    let sheet_names = reader.sheet_names().to_vec();
    let mut info = Vec::with_capacity(sheet_names.len());
    for name in sheet_names {
        let count = match reader.worksheet_range(&name) {
            Ok(range) => range.height(),
            Err(_) => 0,
        };
        info.push((name, count));
    }
    Ok(info)
}

pub fn resolve_split_filename(
    template: &str,
    source_name: &str,
    sheet_name: &str,
    format: OutputFormat,
) -> String {
    let now = Local::now();
    let date_str = now.format("%Y-%m-%d").to_string();
    let datetime_str = now.format("%Y-%m-%d_%H-%M-%S").to_string();

    let clean_template = if template.trim().is_empty() {
        "{sheet_name}"
    } else {
        template.trim()
    };

    let mut out = clean_template
        .replace("{sheet_name}", &sanitize_filename(sheet_name))
        .replace("{source_name}", &sanitize_filename(source_name))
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

pub fn run_split(
    source_file: PathBuf,
    config: SplitterConfig,
    progress_tx: Sender<SplitProgress>,
    cancel_flag: Arc<AtomicBool>,
) {
    if !source_file.exists() {
        let _ = progress_tx.send(SplitProgress::FatalError {
            error: format!("Source file does not exist: {:?}", source_file),
        });
        return;
    }

    let out_dir = if config.output_folder.trim().is_empty() {
        source_file
            .parent()
            .unwrap_or_else(|| Path::new("."))
            .to_path_buf()
    } else {
        PathBuf::from(&config.output_folder)
    };

    if !out_dir.exists() {
        if let Err(e) = fs::create_dir_all(&out_dir) {
            let _ = progress_tx.send(SplitProgress::FatalError {
                error: format!("Cannot create output directory {:?}: {}", out_dir, e),
            });
            return;
        }
    }

    let source_stem = source_file
        .file_stem()
        .map(|s| s.to_string_lossy().to_string())
        .unwrap_or_else(|| "Source".to_string());

    let mut source = match WorkbookSource::open(&source_file) {
        Ok(s) => s,
        Err(e) => {
            let _ = progress_tx.send(SplitProgress::FatalError {
                error: format!("Failed to open workbook {:?}: {}", source_file, e),
            });
            return;
        }
    };

    let all_sheet_names = source.sheet_names();
    if all_sheet_names.is_empty() {
        let _ = progress_tx.send(SplitProgress::FatalError {
            error: "No sheets found in workbook.".to_string(),
        });
        return;
    }

    let target_sheets: Vec<String> = if config.sheets_to_split.is_empty() {
        all_sheet_names
    } else {
        all_sheet_names
            .into_iter()
            .filter(|s| config.sheets_to_split.contains(s))
            .collect()
    };

    if target_sheets.is_empty() {
        let _ = progress_tx.send(SplitProgress::FatalError {
            error: "No matching sheets selected for splitting.".to_string(),
        });
        return;
    }

    let total_sheets = target_sheets.len();
    let _ = progress_tx.send(SplitProgress::Started { total_sheets });

    let mut output_files = Vec::new();
    let mut failed_sheets = Vec::new();

    let header_fmt = if config.style_headers {
        Some(Format::new().set_bold())
    } else {
        None
    };

    for (idx, sheet_name) in target_sheets.iter().enumerate() {
        if cancel_flag.load(Ordering::Relaxed) {
            let _ = progress_tx.send(SplitProgress::Cancelled);
            return;
        }

        let _ = progress_tx.send(SplitProgress::SheetStarted {
            index: idx + 1,
            total: total_sheets,
            sheet_name: sheet_name.clone(),
        });

        let out_filename = resolve_split_filename(
            &config.filename_template,
            &source_stem,
            sheet_name,
            config.output_format,
        );
        let out_path = out_dir.join(&out_filename);

        match config.output_format {
            OutputFormat::Xlsx => {
                let mut wb = Workbook::new();
                let ws_title = sanitize_sheet_name_31(sheet_name);
                let actual_title = if wb.add_worksheet().set_name(&ws_title).is_ok() {
                    ws_title
                } else {
                    let _ = wb.add_worksheet().set_name("Sheet1");
                    "Sheet1".to_string()
                };

                let mut col_max_len: Vec<usize> = Vec::new();
                let mut rows_written = 0usize;

                let read_res = {
                    let ws = wb.worksheet_from_name(&actual_title).unwrap();
                    source.for_each_row(sheet_name, config.trim_whitespace, |_r_idx, row| {
                        if cancel_flag.load(Ordering::Relaxed) {
                            return false;
                        }
                        if config.skip_empty_rows && row.iter().all(CellValue::is_empty) {
                            return true;
                        }
                        let fmt = if rows_written == 0 {
                            header_fmt.as_ref()
                        } else {
                            None
                        };
                        for (c_idx, cell) in row.iter().enumerate() {
                            let _ = cell.write_to_sheet(ws, rows_written as u32, c_idx as u16, fmt);
                            let len = cell.display_len();
                            if c_idx >= col_max_len.len() {
                                col_max_len.resize(c_idx + 1, 0);
                            }
                            if len > col_max_len[c_idx] {
                                col_max_len[c_idx] = len;
                            }
                        }
                        rows_written += 1;
                        true
                    })
                };

                if cancel_flag.load(Ordering::Relaxed) {
                    let _ = progress_tx.send(SplitProgress::Cancelled);
                    return;
                }

                if let Err(err_str) = read_res {
                    failed_sheets.push((sheet_name.clone(), err_str.clone()));
                    let _ = progress_tx.send(SplitProgress::SheetFailed {
                        index: idx + 1,
                        total: total_sheets,
                        sheet_name: sheet_name.clone(),
                        error: err_str,
                    });
                    continue;
                }

                if config.style_headers {
                    let ws = wb.worksheet_from_name(&actual_title).unwrap();
                    for (c_idx, &max_len) in col_max_len.iter().enumerate() {
                        let width = (max_len + 3).clamp(10, 60) as f64;
                        let _ = ws.set_column_width(c_idx as u16, width);
                    }
                }

                if let Err(e) = wb.save(&out_path) {
                    let err_str = format!("Save error for {:?}: {}", out_path, e);
                    failed_sheets.push((sheet_name.clone(), err_str.clone()));
                    let _ = progress_tx.send(SplitProgress::SheetFailed {
                        index: idx + 1,
                        total: total_sheets,
                        sheet_name: sheet_name.clone(),
                        error: err_str,
                    });
                    continue;
                }

                output_files.push(out_path.clone());
                let _ = progress_tx.send(SplitProgress::SheetCompleted {
                    index: idx + 1,
                    total: total_sheets,
                    sheet_name: sheet_name.clone(),
                    rows_written,
                    output_path: out_path,
                });
            }
            OutputFormat::Csv => {
                let mut wtr = match csv::Writer::from_path(&out_path) {
                    Ok(w) => w,
                    Err(e) => {
                        let err_str = format!("CSV creation error for {:?}: {}", out_path, e);
                        failed_sheets.push((sheet_name.clone(), err_str.clone()));
                        let _ = progress_tx.send(SplitProgress::SheetFailed {
                            index: idx + 1,
                            total: total_sheets,
                            sheet_name: sheet_name.clone(),
                            error: err_str,
                        });
                        continue;
                    }
                };

                let mut rows_written = 0usize;
                let mut write_err: Option<String> = None;
                let mut record_buf: Vec<String> = Vec::new();

                let read_res = source.for_each_row(sheet_name, config.trim_whitespace, |_r_idx, row| {
                    if cancel_flag.load(Ordering::Relaxed) {
                        return false;
                    }
                    if config.skip_empty_rows && row.iter().all(CellValue::is_empty) {
                        return true;
                    }
                    record_buf.clear();
                    record_buf.extend(row.iter().map(CellValue::to_display_string));
                    if let Err(e) = wtr.write_record(&record_buf) {
                        write_err = Some(format!("CSV write error: {}", e));
                        return false;
                    }
                    rows_written += 1;
                    true
                });

                if cancel_flag.load(Ordering::Relaxed) {
                    let _ = progress_tx.send(SplitProgress::Cancelled);
                    return;
                }

                if let Some(err_str) = write_err.or_else(|| read_res.err()) {
                    failed_sheets.push((sheet_name.clone(), err_str.clone()));
                    let _ = progress_tx.send(SplitProgress::SheetFailed {
                        index: idx + 1,
                        total: total_sheets,
                        sheet_name: sheet_name.clone(),
                        error: err_str,
                    });
                    continue;
                }

                let _ = wtr.flush();
                output_files.push(out_path.clone());
                let _ = progress_tx.send(SplitProgress::SheetCompleted {
                    index: idx + 1,
                    total: total_sheets,
                    sheet_name: sheet_name.clone(),
                    rows_written,
                    output_path: out_path,
                });
            }
        }
    }

    if config.auto_open_output && !output_files.is_empty() {
        let _ = open::that(&out_dir);
    }

    let _ = progress_tx.send(SplitProgress::Finished {
        total_sheets: output_files.len(),
        output_files,
        failed_sheets,
    });
}

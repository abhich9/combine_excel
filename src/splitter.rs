use crate::config::{OutputFormat, SplitterConfig};
use calamine::{open_workbook_auto, Data, Range, Reader};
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

#[derive(Debug, Clone, PartialEq, Eq)]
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

pub fn get_workbook_sheet_info(path: &Path) -> Result<Vec<(String, usize)>, String> {
    let mut reader = open_workbook_auto(path).map_err(|e| format!("Cannot open workbook: {}", e))?;
    let sheet_names = reader.sheet_names().to_vec();
    let mut info = Vec::new();
    for name in sheet_names {
        let count = match reader.worksheet_range(&name) {
            Ok(range) => range.height(),
            Err(_) => 0,
        };
        info.push((name, count));
    }
    Ok(info)
}

fn sanitize_filename(name: &str) -> String {
    let invalid_chars = ['<', '>', ':', '"', '/', '\\', '|', '?', '*'];
    name.chars()
        .map(|c| if invalid_chars.contains(&c) { '_' } else { c })
        .collect()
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

    let mut reader = match open_workbook_auto(&source_file) {
        Ok(r) => r,
        Err(e) => {
            let _ = progress_tx.send(SplitProgress::FatalError {
                error: format!("Failed to open workbook {:?}: {}", source_file, e),
            });
            return;
        }
    };

    let all_sheet_names = reader.sheet_names().to_vec();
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

        let range: Range<Data> = match reader.worksheet_range(sheet_name) {
            Ok(r) => r,
            Err(e) => {
                let err_str = format!("Cannot read sheet '{}': {}", sheet_name, e);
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

        let raw_rows: Vec<Vec<CellValue>> = range
            .rows()
            .map(|r| {
                r.iter()
                    .map(|d| CellValue::from_calamine(d, config.trim_whitespace))
                    .collect()
            })
            .collect();

        let filtered_rows: Vec<Vec<CellValue>> = if config.skip_empty_rows {
            raw_rows
                .into_iter()
                .filter(|row| row.iter().any(|c| !c.is_empty()))
                .collect()
        } else {
            raw_rows
        };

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
                let clean_sheet_title = sanitize_filename(sheet_name);
                let ws_title = if clean_sheet_title.len() > 31 {
                    &clean_sheet_title[..31]
                } else {
                    &clean_sheet_title
                };

                let ws = match wb.add_worksheet().set_name(ws_title) {
                    Ok(w) => w,
                    Err(_) => {
                        let _ = wb.add_worksheet().set_name("Sheet1");
                        wb.worksheet_from_index(0).unwrap()
                    }
                };

                let mut col_max_len: Vec<usize> = Vec::new();
                let rows_count = filtered_rows.len();

                for (r_idx, row) in filtered_rows.iter().enumerate() {
                    let is_first_row = r_idx == 0;
                    let fmt = if is_first_row {
                        header_fmt.as_ref()
                    } else {
                        None
                    };

                    for (c_idx, cell) in row.iter().enumerate() {
                        let _ = cell.write_to_sheet(ws, r_idx as u32, c_idx as u16, fmt);

                        let disp = cell.to_display_string();
                        while col_max_len.len() <= c_idx {
                            col_max_len.push(0);
                        }
                        if disp.len() > col_max_len[c_idx] {
                            col_max_len[c_idx] = disp.len();
                        }
                    }
                }

                if config.style_headers {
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
                    rows_written: rows_count,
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

                let rows_count = filtered_rows.len();
                let mut write_err = false;

                for row in &filtered_rows {
                    let record: Vec<String> = row.iter().map(|c| c.to_display_string()).collect();
                    if let Err(e) = wtr.write_record(&record) {
                        let err_str = format!("CSV write error: {}", e);
                        failed_sheets.push((sheet_name.clone(), err_str.clone()));
                        let _ = progress_tx.send(SplitProgress::SheetFailed {
                            index: idx + 1,
                            total: total_sheets,
                            sheet_name: sheet_name.clone(),
                            error: err_str,
                        });
                        write_err = true;
                        break;
                    }
                }

                if !write_err {
                    let _ = wtr.flush();
                    output_files.push(out_path.clone());
                    let _ = progress_tx.send(SplitProgress::SheetCompleted {
                        index: idx + 1,
                        total: total_sheets,
                        sheet_name: sheet_name.clone(),
                        rows_written: rows_count,
                        output_path: out_path,
                    });
                }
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

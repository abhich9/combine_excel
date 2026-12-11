use crate::common::{
    sanitize_filename, sanitize_sheet_name_31, CellValue, ProgressThrottler, WorkbookSource,
};
use crate::config::{OutputFormat, SplitterConfig};
use chrono::Local;
use rust_xlsxwriter::{Format, Workbook};
use serde::Serialize;
use std::collections::HashSet;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use std::sync::Arc;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[cfg(feature = "desktop")]
use crossbeam_channel::Sender;
#[cfg(feature = "desktop")]
use std::fs;
#[cfg(feature = "desktop")]
use std::path::PathBuf;
#[cfg(feature = "desktop")]
use std::sync::atomic::{AtomicBool, Ordering};

#[cfg(feature = "desktop")]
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

#[derive(Debug, Clone, Serialize)]
#[serde(tag = "type")]
pub enum SplitEvent {
    Started {
        total_sheets: usize,
    },
    SheetStarted {
        index: usize,
        total: usize,
        sheet_name: String,
    },
    RowProgress {
        index: usize,
        total: usize,
        sheet_name: String,
        rows_written: usize,
    },
    SheetCompleted {
        index: usize,
        total: usize,
        sheet_name: String,
        rows_written: usize,
        filename: String,
    },
    SheetFailed {
        index: usize,
        total: usize,
        sheet_name: String,
        error: String,
    },
    Cancelled,
}

#[derive(Debug, Clone, Serialize)]
pub struct SplitSheetSummary {
    pub filename: String,
    pub sheet_name: String,
    pub rows_written: usize,
    pub byte_len: usize,
}

pub struct SplitMemoryOutput {
    pub files: Vec<SplitSheetSummary>,
    pub zip_bytes: Vec<u8>,
    pub zip_filename: String,
    pub failed_sheets: Vec<(String, String)>,
}

#[cfg(feature = "desktop")]
pub fn get_workbook_sheet_info(path: &Path) -> Result<Vec<(String, usize)>, String> {
    let mut source = WorkbookSource::open(path)?;
    Ok(source
        .sheet_info()
        .into_iter()
        .map(|s| (s.name, s.row_count))
        .collect())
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

fn deduplicate_zip_entry_name(name: &str, used: &mut HashSet<String>) -> String {
    let lower = name.to_lowercase();
    if used.insert(lower) {
        return name.to_string();
    }

    let path = Path::new(name);
    let stem = path
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or(name);
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| format!(".{}", e))
        .unwrap_or_default();

    let mut counter = 2usize;
    loop {
        let candidate = format!("{} ({}){}", stem, counter, ext);
        if used.insert(candidate.to_lowercase()) {
            return candidate;
        }
        counter += 1;
    }
}

pub fn extract_zip_entry(zip_bytes: &[u8], entry_name: &str) -> Result<Vec<u8>, String> {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes))
        .map_err(|e| format!("Failed to read ZIP archive: {}", e))?;
    let mut file = archive
        .by_name(entry_name)
        .map_err(|e| format!("Entry '{}' not found in ZIP: {}", entry_name, e))?;
    let mut out = Vec::with_capacity(file.size() as usize);
    file.read_to_end(&mut out)
        .map_err(|e| format!("Failed to extract '{}': {}", entry_name, e))?;
    Ok(out)
}

enum SplitTarget<'a> {
    #[cfg(feature = "desktop")]
    Folder(&'a Path),
    MemoryZip {
        zip: ZipWriter<Cursor<Vec<u8>>>,
        options: SimpleFileOptions,
        used_names: HashSet<String>,
    },
    #[allow(dead_code)]
    _Phantom(std::marker::PhantomData<&'a ()>),
}

enum SplitCoreOutcome {
    Finished {
        files: Vec<SplitSheetSummary>,
        zip_bytes: Vec<u8>,
        #[cfg(feature = "desktop")]
        output_paths: Vec<PathBuf>,
        failed_sheets: Vec<(String, String)>,
    },
    Cancelled,
}

fn split_core(
    mut source: WorkbookSource,
    source_stem: &str,
    config: &SplitterConfig,
    mut target: SplitTarget<'_>,
    is_cancelled: &dyn Fn() -> bool,
    on_event: &mut dyn FnMut(SplitEvent),
) -> Result<SplitCoreOutcome, String> {
    let all_sheet_names = source.sheet_names();
    if all_sheet_names.is_empty() {
        return Err("No sheets found in workbook.".to_string());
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
        return Err("No matching sheets selected for splitting.".to_string());
    }

    let total_sheets = target_sheets.len();
    on_event(SplitEvent::Started { total_sheets });

    let mut sheet_summaries = Vec::new();
    #[cfg(feature = "desktop")]
    let mut output_paths = Vec::new();
    let mut failed_sheets = Vec::new();
    let mut throttler = ProgressThrottler::new(65);

    let header_fmt = if config.style_headers {
        Some(Format::new().set_bold())
    } else {
        None
    };

    for (idx, sheet_name) in target_sheets.iter().enumerate() {
        if is_cancelled() {
            on_event(SplitEvent::Cancelled);
            return Ok(SplitCoreOutcome::Cancelled);
        }

        if total_sheets <= 25 || throttler.should_emit() {
            on_event(SplitEvent::SheetStarted {
                index: idx + 1,
                total: total_sheets,
                sheet_name: sheet_name.clone(),
            });
            throttler.mark_emitted();
        }

        let out_filename = resolve_split_filename(
            &config.filename_template,
            source_stem,
            sheet_name,
            config.output_format,
        );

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
                        if is_cancelled() {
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
                        if (rows_written & 0x7FF) == 0 && throttler.should_emit() {
                            on_event(SplitEvent::RowProgress {
                                index: idx + 1,
                                total: total_sheets,
                                sheet_name: sheet_name.clone(),
                                rows_written,
                            });
                        }
                        true
                    })
                };

                if is_cancelled() {
                    on_event(SplitEvent::Cancelled);
                    return Ok(SplitCoreOutcome::Cancelled);
                }

                if let Err(err_str) = read_res {
                    failed_sheets.push((sheet_name.clone(), err_str.clone()));
                    on_event(SplitEvent::SheetFailed {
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

                let final_filename = match &mut target {
                    #[cfg(feature = "desktop")]
                    SplitTarget::Folder(out_dir) => {
                        let out_path = out_dir.join(&out_filename);
                        if let Err(e) = wb.save(&out_path) {
                            let err_str = format!("Save error for {:?}: {}", out_path, e);
                            failed_sheets.push((sheet_name.clone(), err_str.clone()));
                            on_event(SplitEvent::SheetFailed {
                                index: idx + 1,
                                total: total_sheets,
                                sheet_name: sheet_name.clone(),
                                error: err_str,
                            });
                            continue;
                        }
                        output_paths.push(out_path);
                        out_filename
                    }
                    SplitTarget::MemoryZip {
                        zip,
                        options,
                        used_names,
                    } => {
                        let bytes = match wb.save_to_buffer() {
                            Ok(b) => b,
                            Err(e) => {
                                let err_str = format!("Buffer error for '{}': {}", out_filename, e);
                                failed_sheets.push((sheet_name.clone(), err_str.clone()));
                                on_event(SplitEvent::SheetFailed {
                                    index: idx + 1,
                                    total: total_sheets,
                                    sheet_name: sheet_name.clone(),
                                    error: err_str,
                                });
                                continue;
                            }
                        };
                        let byte_len = bytes.len();
                        let entry_name = deduplicate_zip_entry_name(&out_filename, used_names);
                        zip.start_file(&entry_name, *options)
                            .map_err(|e| format!("Failed to add '{}' to ZIP: {}", entry_name, e))?;
                        zip.write_all(&bytes)
                            .map_err(|e| format!("Failed to write '{}' into ZIP: {}", entry_name, e))?;
                        // `bytes` and `wb` are dropped right here before moving to the next sheet
                        sheet_summaries.push(SplitSheetSummary {
                            filename: entry_name.clone(),
                            sheet_name: sheet_name.clone(),
                            rows_written,
                            byte_len,
                        });
                        entry_name
                    }
                    SplitTarget::_Phantom(_) => unreachable!(),
                };

                on_event(SplitEvent::SheetCompleted {
                    index: idx + 1,
                    total: total_sheets,
                    sheet_name: sheet_name.clone(),
                    rows_written,
                    filename: final_filename,
                });
                throttler.mark_emitted();
            }
            OutputFormat::Csv => {
                let mut rows_written = 0usize;
                let mut write_err: Option<String> = None;
                let mut record_buf: Vec<String> = Vec::new();

                enum CsvSink {
                    #[cfg(feature = "desktop")]
                    File(csv::Writer<std::fs::File>, PathBuf),
                    Memory(csv::Writer<Vec<u8>>),
                }

                let mut csv_sink = match &target {
                    #[cfg(feature = "desktop")]
                    SplitTarget::Folder(out_dir) => {
                        let out_path = out_dir.join(&out_filename);
                        match csv::Writer::from_path(&out_path) {
                            Ok(w) => CsvSink::File(w, out_path),
                            Err(e) => {
                                let err_str =
                                    format!("CSV creation error for {:?}: {}", out_path, e);
                                failed_sheets.push((sheet_name.clone(), err_str.clone()));
                                on_event(SplitEvent::SheetFailed {
                                    index: idx + 1,
                                    total: total_sheets,
                                    sheet_name: sheet_name.clone(),
                                    error: err_str,
                                });
                                continue;
                            }
                        }
                    }
                    SplitTarget::MemoryZip { .. } => {
                        CsvSink::Memory(csv::Writer::from_writer(Vec::new()))
                    }
                    SplitTarget::_Phantom(_) => unreachable!(),
                };

                let read_res =
                    source.for_each_row(sheet_name, config.trim_whitespace, |_r_idx, row| {
                        if is_cancelled() {
                            return false;
                        }
                        if config.skip_empty_rows && row.iter().all(CellValue::is_empty) {
                            return true;
                        }
                        record_buf.clear();
                        record_buf.extend(row.iter().map(CellValue::to_display_string));
                        let res = match &mut csv_sink {
                            #[cfg(feature = "desktop")]
                            CsvSink::File(w, _) => w.write_record(&record_buf),
                            CsvSink::Memory(w) => w.write_record(&record_buf),
                        };
                        if let Err(e) = res {
                            write_err = Some(format!("CSV write error: {}", e));
                            return false;
                        }
                        rows_written += 1;
                        if (rows_written & 0x7FF) == 0 && throttler.should_emit() {
                            on_event(SplitEvent::RowProgress {
                                index: idx + 1,
                                total: total_sheets,
                                sheet_name: sheet_name.clone(),
                                rows_written,
                            });
                        }
                        true
                    });

                if is_cancelled() {
                    on_event(SplitEvent::Cancelled);
                    return Ok(SplitCoreOutcome::Cancelled);
                }

                if let Some(err_str) = write_err.or_else(|| read_res.err()) {
                    failed_sheets.push((sheet_name.clone(), err_str.clone()));
                    on_event(SplitEvent::SheetFailed {
                        index: idx + 1,
                        total: total_sheets,
                        sheet_name: sheet_name.clone(),
                        error: err_str,
                    });
                    continue;
                }

                let final_filename = match (csv_sink, &mut target) {
                    #[cfg(feature = "desktop")]
                    (CsvSink::File(mut w, out_path), _) => {
                        let _ = w.flush();
                        output_paths.push(out_path);
                        out_filename
                    }
                    (
                        CsvSink::Memory(mut w),
                        SplitTarget::MemoryZip {
                            zip,
                            options,
                            used_names,
                        },
                    ) => {
                        let _ = w.flush();
                        let bytes = w
                            .into_inner()
                            .map_err(|e| format!("CSV finalize error: {}", e))?;
                        let byte_len = bytes.len();
                        let entry_name = deduplicate_zip_entry_name(&out_filename, used_names);
                        zip.start_file(&entry_name, *options)
                            .map_err(|e| format!("Failed to add '{}' to ZIP: {}", entry_name, e))?;
                        zip.write_all(&bytes)
                            .map_err(|e| format!("Failed to write '{}' into ZIP: {}", entry_name, e))?;
                        // `bytes` is dropped right here before moving to the next sheet
                        sheet_summaries.push(SplitSheetSummary {
                            filename: entry_name.clone(),
                            sheet_name: sheet_name.clone(),
                            rows_written,
                            byte_len,
                        });
                        entry_name
                    }
                    _ => unreachable!(),
                };

                on_event(SplitEvent::SheetCompleted {
                    index: idx + 1,
                    total: total_sheets,
                    sheet_name: sheet_name.clone(),
                    rows_written,
                    filename: final_filename,
                });
                throttler.mark_emitted();
            }
        }
    }

    let zip_bytes = match target {
        SplitTarget::MemoryZip { zip, .. } => zip
            .finish()
            .map_err(|e| format!("Failed to finalize ZIP archive: {}", e))?
            .into_inner(),
        #[cfg(feature = "desktop")]
        SplitTarget::Folder(_) => Vec::new(),
        SplitTarget::_Phantom(_) => Vec::new(),
    };

    Ok(SplitCoreOutcome::Finished {
        files: sheet_summaries,
        zip_bytes,
        #[cfg(feature = "desktop")]
        output_paths,
        failed_sheets,
    })
}

pub fn run_split_in_memory<C, F>(
    source_name: &str,
    source_bytes: Vec<u8>,
    config: &SplitterConfig,
    is_cancelled: C,
    mut on_event: F,
) -> Result<Option<SplitMemoryOutput>, String>
where
    C: Fn() -> bool,
    F: FnMut(SplitEvent),
{
    let source_stem = Path::new(source_name)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Source");

    let arc: Arc<[u8]> = Arc::from(source_bytes);
    let source = WorkbookSource::open_bytes(source_name, arc)
        .map_err(|e| format!("Failed to open workbook '{}': {}", source_name, e))?;

    let method = match config.output_format {
        // .xlsx files are already deflate-compressed zip containers
        OutputFormat::Xlsx => CompressionMethod::Stored,
        OutputFormat::Csv => CompressionMethod::Deflated,
    };
    let target = SplitTarget::MemoryZip {
        zip: ZipWriter::new(Cursor::new(Vec::new())),
        options: SimpleFileOptions::default().compression_method(method),
        used_names: HashSet::new(),
    };

    match split_core(
        source,
        source_stem,
        config,
        target,
        &is_cancelled,
        &mut on_event,
    )? {
        SplitCoreOutcome::Cancelled => Ok(None),
        SplitCoreOutcome::Finished {
            files,
            zip_bytes,
            failed_sheets,
            ..
        } => {
            let zip_filename = format!("{}_split.zip", sanitize_filename(source_stem));
            Ok(Some(SplitMemoryOutput {
                files,
                zip_bytes,
                zip_filename,
                failed_sheets,
            }))
        }
    }
}

#[cfg(feature = "desktop")]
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

    let source = match WorkbookSource::open(&source_file) {
        Ok(s) => s,
        Err(e) => {
            let _ = progress_tx.send(SplitProgress::FatalError {
                error: format!("Failed to open workbook {:?}: {}", source_file, e),
            });
            return;
        }
    };

    let mut forward_event = |ev: SplitEvent| {
        let msg = match ev {
            SplitEvent::Started { total_sheets } => SplitProgress::Started { total_sheets },
            SplitEvent::SheetStarted {
                index,
                total,
                sheet_name,
            } => SplitProgress::SheetStarted {
                index,
                total,
                sheet_name,
            },
            SplitEvent::RowProgress { .. } => return,
            SplitEvent::SheetCompleted {
                index,
                total,
                sheet_name,
                rows_written,
                filename,
            } => SplitProgress::SheetCompleted {
                index,
                total,
                sheet_name,
                rows_written,
                output_path: out_dir.join(filename),
            },
            SplitEvent::SheetFailed {
                index,
                total,
                sheet_name,
                error,
            } => SplitProgress::SheetFailed {
                index,
                total,
                sheet_name,
                error,
            },
            SplitEvent::Cancelled => SplitProgress::Cancelled,
        };
        let _ = progress_tx.send(msg);
    };

    let is_cancelled = || cancel_flag.load(Ordering::Relaxed);

    match split_core(
        source,
        &source_stem,
        &config,
        SplitTarget::Folder(&out_dir),
        &is_cancelled,
        &mut forward_event,
    ) {
        Ok(SplitCoreOutcome::Cancelled) => {}
        Ok(SplitCoreOutcome::Finished {
            output_paths,
            failed_sheets,
            ..
        }) => {
            if config.auto_open_output && !output_paths.is_empty() {
                let _ = open::that(&out_dir);
            }
            let _ = progress_tx.send(SplitProgress::Finished {
                total_sheets: output_paths.len(),
                output_files: output_paths,
                failed_sheets,
            });
        }
        Err(error) => {
            let _ = progress_tx.send(SplitProgress::FatalError { error });
        }
    }
}

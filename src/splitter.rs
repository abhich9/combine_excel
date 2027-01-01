use crate::common::{
    apply_csv_typing_to_row, build_column_projection, dedup_sheet_name_31,
    detect_csv_leading_zero_columns, is_csv_or_tsv_name, matches_row_filters, parse_column_ref,
    project_row, sanitize_filename, sanitize_sheet_name_31, write_index_sheet, BottomSkipBuffer,
    CellValue, IndexSheetEntry, ProgressThrottler, WorkbookSource,
};
use crate::config::{BlankKeyMode, ColumnSplitOutput, OutputFormat, SplitMode, SplitterConfig};
use chrono::Local;
use rust_xlsxwriter::{Format, Workbook};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};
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
    resolve_split_filename_with_column(template, source_name, sheet_name, None, format)
}

pub fn resolve_split_filename_with_column(
    template: &str,
    source_name: &str,
    sheet_name: &str,
    column_value: Option<&str>,
    format: OutputFormat,
) -> String {
    let now = Local::now();
    let date_str = now.format("%Y-%m-%d").to_string();
    let datetime_str = now.format("%Y-%m-%d_%H-%M-%S").to_string();

    let clean_template = if template.trim().is_empty() {
        if column_value.is_some() {
            "{column_value}"
        } else {
            "{sheet_name}"
        }
    } else {
        template.trim()
    };

    let mut out = clean_template
        .replace("{sheet_name}", &sanitize_filename(sheet_name))
        .replace("{source_name}", &sanitize_filename(source_name))
        .replace("{date}", &date_str)
        .replace("{datetime}", &datetime_str);

    if let Some(col_val) = column_value {
        out = out.replace("{column_value}", &sanitize_filename(col_val));
    }

    let ext = match format {
        OutputFormat::Xlsx => ".xlsx",
        OutputFormat::Csv => ".csv",
    };

    if !out.to_lowercase().ends_with(ext) {
        out.push_str(ext);
    }
    out
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SplitGroupPreview {
    pub group_key: String,
    pub output_name: String,
    pub row_count: usize,
    pub sample_rows: Vec<Vec<String>>,
    pub was_truncated: bool,
    pub was_deduplicated: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SplitOutputPreview {
    pub split_mode: SplitMode,
    pub column_split_output: ColumnSplitOutput,
    pub target_sheet: String,
    pub headers: Vec<String>,
    pub groups: Vec<SplitGroupPreview>,
    pub total_groups: usize,
    pub blank_row_count: usize,
    pub warnings: Vec<String>,
}

fn effective_split_column_indices(config: &SplitterConfig) -> Result<Vec<usize>, String> {
    let specs: Vec<&str> = if !config.split_columns.is_empty() {
        config
            .split_columns
            .iter()
            .map(|s| s.trim())
            .filter(|s| !s.is_empty())
            .collect()
    } else {
        let single = config.split_column.trim();
        if single.is_empty() {
            vec!["A"]
        } else {
            vec![single]
        }
    };
    if specs.is_empty() {
        return Ok(vec![0]);
    }
    let mut indices = Vec::with_capacity(specs.len());
    for spec in specs {
        indices.push(parse_column_ref(spec)?);
    }
    Ok(indices)
}

fn effective_blank_mode(config: &SplitterConfig) -> BlankKeyMode {
    if config.skip_blank_split_keys && config.blank_key_mode == BlankKeyMode::GroupAsBlank {
        BlankKeyMode::SkipIfAllBlank
    } else {
        config.blank_key_mode
    }
}

fn build_composite_split_key(
    row: &[CellValue],
    col_indices: &[usize],
    separator: &str,
    blank_mode: BlankKeyMode,
) -> (Option<String>, bool) {
    let parts: Vec<String> = col_indices
        .iter()
        .map(|&idx| {
            row.get(idx)
                .map(CellValue::to_display_string)
                .unwrap_or_default()
        })
        .collect();
    let all_blank = parts.iter().all(|p| p.trim().is_empty());
    let any_blank = parts.iter().any(|p| p.trim().is_empty());

    if all_blank {
        return match blank_mode {
            BlankKeyMode::GroupAsBlank => (Some("(Blank)".to_string()), true),
            BlankKeyMode::SkipIfAllBlank | BlankKeyMode::SkipIfAnyBlank => (None, true),
        };
    }
    if any_blank && blank_mode == BlankKeyMode::SkipIfAnyBlank {
        return (None, true);
    }

    let cleaned: Vec<String> = parts
        .into_iter()
        .map(|p| {
            if p.trim().is_empty() {
                "(Blank)".to_string()
            } else {
                p
            }
        })
        .collect();
    let sep = if separator.is_empty() { " - " } else { separator };
    (Some(cleaned.join(sep)), any_blank)
}

fn split_header_vec(row: &[CellValue]) -> Vec<String> {
    row.iter()
        .enumerate()
        .map(|(i, c)| {
            let s = c.to_display_string();
            if s.trim().is_empty() {
                format!("Column_{}", i + 1)
            } else {
                s.trim().to_string()
            }
        })
        .collect()
}

pub fn preview_split_output(
    source_name: &str,
    source_bytes: &[u8],
    config: &SplitterConfig,
    max_groups: usize,
) -> Result<SplitOutputPreview, String> {
    let mut source = WorkbookSource::open_bytes(source_name, Arc::from(source_bytes))?;
    let source_stem = Path::new(source_name)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Workbook");
    build_split_preview_core(&mut source, source_name, source_stem, config, max_groups)
}

#[cfg(feature = "desktop")]
pub fn preview_split_output_path(
    path: &Path,
    config: &SplitterConfig,
    max_groups: usize,
) -> Result<SplitOutputPreview, String> {
    let source_name = path
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_else(|| "Workbook.xlsx".to_string());
    let source_stem = path
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Workbook");
    let mut source = WorkbookSource::open(path)?;
    build_split_preview_core(&mut source, &source_name, source_stem, config, max_groups)
}

fn build_split_preview_core(
    source: &mut WorkbookSource,
    source_name: &str,
    source_stem: &str,
    config: &SplitterConfig,
    max_groups: usize,
) -> Result<SplitOutputPreview, String> {
    let all_sheet_names = source.sheet_names();
    if all_sheet_names.is_empty() {
        return Err("No sheets found in workbook.".to_string());
    }
    let header_abs_idx = config
        .exclude_top_rows
        .saturating_add(config.header_row_no.saturating_sub(1));
    let sample_cap = config.preview_rows_per_group.clamp(1, 25);
    let is_csv = is_csv_or_tsv_name(source_name);
    let mut warnings = Vec::new();

    if config.split_mode == SplitMode::BySheet {
        let target_sheets: Vec<String> = if config.sheets_to_split.is_empty() {
            all_sheet_names
        } else {
            all_sheet_names
                .into_iter()
                .filter(|s| config.sheets_to_split.contains(s))
                .collect()
        };

        let mut used_names = HashSet::new();
        let mut groups = Vec::new();
        let mut first_headers = Vec::new();

        for sheet_name in target_sheets.iter().take(max_groups.max(1)) {
            let out_filename = resolve_split_filename(
                &config.filename_template,
                source_stem,
                sheet_name,
                config.output_format,
            );
            let dedup_name = deduplicate_zip_entry_name(&out_filename, &mut used_names);
            let was_dedup = dedup_name != out_filename;

            let mut src_headers = Vec::new();
            let mut row_count = 0usize;
            let mut sample_rows = Vec::new();
            let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
                BottomSkipBuffer::new(config.exclude_bottom_rows);
            let mut projected_buf = Vec::new();
            let mut typed_buf = Vec::new();
            let empty_set: HashSet<usize> = HashSet::new();
            let mut kept_idx: Vec<usize> = Vec::new();
            let mut renamed_headers: Vec<String> = Vec::new();

            let _ = source.for_each_row(sheet_name, config.trim_whitespace, |r_idx, row| {
                if r_idx < header_abs_idx {
                    return true;
                }
                if r_idx == header_abs_idx {
                    src_headers = split_header_vec(row);
                    let (k, r) = build_column_projection(&src_headers, &config.column_rules);
                    kept_idx = k;
                    renamed_headers = r;
                    return true;
                }
                let Some(active_row) = bottom_buf.push(row.to_vec()) else {
                    return true;
                };
                if config.skip_empty_rows && active_row.iter().all(CellValue::is_empty) {
                    return true;
                }
                let row_ref: &[CellValue] = if is_csv && config.parse_csv_types {
                    apply_csv_typing_to_row(&active_row, &empty_set, &mut typed_buf);
                    &typed_buf
                } else {
                    &active_row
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
                row_count += 1;
                if sample_rows.len() < sample_cap {
                    project_row(row_ref, &kept_idx, &mut projected_buf);
                    sample_rows.push(
                        projected_buf
                            .iter()
                            .take(50)
                            .map(CellValue::to_display_string)
                            .collect(),
                    );
                }
                true
            });

            if first_headers.is_empty() {
                first_headers = renamed_headers;
            }
            groups.push(SplitGroupPreview {
                group_key: sheet_name.clone(),
                output_name: dedup_name,
                row_count,
                sample_rows,
                was_truncated: false,
                was_deduplicated: was_dedup,
            });
        }

        return Ok(SplitOutputPreview {
            split_mode: SplitMode::BySheet,
            column_split_output: config.column_split_output,
            target_sheet: String::new(),
            headers: first_headers,
            total_groups: target_sheets.len(),
            groups,
            blank_row_count: 0,
            warnings,
        });
    }

    // ByColumn preview (S4 + S7)
    let target_sheet = if config.target_sheet.trim().is_empty() {
        all_sheet_names[0].clone()
    } else if let Some(found) = all_sheet_names.iter().find(|s| *s == &config.target_sheet) {
        found.clone()
    } else {
        all_sheet_names[0].clone()
    };

    let col_indices = effective_split_column_indices(config)?;
    let blank_mode = effective_blank_mode(config);

    let blocked_csv_cols = if is_csv
        && config.parse_csv_types
        && config.only_convert_columns_without_leading_zeros
    {
        let (blocked, names) = detect_csv_leading_zero_columns(
            source,
            &target_sheet,
            header_abs_idx,
            config.trim_whitespace,
        );
        if !names.is_empty() {
            warnings.push(format!(
                "CSV type conversion skipped for leading-zero column(s): {}",
                names.join(", ")
            ));
        }
        blocked
    } else {
        HashSet::new()
    };

    let mut src_headers = Vec::new();
    let mut kept_idx: Vec<usize> = Vec::new();
    let mut renamed_headers: Vec<String> = Vec::new();
    let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
        BottomSkipBuffer::new(config.exclude_bottom_rows);
    let mut typed_buf = Vec::new();
    let mut projected_buf = Vec::new();
    let mut blank_row_count = 0usize;
    let mut groups: Vec<(String, usize, Vec<Vec<String>>)> = Vec::new();
    let mut group_map: HashMap<String, usize> = HashMap::new();

    source.for_each_row(&target_sheet, config.trim_whitespace, |r_idx, row| {
        if r_idx < header_abs_idx {
            return true;
        }
        if r_idx == header_abs_idx {
            src_headers = split_header_vec(row);
            let (k, r) = build_column_projection(&src_headers, &config.column_rules);
            kept_idx = k;
            renamed_headers = r;
            return true;
        }
        let Some(active_row) = bottom_buf.push(row.to_vec()) else {
            return true;
        };
        if config.skip_empty_rows && active_row.iter().all(CellValue::is_empty) {
            return true;
        }
        let row_ref: &[CellValue] = if is_csv && config.parse_csv_types {
            apply_csv_typing_to_row(&active_row, &blocked_csv_cols, &mut typed_buf);
            &typed_buf
        } else {
            &active_row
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

        let (key_opt, had_blank) = build_composite_split_key(
            row_ref,
            &col_indices,
            &config.split_key_separator,
            blank_mode,
        );
        if had_blank {
            blank_row_count += 1;
        }
        let Some(key) = key_opt else {
            return true;
        };

        if let Some(&g_idx) = group_map.get(&key) {
            groups[g_idx].1 += 1;
            if groups[g_idx].2.len() < sample_cap {
                project_row(row_ref, &kept_idx, &mut projected_buf);
                groups[g_idx].2.push(
                    projected_buf
                        .iter()
                        .take(50)
                        .map(CellValue::to_display_string)
                        .collect(),
                );
            }
        } else {
            let g_idx = groups.len();
            group_map.insert(key.clone(), g_idx);
            project_row(row_ref, &kept_idx, &mut projected_buf);
            let sample = projected_buf
                .iter()
                .take(50)
                .map(CellValue::to_display_string)
                .collect();
            groups.push((key, 1, vec![sample]));
        }
        true
    })?;

    let mut used_names = HashSet::new();
    let effective_tmpl =
        if config.filename_template.trim().is_empty() || config.filename_template.trim() == "{sheet_name}" {
            "{column_value}"
        } else {
            config.filename_template.trim()
        };

    let mut out_groups = Vec::with_capacity(groups.len().min(max_groups.max(1)));
    for (key, row_count, sample_rows) in groups.iter().take(max_groups.max(1)) {
        if config.column_split_output == ColumnSplitOutput::SingleWorkbookSheets {
            let (name, was_trunc, was_dedup) = dedup_sheet_name_31(key, &mut used_names);
            out_groups.push(SplitGroupPreview {
                group_key: key.clone(),
                output_name: name,
                row_count: *row_count,
                sample_rows: sample_rows.clone(),
                was_truncated: was_trunc,
                was_deduplicated: was_dedup,
            });
        } else {
            let raw_name = resolve_split_filename_with_column(
                effective_tmpl,
                source_stem,
                &target_sheet,
                Some(key),
                config.output_format,
            );
            let dedup_name = deduplicate_zip_entry_name(&raw_name, &mut used_names);
            let was_dedup = dedup_name != raw_name;
            out_groups.push(SplitGroupPreview {
                group_key: key.clone(),
                output_name: dedup_name,
                row_count: *row_count,
                sample_rows: sample_rows.clone(),
                was_truncated: false,
                was_deduplicated: was_dedup,
            });
        }
    }

    Ok(SplitOutputPreview {
        split_mode: SplitMode::ByColumn,
        column_split_output: config.column_split_output,
        target_sheet,
        headers: renamed_headers,
        total_groups: groups.len(),
        groups: out_groups,
        blank_row_count,
        warnings,
    })
}

fn deduplicate_sheet_name_31(raw: &str, used: &mut HashSet<String>) -> String {
    let (name, _, _) = dedup_sheet_name_31(raw, used);
    name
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

    let header_abs_idx = config
        .exclude_top_rows
        .saturating_add(config.header_row_no.saturating_sub(1));

    if config.split_mode == SplitMode::ByColumn {
        return split_by_column(
            &mut source,
            &all_sheet_names,
            source_stem,
            config,
            header_abs_idx,
            target,
            is_cancelled,
            on_event,
        );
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
    #[allow(unused_mut)]
    let mut failed_sheets = Vec::new();
    let mut throttler = ProgressThrottler::new(65);

    let header_fmt = if config.style_headers {
        Some(Format::new().set_bold())
    } else {
        None
    };

    let is_csv_source = is_csv_or_tsv_name(source_stem); // fallback checked below if ext missing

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

        let is_csv_sheet = is_csv_source
            || matches!(
                source,
                WorkbookSource::CsvMemory { .. }
            )
            || {
                #[cfg(feature = "desktop")]
                {
                    matches!(source, WorkbookSource::CsvFile { .. })
                }
                #[cfg(not(feature = "desktop"))]
                {
                    false
                }
            };

        let blocked_csv_cols = if is_csv_sheet
            && config.parse_csv_types
            && config.only_convert_columns_without_leading_zeros
        {
            let (blocked, _names) = detect_csv_leading_zero_columns(
                &mut source,
                sheet_name,
                header_abs_idx,
                config.trim_whitespace,
            );
            blocked
        } else {
            HashSet::new()
        };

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
                let mut src_headers: Vec<String> = Vec::new();
                let mut kept_idx: Vec<usize> = Vec::new();
                let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
                    BottomSkipBuffer::new(config.exclude_bottom_rows);
                let mut typed_buf = Vec::new();
                let mut projected_buf = Vec::new();

                let read_res = {
                    let ws = wb.worksheet_from_name(&actual_title).unwrap();
                    source.for_each_row(sheet_name, config.trim_whitespace, |r_idx, row| {
                        if is_cancelled() {
                            return false;
                        }
                        if r_idx < header_abs_idx {
                            return true;
                        }
                        if r_idx == header_abs_idx {
                            src_headers = split_header_vec(row);
                            let (k, renamed) =
                                build_column_projection(&src_headers, &config.column_rules);
                            kept_idx = k;
                            for (c_idx, h_name) in renamed.iter().enumerate() {
                                if let Some(fmt) = header_fmt.as_ref() {
                                    let _ = ws.write_string_with_format(0, c_idx as u16, h_name, fmt);
                                } else {
                                    let _ = ws.write_string(0, c_idx as u16, h_name);
                                }
                                if c_idx >= col_max_len.len() {
                                    col_max_len.resize(c_idx + 1, 0);
                                }
                                if h_name.len() > col_max_len[c_idx] {
                                    col_max_len[c_idx] = h_name.len();
                                }
                            }
                            rows_written = 1;
                            return true;
                        }
                        let Some(active_row) = bottom_buf.push(row.to_vec()) else {
                            return true;
                        };
                        if config.skip_empty_rows && active_row.iter().all(CellValue::is_empty) {
                            return true;
                        }
                        let row_ref: &[CellValue] = if is_csv_sheet && config.parse_csv_types {
                            apply_csv_typing_to_row(&active_row, &blocked_csv_cols, &mut typed_buf);
                            &typed_buf
                        } else {
                            &active_row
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
                        let final_row: &[CellValue] = if !config.column_rules.is_empty() {
                            project_row(row_ref, &kept_idx, &mut projected_buf);
                            &projected_buf
                        } else {
                            row_ref
                        };
                        for (c_idx, cell) in final_row.iter().enumerate() {
                            let _ = cell.write_to_sheet(ws, rows_written as u32, c_idx as u16, None);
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

                let mut src_headers: Vec<String> = Vec::new();
                let mut kept_idx: Vec<usize> = Vec::new();
                let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
                    BottomSkipBuffer::new(config.exclude_bottom_rows);
                let mut typed_buf = Vec::new();
                let mut projected_buf = Vec::new();

                let read_res =
                    source.for_each_row(sheet_name, config.trim_whitespace, |r_idx, row| {
                        if is_cancelled() {
                            return false;
                        }
                        if r_idx < header_abs_idx {
                            return true;
                        }
                        if r_idx == header_abs_idx {
                            src_headers = split_header_vec(row);
                            let (k, renamed) =
                                build_column_projection(&src_headers, &config.column_rules);
                            kept_idx = k;
                            let res = match &mut csv_sink {
                                #[cfg(feature = "desktop")]
                                CsvSink::File(w, _) => w.write_record(&renamed),
                                CsvSink::Memory(w) => w.write_record(&renamed),
                            };
                            if let Err(e) = res {
                                write_err = Some(format!("CSV write error: {}", e));
                                return false;
                            }
                            rows_written = 1;
                            return true;
                        }
                        let Some(active_row) = bottom_buf.push(row.to_vec()) else {
                            return true;
                        };
                        if config.skip_empty_rows && active_row.iter().all(CellValue::is_empty) {
                            return true;
                        }
                        let row_ref: &[CellValue] = if is_csv_sheet && config.parse_csv_types {
                            apply_csv_typing_to_row(&active_row, &blocked_csv_cols, &mut typed_buf);
                            &typed_buf
                        } else {
                            &active_row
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
                        let final_row: &[CellValue] = if !config.column_rules.is_empty() {
                            project_row(row_ref, &kept_idx, &mut projected_buf);
                            &projected_buf
                        } else {
                            row_ref
                        };
                        record_buf.clear();
                        record_buf.extend(final_row.iter().map(CellValue::to_display_string));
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

fn write_slice_to_worksheet(
    wb: &mut Workbook,
    ws_title: &str,
    header_row: Option<&[CellValue]>,
    data_rows: &[Vec<CellValue>],
    header_fmt: Option<&Format>,
    style_headers: bool,
) -> Result<usize, String> {
    let ws = wb
        .add_worksheet()
        .set_name(ws_title)
        .map_err(|e| format!("Worksheet error ('{}'): {}", ws_title, e))?;

    let mut col_max_len: Vec<usize> = Vec::new();
    let mut rows_written = 0usize;

    let mut write_row = |row_idx: u32, row: &[CellValue], fmt: Option<&Format>| {
        for (c_idx, cell) in row.iter().enumerate() {
            let _ = cell.write_to_sheet(ws, row_idx, c_idx as u16, fmt);
            let len = cell.display_len();
            if c_idx >= col_max_len.len() {
                col_max_len.resize(c_idx + 1, 0);
            }
            if len > col_max_len[c_idx] {
                col_max_len[c_idx] = len;
            }
        }
    };

    if let Some(hdr) = header_row {
        write_row(0, hdr, header_fmt);
        rows_written += 1;
    }

    for row in data_rows {
        write_row(rows_written as u32, row, None);
        rows_written += 1;
    }

    if style_headers {
        for (c_idx, &max_len) in col_max_len.iter().enumerate() {
            let width = (max_len + 3).clamp(10, 60) as f64;
            let _ = ws.set_column_width(c_idx as u16, width);
        }
    }

    Ok(rows_written)
}

#[allow(clippy::too_many_arguments)]
fn split_by_column(
    source: &mut WorkbookSource,
    all_sheet_names: &[String],
    source_stem: &str,
    config: &SplitterConfig,
    header_abs_idx: usize,
    mut target: SplitTarget<'_>,
    is_cancelled: &dyn Fn() -> bool,
    on_event: &mut dyn FnMut(SplitEvent),
) -> Result<SplitCoreOutcome, String> {
    let target_sheet = if config.target_sheet.trim().is_empty() {
        all_sheet_names[0].clone()
    } else if let Some(found) = all_sheet_names.iter().find(|s| *s == &config.target_sheet) {
        found.clone()
    } else {
        return Err(format!(
            "Target sheet '{}' not found in workbook.",
            config.target_sheet
        ));
    };

    let col_indices = effective_split_column_indices(config)?;
    let blank_mode = effective_blank_mode(config);

    let is_csv_sheet = matches!(source, WorkbookSource::CsvMemory { .. }) || {
        #[cfg(feature = "desktop")]
        {
            matches!(source, WorkbookSource::CsvFile { .. })
        }
        #[cfg(not(feature = "desktop"))]
        {
            false
        }
    };

    let blocked_csv_cols = if is_csv_sheet
        && config.parse_csv_types
        && config.only_convert_columns_without_leading_zeros
    {
        let (blocked, _names) = detect_csv_leading_zero_columns(
            source,
            &target_sheet,
            header_abs_idx,
            config.trim_whitespace,
        );
        blocked
    } else {
        HashSet::new()
    };

    let mut src_headers: Vec<String> = Vec::new();
    let mut kept_idx: Vec<usize> = Vec::new();
    let mut header_row: Option<Vec<CellValue>> = None;
    let mut groups: Vec<(String, Vec<Vec<CellValue>>)> = Vec::new();
    let mut group_map: HashMap<String, usize> = HashMap::new();
    let mut bottom_buf: BottomSkipBuffer<Vec<CellValue>> =
        BottomSkipBuffer::new(config.exclude_bottom_rows);
    let mut typed_buf = Vec::new();
    let mut projected_buf = Vec::new();

    source.for_each_row(&target_sheet, config.trim_whitespace, |r_idx, row| {
        if is_cancelled() {
            return false;
        }
        if r_idx < header_abs_idx {
            return true;
        }
        if r_idx == header_abs_idx {
            src_headers = split_header_vec(row);
            let (k, renamed) = build_column_projection(&src_headers, &config.column_rules);
            kept_idx = k;
            header_row = Some(renamed.into_iter().map(CellValue::String).collect());
            return true;
        }
        let Some(active_row) = bottom_buf.push(row.to_vec()) else {
            return true;
        };
        if config.skip_empty_rows && active_row.iter().all(CellValue::is_empty) {
            return true;
        }
        let row_ref: &[CellValue] = if is_csv_sheet && config.parse_csv_types {
            apply_csv_typing_to_row(&active_row, &blocked_csv_cols, &mut typed_buf);
            &typed_buf
        } else {
            &active_row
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

        let (key_opt, _) = build_composite_split_key(
            row_ref,
            &col_indices,
            &config.split_key_separator,
            blank_mode,
        );
        let Some(key) = key_opt else {
            return true;
        };

        let out_row = if !config.column_rules.is_empty() {
            project_row(row_ref, &kept_idx, &mut projected_buf);
            projected_buf.clone()
        } else {
            row_ref.to_vec()
        };

        if let Some(&g_idx) = group_map.get(&key) {
            groups[g_idx].1.push(out_row);
        } else {
            let g_idx = groups.len();
            group_map.insert(key.clone(), g_idx);
            groups.push((key, vec![out_row]));
        }
        true
    })?;

    if is_cancelled() {
        on_event(SplitEvent::Cancelled);
        return Ok(SplitCoreOutcome::Cancelled);
    }

    if groups.is_empty() {
        return Err(format!(
            "No data rows found in '{}' after row {}.",
            target_sheet,
            header_abs_idx + 1
        ));
    }

    let total_groups = groups.len();
    on_event(SplitEvent::Started {
        total_sheets: total_groups,
    });

    let header_fmt = if config.style_headers {
        Some(Format::new().set_bold())
    } else {
        None
    };

    let mut sheet_summaries = Vec::new();
    #[cfg(feature = "desktop")]
    let mut output_paths = Vec::new();
    #[allow(unused_mut)]
    let mut failed_sheets = Vec::new();
    let mut throttler = ProgressThrottler::new(65);

    if config.column_split_output == ColumnSplitOutput::SingleWorkbookSheets {
        let mut wb = Workbook::new();
        let mut used_sheet_names = HashSet::new();
        let index_sheet_name = if config.add_index_sheet {
            let idx_name = deduplicate_sheet_name_31("Index", &mut used_sheet_names);
            wb.add_worksheet()
                .set_name(&idx_name)
                .map_err(|e| format!("Worksheet error ('{}'): {}", idx_name, e))?;
            Some(idx_name)
        } else {
            None
        };
        let mut index_entries: Vec<IndexSheetEntry> = Vec::new();
        let mut total_rows_written = 0usize;

        for (idx, (key, rows)) in groups.iter().enumerate() {
            if is_cancelled() {
                on_event(SplitEvent::Cancelled);
                return Ok(SplitCoreOutcome::Cancelled);
            }
            if total_groups <= 25 || throttler.should_emit() {
                on_event(SplitEvent::SheetStarted {
                    index: idx + 1,
                    total: total_groups,
                    sheet_name: key.clone(),
                });
                throttler.mark_emitted();
            }

            let ws_title = deduplicate_sheet_name_31(key, &mut used_sheet_names);
            let rows_written = write_slice_to_worksheet(
                &mut wb,
                &ws_title,
                header_row.as_deref(),
                rows,
                header_fmt.as_ref(),
                config.style_headers,
            )?;
            total_rows_written += rows_written;
            index_entries.push(IndexSheetEntry {
                tab_name: ws_title.clone(),
                source_label: format!("{} ({})", target_sheet, key),
                row_count: rows.len(),
            });

            on_event(SplitEvent::SheetCompleted {
                index: idx + 1,
                total: total_groups,
                sheet_name: key.clone(),
                rows_written,
                filename: ws_title,
            });
            throttler.mark_emitted();
        }

        if let Some(ref idx_name) = index_sheet_name {
            write_index_sheet(&mut wb, idx_name, &index_entries, config.style_headers);
        }

        let tmpl = config.filename_template.trim();
        let out_filename = if tmpl.is_empty() || tmpl == "{sheet_name}" || tmpl == "{column_value}"
        {
            format!("{}_split.xlsx", sanitize_filename(source_stem))
        } else {
            resolve_split_filename_with_column(
                tmpl,
                source_stem,
                &target_sheet,
                Some("all"),
                OutputFormat::Xlsx,
            )
        };

        match &mut target {
            #[cfg(feature = "desktop")]
            SplitTarget::Folder(out_dir) => {
                let out_path = out_dir.join(&out_filename);
                wb.save(&out_path)
                    .map_err(|e| format!("Save error for {:?}: {}", out_path, e))?;
                output_paths.push(out_path);
            }
            SplitTarget::MemoryZip {
                zip,
                options,
                used_names,
            } => {
                let bytes = wb
                    .save_to_buffer()
                    .map_err(|e| format!("Buffer error for '{}': {}", out_filename, e))?;
                let byte_len = bytes.len();
                let entry_name = deduplicate_zip_entry_name(&out_filename, used_names);
                zip.start_file(&entry_name, *options)
                    .map_err(|e| format!("Failed to add '{}' to ZIP: {}", entry_name, e))?;
                zip.write_all(&bytes)
                    .map_err(|e| format!("Failed to write '{}' into ZIP: {}", entry_name, e))?;
                sheet_summaries.push(SplitSheetSummary {
                    filename: entry_name,
                    sheet_name: format!("{} ({} tabs)", target_sheet, total_groups),
                    rows_written: total_rows_written,
                    byte_len,
                });
            }
            SplitTarget::_Phantom(_) => unreachable!(),
        }
    } else {
        let effective_tmpl =
            if config.filename_template.trim().is_empty() || config.filename_template.trim() == "{sheet_name}" {
                "{column_value}"
            } else {
                config.filename_template.trim()
            };

        for (idx, (key, rows)) in groups.iter().enumerate() {
            if is_cancelled() {
                on_event(SplitEvent::Cancelled);
                return Ok(SplitCoreOutcome::Cancelled);
            }
            if total_groups <= 25 || throttler.should_emit() {
                on_event(SplitEvent::SheetStarted {
                    index: idx + 1,
                    total: total_groups,
                    sheet_name: key.clone(),
                });
                throttler.mark_emitted();
            }

            let out_filename = resolve_split_filename_with_column(
                effective_tmpl,
                source_stem,
                &target_sheet,
                Some(key),
                config.output_format,
            );

            match config.output_format {
                OutputFormat::Xlsx => {
                    let mut wb = Workbook::new();
                    let ws_title = sanitize_sheet_name_31(key);
                    let rows_written = write_slice_to_worksheet(
                        &mut wb,
                        &ws_title,
                        header_row.as_deref(),
                        rows,
                        header_fmt.as_ref(),
                        config.style_headers,
                    )?;

                    let final_filename = match &mut target {
                        #[cfg(feature = "desktop")]
                        SplitTarget::Folder(out_dir) => {
                            let out_path = out_dir.join(&out_filename);
                            if let Err(e) = wb.save(&out_path) {
                                let err_str = format!("Save error for {:?}: {}", out_path, e);
                                failed_sheets.push((key.clone(), err_str.clone()));
                                on_event(SplitEvent::SheetFailed {
                                    index: idx + 1,
                                    total: total_groups,
                                    sheet_name: key.clone(),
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
                            let bytes = wb
                                .save_to_buffer()
                                .map_err(|e| format!("Buffer error for '{}': {}", out_filename, e))?;
                            let byte_len = bytes.len();
                            let entry_name = deduplicate_zip_entry_name(&out_filename, used_names);
                            zip.start_file(&entry_name, *options)
                                .map_err(|e| format!("Failed to add '{}' to ZIP: {}", entry_name, e))?;
                            zip.write_all(&bytes)
                                .map_err(|e| format!("Failed to write '{}' into ZIP: {}", entry_name, e))?;
                            sheet_summaries.push(SplitSheetSummary {
                                filename: entry_name.clone(),
                                sheet_name: key.clone(),
                                rows_written,
                                byte_len,
                            });
                            entry_name
                        }
                        SplitTarget::_Phantom(_) => unreachable!(),
                    };

                    on_event(SplitEvent::SheetCompleted {
                        index: idx + 1,
                        total: total_groups,
                        sheet_name: key.clone(),
                        rows_written,
                        filename: final_filename,
                    });
                    throttler.mark_emitted();
                }
                OutputFormat::Csv => {
                    let mut rows_written = 0usize;
                    let mut record_buf: Vec<String> = Vec::new();
                    let mut write_csv_rows = |writer: &mut dyn Write| -> Result<(), String> {
                        let mut wtr = csv::Writer::from_writer(writer);
                        if let Some(hdr) = header_row.as_deref() {
                            record_buf.clear();
                            record_buf.extend(hdr.iter().map(CellValue::to_display_string));
                            wtr.write_record(&record_buf)
                                .map_err(|e| format!("CSV write error: {}", e))?;
                            rows_written += 1;
                        }
                        for row in rows {
                            record_buf.clear();
                            record_buf.extend(row.iter().map(CellValue::to_display_string));
                            wtr.write_record(&record_buf)
                                .map_err(|e| format!("CSV write error: {}", e))?;
                            rows_written += 1;
                        }
                        wtr.flush().map_err(|e| format!("CSV flush error: {}", e))?;
                        Ok(())
                    };

                    let final_filename = match &mut target {
                        #[cfg(feature = "desktop")]
                        SplitTarget::Folder(out_dir) => {
                            let out_path = out_dir.join(&out_filename);
                            let mut file = match fs::File::create(&out_path) {
                                Ok(f) => f,
                                Err(e) => {
                                    let err_str =
                                        format!("CSV creation error for {:?}: {}", out_path, e);
                                    failed_sheets.push((key.clone(), err_str.clone()));
                                    on_event(SplitEvent::SheetFailed {
                                        index: idx + 1,
                                        total: total_groups,
                                        sheet_name: key.clone(),
                                        error: err_str,
                                    });
                                    continue;
                                }
                            };
                            write_csv_rows(&mut file)?;
                            output_paths.push(out_path);
                            out_filename
                        }
                        SplitTarget::MemoryZip {
                            zip,
                            options,
                            used_names,
                        } => {
                            let mut buf = Vec::new();
                            write_csv_rows(&mut buf)?;
                            let byte_len = buf.len();
                            let entry_name = deduplicate_zip_entry_name(&out_filename, used_names);
                            zip.start_file(&entry_name, *options)
                                .map_err(|e| format!("Failed to add '{}' to ZIP: {}", entry_name, e))?;
                            zip.write_all(&buf)
                                .map_err(|e| format!("Failed to write '{}' into ZIP: {}", entry_name, e))?;
                            sheet_summaries.push(SplitSheetSummary {
                                filename: entry_name.clone(),
                                sheet_name: key.clone(),
                                rows_written,
                                byte_len,
                            });
                            entry_name
                        }
                        SplitTarget::_Phantom(_) => unreachable!(),
                    };

                    on_event(SplitEvent::SheetCompleted {
                        index: idx + 1,
                        total: total_groups,
                        sheet_name: key.clone(),
                        rows_written,
                        filename: final_filename,
                    });
                    throttler.mark_emitted();
                }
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

use crate::combiner::{
    extract_unique_ids, is_default_combine_filename, preview_combine_output_paths, run_combine,
    suggest_combine_filename, CombineOutputPreview, CombineProgress, DEFAULT_COMBINE_FILENAME_STEM,
    UniqueIdExtractionResult,
};
use crate::common::{col_index_to_letters, SheetPreview, WorkbookSource};
use crate::config::{
    AlignmentStrategy, AppConfig, BlankKeyMode, ColumnRule, ColumnSplitOutput,
    CombineOutputLayout, ConfigPreset, OutputFormat, PresetsStore, RowFilterLogic,
    RowFilterOperator, RowFilterRule, SeparateTabsGrouping, SheetMode, SplitMode, SplitterConfig,
    ThemeMode, UniqueIdMode,
};
use crate::splitter::{
    get_workbook_sheet_info, preview_split_output_path, run_split, SplitOutputPreview,
    SplitProgress,
};
use crossbeam_channel::{unbounded, Receiver};
use eframe::egui::{self, Color32, RichText, Stroke, Vec2};
use std::collections::{HashSet, VecDeque};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::thread;
use std::time::{Duration, Instant};
use walkdir::WalkDir;

#[derive(PartialEq, Eq, Clone, Copy)]
enum AppTab {
    Combiner,
    Splitter,
}

#[derive(Clone)]
struct FileEntry {
    path: PathBuf,
    display_name: String,
    size_str: String,
    sheet_names: Vec<String>,
    headers: Vec<String>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum RulesScope {
    Combine,
    Split,
}

#[derive(Clone)]
enum PreviewModalKind {
    CombineFile {
        file_idx: usize,
        sheet_name: String,
        max_rows: usize,
    },
    CombineOutput {
        tab_idx: usize,
    },
    SplitSource {
        sheet_name: String,
        max_rows: usize,
    },
    SplitGenerated {
        path: PathBuf,
        sheet_names: Vec<String>,
        sheet_name: String,
        max_rows: usize,
    },
    SplitOutput {
        tab_idx: usize,
    },
}

struct PreviewModalState {
    kind: PreviewModalKind,
    preview: Option<SheetPreview>,
    search: String,
    error: Option<String>,
    req_id: u64,
}

enum AsyncPreviewEvent {
    Sheet {
        req_id: u64,
        cache_key: Option<String>,
        result: Result<SheetPreview, String>,
    },
    CombineOut {
        req_id: u64,
        result: Result<CombineOutputPreview, String>,
    },
    SplitOut {
        req_id: u64,
        result: Result<SplitOutputPreview, String>,
    },
    HeaderReinspect {
        path: PathBuf,
        headers: Vec<String>,
    },
}

fn resolve_effective_dark(ctx: &egui::Context, mode: ThemeMode) -> bool {
    match mode {
        ThemeMode::Dark => true,
        ThemeMode::Light => false,
        ThemeMode::Auto => !matches!(ctx.system_theme(), Some(egui::Theme::Light)),
    }
}

pub fn apply_custom_theme(ctx: &egui::Context, mode: ThemeMode) {
    let is_dark = resolve_effective_dark(ctx, mode);
    if is_dark {
        let mut visuals = egui::Visuals::dark();
        visuals.panel_fill = Color32::from_rgb(24, 24, 27); // Zinc 900
        visuals.window_fill = Color32::from_rgb(30, 30, 36);
        visuals.extreme_bg_color = Color32::from_rgb(18, 18, 20);

        visuals.widgets.noninteractive.bg_fill = Color32::from_rgb(39, 39, 42); // Zinc 800
        visuals.widgets.noninteractive.bg_stroke =
            Stroke::new(1.0_f32, Color32::from_rgb(63, 63, 70));

        visuals.widgets.inactive.bg_fill = Color32::from_rgb(45, 45, 52);
        visuals.widgets.inactive.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(70, 70, 80));

        visuals.widgets.hovered.bg_fill = Color32::from_rgb(79, 70, 229); // Indigo 600
        visuals.widgets.hovered.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(129, 140, 248));

        visuals.widgets.active.bg_fill = Color32::from_rgb(67, 56, 202); // Indigo 700
        visuals.widgets.active.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(165, 180, 252));

        visuals.selection.bg_fill = Color32::from_rgb(79, 70, 229); // Indigo 600
        visuals.selection.stroke = Stroke::new(1.0_f32, Color32::WHITE);

        ctx.set_visuals(visuals);
    } else {
        let mut visuals = egui::Visuals::light();
        visuals.panel_fill = Color32::from_rgb(248, 250, 252); // Slate 50
        visuals.window_fill = Color32::from_rgb(255, 255, 255);
        visuals.extreme_bg_color = Color32::from_rgb(241, 245, 249); // Slate 100

        visuals.widgets.noninteractive.bg_fill = Color32::from_rgb(255, 255, 255);
        visuals.widgets.noninteractive.bg_stroke =
            Stroke::new(1.0_f32, Color32::from_rgb(203, 213, 225)); // Slate 300

        visuals.widgets.inactive.bg_fill = Color32::from_rgb(241, 245, 249);
        visuals.widgets.inactive.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(203, 213, 225));

        visuals.widgets.hovered.bg_fill = Color32::from_rgb(224, 231, 255); // Indigo 100
        visuals.widgets.hovered.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(99, 102, 241));

        visuals.widgets.active.bg_fill = Color32::from_rgb(79, 70, 229); // Indigo 600
        visuals.widgets.active.bg_stroke = Stroke::new(1.0_f32, Color32::from_rgb(67, 56, 202));

        visuals.selection.bg_fill = Color32::from_rgb(79, 70, 229);
        visuals.selection.stroke = Stroke::new(1.0_f32, Color32::WHITE);

        ctx.set_visuals(visuals);
    }
}

const MAX_LOG_LINES: usize = 500;

enum FileScanEvent {
    Entry(FileEntry),
    Finished,
}

pub struct ExcelCombineApp {
    active_tab: AppTab,

    // Combiner state
    config: AppConfig,
    output_filename_is_custom: bool,
    files: Vec<FileEntry>,
    file_paths_set: HashSet<PathBuf>,
    selected_file_idx: Option<usize>,
    scan_rx: Option<Receiver<FileScanEvent>>,
    is_scanning_files: bool,
    is_combining: bool,
    combine_cancel_flag: Arc<AtomicBool>,
    combine_rx: Option<Receiver<CombineProgress>>,
    combine_status: String,
    combine_progress_ratio: f32,
    combine_logs: Vec<String>,
    combine_warnings: Vec<String>,
    combine_last_output: Option<PathBuf>,
    combine_start_time: Option<Instant>,
    combine_elapsed: Option<Duration>,

    // Combiner sheet selection helpers
    all_unique_sheets: Vec<String>,
    selected_sheets_set: HashSet<String>,

    // v2.2.0: Drag-to-reorder, previews, modals & presets
    drag_source_idx: Option<usize>,
    preview_tx: crossbeam_channel::Sender<AsyncPreviewEvent>,
    preview_rx: Receiver<AsyncPreviewEvent>,
    preview_req_counter: u64,
    preview_cache: VecDeque<(String, SheetPreview)>,
    preview_modal: Option<PreviewModalState>,

    combine_out_preview: Option<CombineOutputPreview>,
    combine_out_preview_tab: usize,
    combine_out_preview_dirty: bool,
    combine_out_preview_req_id: u64,
    combine_out_preview_err: Option<String>,

    split_out_preview: Option<SplitOutputPreview>,
    split_out_preview_tab: usize,
    split_out_preview_dirty: bool,
    split_out_preview_req_id: u64,
    split_out_preview_err: Option<String>,

    show_uid_modal: bool,
    uid_preview_cache: Option<UniqueIdExtractionResult>,
    show_split_groups_modal: bool,
    rules_modal_scope: Option<RulesScope>,
    columns_modal_scope: Option<RulesScope>,
    draft_filters: Vec<RowFilterRule>,
    draft_filter_logic: RowFilterLogic,
    draft_column_rules: Vec<ColumnRule>,

    presets: PresetsStore,
    new_preset_name: String,
    selected_combine_preset: String,
    selected_split_preset: String,

    // Splitter state
    splitter_config: SplitterConfig,
    splitter_source: Option<PathBuf>,
    splitter_detected_sheets: Vec<(String, usize)>,
    splitter_selected_sheets: HashSet<String>,
    splitter_preview: Option<SheetPreview>,
    is_splitting: bool,
    split_cancel_flag: Arc<AtomicBool>,
    split_rx: Option<Receiver<SplitProgress>>,
    split_status: String,
    split_progress_ratio: f32,
    split_logs: Vec<String>,
    split_output_files: Vec<PathBuf>,
    split_start_time: Option<Instant>,
    split_elapsed: Option<Duration>,
    last_effective_dark: Option<bool>,
}

impl Default for ExcelCombineApp {
    fn default() -> Self {
        let config = AppConfig::load();
        let splitter_config = SplitterConfig::load();
        let output_filename_is_custom = !is_default_combine_filename(&config.output_filename);

        let mut selected_sheets_set = HashSet::new();
        if let SheetMode::SelectedSubset(ref saved) = config.sheet_mode {
            for s in saved {
                selected_sheets_set.insert(s.clone());
            }
        }

        let (preview_tx, preview_rx) = unbounded();
        let presets = PresetsStore::load();

        let mut app = Self {
            active_tab: AppTab::Combiner,

            config,
            output_filename_is_custom,
            files: Vec::new(),
            file_paths_set: HashSet::new(),
            selected_file_idx: None,
            scan_rx: None,
            is_scanning_files: false,
            is_combining: false,
            combine_cancel_flag: Arc::new(AtomicBool::new(false)),
            combine_rx: None,
            combine_status: "Ready. Add Excel or CSV files to combine.".to_string(),
            combine_progress_ratio: 0.0,
            combine_logs: Vec::new(),
            combine_warnings: Vec::new(),
            combine_last_output: None,
            combine_start_time: None,
            combine_elapsed: None,

            all_unique_sheets: Vec::new(),
            selected_sheets_set,

            drag_source_idx: None,
            preview_tx,
            preview_rx,
            preview_req_counter: 0,
            preview_cache: VecDeque::new(),
            preview_modal: None,

            combine_out_preview: None,
            combine_out_preview_tab: 0,
            combine_out_preview_dirty: false,
            combine_out_preview_req_id: 0,
            combine_out_preview_err: None,

            split_out_preview: None,
            split_out_preview_tab: 0,
            split_out_preview_dirty: false,
            split_out_preview_req_id: 0,
            split_out_preview_err: None,

            show_uid_modal: false,
            uid_preview_cache: None,
            show_split_groups_modal: false,
            rules_modal_scope: None,
            columns_modal_scope: None,
            draft_filters: Vec::new(),
            draft_filter_logic: RowFilterLogic::And,
            draft_column_rules: Vec::new(),

            presets,
            new_preset_name: String::new(),
            selected_combine_preset: String::new(),
            selected_split_preset: String::new(),

            splitter_config,
            splitter_source: None,
            splitter_detected_sheets: Vec::new(),
            splitter_selected_sheets: HashSet::new(),
            splitter_preview: None,
            is_splitting: false,
            split_cancel_flag: Arc::new(AtomicBool::new(false)),
            split_rx: None,
            split_status: "Select an Excel or CSV file to split.".to_string(),
            split_progress_ratio: 0.0,
            split_logs: Vec::new(),
            split_output_files: Vec::new(),
            split_start_time: None,
            split_elapsed: None,
            last_effective_dark: None,
        };

        // If splitter config had a source file, load sheet info
        if !app.splitter_config.source_file.trim().is_empty() {
            let p = PathBuf::from(&app.splitter_config.source_file);
            if p.exists() {
                app.set_splitter_source(p);
            }
        }

        app
    }
}

impl ExcelCombineApp {
    fn add_paths(&mut self, paths: Vec<PathBuf>) {
        if paths.is_empty() {
            return;
        }
        let existing = self.file_paths_set.clone();
        let (tx, rx) = unbounded();
        self.scan_rx = Some(rx);
        self.is_scanning_files = true;

        let header_abs_idx = self
            .config
            .exclude_top_rows
            .saturating_add(self.config.header_row_no.saturating_sub(1));
        let trim = self.config.trim_whitespace;

        thread::spawn(move || {
            let mut seen = existing;
            for path in paths {
                if path.is_file() {
                    if is_excel_or_csv(&path) && seen.insert(path.clone()) {
                        let _ = tx.send(FileScanEvent::Entry(make_file_entry(
                            path,
                            header_abs_idx,
                            trim,
                        )));
                    }
                } else if path.is_dir() {
                    for entry in WalkDir::new(path).into_iter().filter_map(|e| e.ok()) {
                        let p = entry.path().to_path_buf();
                        if p.is_file() && is_excel_or_csv(&p) && seen.insert(p.clone()) {
                            let _ = tx.send(FileScanEvent::Entry(make_file_entry(
                                p,
                                header_abs_idx,
                                trim,
                            )));
                        }
                    }
                }
            }
            let _ = tx.send(FileScanEvent::Finished);
        });
    }

    fn check_file_scan(&mut self) {
        let mut added_any = false;
        let mut finished = false;
        if let Some(rx) = &self.scan_rx {
            while let Ok(ev) = rx.try_recv() {
                match ev {
                    FileScanEvent::Entry(entry) => {
                        if self.file_paths_set.insert(entry.path.clone()) {
                            self.files.push(entry);
                            added_any = true;
                        }
                    }
                    FileScanEvent::Finished => {
                        finished = true;
                    }
                }
            }
        }
        if added_any {
            self.refresh_sheet_inventory();
            self.update_suggested_output_filename();
            self.combine_out_preview_dirty = true;
            self.uid_preview_cache = None;
        }
        if finished {
            self.is_scanning_files = false;
            self.scan_rx = None;
        }
    }

    fn push_combine_log(&mut self, line: String) {
        if self.combine_logs.len() >= MAX_LOG_LINES {
            self.combine_logs.remove(0);
        }
        self.combine_logs.push(line);
    }

    fn push_split_log(&mut self, line: String) {
        if self.split_logs.len() >= MAX_LOG_LINES {
            self.split_logs.remove(0);
        }
        self.split_logs.push(line);
    }

    fn update_suggested_output_filename(&mut self) {
        if self.output_filename_is_custom {
            return;
        }
        let names: Vec<String> = self.files.iter().map(|f| f.display_name.clone()).collect();
        self.config.output_filename = suggest_combine_filename(&names, self.config.output_format);
    }

    fn save_combine_config(&self) {
        if self.output_filename_is_custom {
            self.config.save();
        } else {
            let mut copy = self.config.clone();
            let ext = match copy.output_format {
                OutputFormat::Xlsx => ".xlsx",
                OutputFormat::Csv => ".csv",
            };
            copy.output_filename = format!("{}{}", DEFAULT_COMBINE_FILENAME_STEM, ext);
            copy.save();
        }
    }

    fn refresh_sheet_inventory(&mut self) {
        let mut sheets = Vec::new();
        for f in &self.files {
            for s in &f.sheet_names {
                if !sheets.contains(s) {
                    sheets.push(s.clone());
                }
            }
        }
        self.all_unique_sheets = sheets;
    }

    pub fn theme_mode(&self) -> ThemeMode {
        self.config.theme
    }

    fn refresh_splitter_preview(&mut self) {
        let Some(path) = self.splitter_source.as_ref() else {
            self.splitter_preview = None;
            self.split_out_preview = None;
            return;
        };
        let target = if self.splitter_config.target_sheet.trim().is_empty() {
            self.splitter_detected_sheets
                .first()
                .map(|(n, _)| n.clone())
                .unwrap_or_default()
        } else {
            self.splitter_config.target_sheet.clone()
        };
        match WorkbookSource::open(path)
            .and_then(|mut s| s.preview_sheet_bounded(&target, false, 12, 30, false))
        {
            Ok(preview) => self.splitter_preview = Some(preview),
            Err(_) => self.splitter_preview = None,
        }
        self.split_out_preview_dirty = true;
    }

    fn set_splitter_source(&mut self, path: PathBuf) {
        self.splitter_source = Some(path.clone());
        self.splitter_config.source_file = path.to_string_lossy().to_string();
        if self.splitter_config.output_folder.trim().is_empty() {
            if let Some(parent) = path.parent() {
                self.splitter_config.output_folder = parent.to_string_lossy().to_string();
            }
        }

        match get_workbook_sheet_info(&path) {
            Ok(sheets) => {
                self.splitter_selected_sheets.clear();
                for (name, _) in &sheets {
                    self.splitter_selected_sheets.insert(name.clone());
                }
                self.splitter_detected_sheets = sheets;
                if let Some((first_sheet, _)) = self.splitter_detected_sheets.first() {
                    if self.splitter_config.target_sheet.is_empty()
                        || !self
                            .splitter_detected_sheets
                            .iter()
                            .any(|(n, _)| n == &self.splitter_config.target_sheet)
                    {
                        self.splitter_config.target_sheet = first_sheet.clone();
                    }
                }
                self.refresh_splitter_preview();
                self.split_status = format!(
                    "Loaded {} sheets from {:?}",
                    self.splitter_detected_sheets.len(),
                    path.file_name().unwrap_or_default()
                );
            }
            Err(e) => {
                self.splitter_detected_sheets.clear();
                self.splitter_preview = None;
                self.split_status = format!("Error reading workbook: {}", e);
            }
        }
    }

    fn start_combining(&mut self) {
        if self.files.is_empty() {
            self.combine_status = "No files selected!".to_string();
            return;
        }

        // Synchronize selected sheets if in subset mode
        if let SheetMode::SelectedSubset(_) = self.config.sheet_mode {
            let list: Vec<String> = self.selected_sheets_set.iter().cloned().collect();
            self.config.sheet_mode = SheetMode::SelectedSubset(list);
        }

        self.save_combine_config();
        self.is_combining = true;
        self.combine_progress_ratio = 0.0;
        self.combine_logs.clear();
        self.combine_warnings.clear();
        self.combine_last_output = None;
        self.combine_start_time = Some(Instant::now());
        self.combine_elapsed = None;
        self.combine_cancel_flag.store(false, Ordering::Relaxed);
        self.combine_status = format!("Combining {} files...", self.files.len());

        let (tx, rx) = unbounded();
        self.combine_rx = Some(rx);

        let files: Vec<PathBuf> = self.files.iter().map(|f| f.path.clone()).collect();
        let config = self.config.clone();
        let cancel_flag = self.combine_cancel_flag.clone();

        thread::spawn(move || {
            run_combine(files, config, tx, cancel_flag);
        });
    }

    fn cancel_combining(&mut self) {
        if self.is_combining {
            self.combine_cancel_flag.store(true, Ordering::Relaxed);
            self.combine_status = "Stopping combination...".to_string();
        }
    }

    fn start_splitting(&mut self) {
        let source = match &self.splitter_source {
            Some(s) if s.exists() => s.clone(),
            _ => {
                self.split_status = "Please select a valid source workbook first.".to_string();
                return;
            }
        };

        if self.splitter_selected_sheets.is_empty() {
            self.split_status = "Please select at least one sheet to split.".to_string();
            return;
        }

        self.splitter_config.sheets_to_split = self.splitter_selected_sheets.iter().cloned().collect();
        self.splitter_config.save();

        self.is_splitting = true;
        self.split_progress_ratio = 0.0;
        self.split_logs.clear();
        self.split_output_files.clear();
        self.split_start_time = Some(Instant::now());
        self.split_elapsed = None;
        self.split_cancel_flag.store(false, Ordering::Relaxed);
        self.split_status = format!("Splitting {} sheets...", self.splitter_config.sheets_to_split.len());

        let (tx, rx) = unbounded();
        self.split_rx = Some(rx);

        let config = self.splitter_config.clone();
        let cancel_flag = self.split_cancel_flag.clone();

        thread::spawn(move || {
            run_split(source, config, tx, cancel_flag);
        });
    }

    fn cancel_splitting(&mut self) {
        if self.is_splitting {
            self.split_cancel_flag.store(true, Ordering::Relaxed);
            self.split_status = "Stopping split operation...".to_string();
        }
    }

    fn check_combine_progress(&mut self) {
        let msgs: Vec<_> = self
            .combine_rx
            .as_ref()
            .map(|rx| rx.try_iter().collect())
            .unwrap_or_default();
        for msg in msgs {
            match msg {
                CombineProgress::FileStarted { index, total, filename } => {
                    self.combine_progress_ratio = (index as f32 - 1.0) / total as f32;
                    self.combine_status = format!("Processing ({}/{}): {}", index, total, filename);
                }
                CombineProgress::FileCompleted { index, total, filename, rows_added } => {
                    self.combine_progress_ratio = index as f32 / total as f32;
                    self.push_combine_log(format!("[OK] {} -> {} rows merged", filename, rows_added));
                }
                CombineProgress::FileFailed { filename, error } => {
                    self.push_combine_log(format!("[ERROR] {}: {}", filename, error));
                }
                CombineProgress::Warning { message } => {
                    self.combine_warnings.push(message.clone());
                    self.push_combine_log(format!("[WARN] {}", message));
                }
                CombineProgress::Cancelled => {
                    self.is_combining = false;
                    self.combine_elapsed = self.combine_start_time.take().map(|t| t.elapsed());
                    self.combine_status = "Operation cancelled by user.".to_string();
                    self.push_combine_log("[CANCELLED] Process halted by user.".to_string());
                }
                CombineProgress::Finished {
                    total_rows,
                    output_path,
                    failed_files,
                    warnings,
                } => {
                    self.is_combining = false;
                    self.combine_elapsed = self.combine_start_time.take().map(|t| t.elapsed());
                    self.combine_progress_ratio = 1.0;
                    self.combine_last_output = Some(output_path.clone());

                    let time_suffix = self
                        .combine_elapsed
                        .map(|d| format!(" in {}", format_duration(d)))
                        .unwrap_or_default();

                    if failed_files.is_empty() {
                        self.combine_status = format!(
                            "Complete! Combined {} data rows into {:?}{}",
                            total_rows,
                            output_path.file_name().unwrap_or_default(),
                            time_suffix
                        );
                        self.push_combine_log(format!(
                            "Output file saved: {:?}{}",
                            output_path, time_suffix
                        ));
                    } else {
                        self.combine_status = format!(
                            "Finished with {} warnings! Combined {} data rows{}.",
                            failed_files.len() + warnings.len(),
                            total_rows,
                            time_suffix
                        );
                    }
                }
                CombineProgress::FatalError { error } => {
                    self.is_combining = false;
                    self.combine_elapsed = self.combine_start_time.take().map(|t| t.elapsed());
                    self.combine_status = format!("Fatal error: {}", error);
                    self.push_combine_log(format!("[FATAL] {}", error));
                }
            }
        }
    }

    fn check_split_progress(&mut self) {
        let msgs: Vec<_> = self
            .split_rx
            .as_ref()
            .map(|rx| rx.try_iter().collect())
            .unwrap_or_default();
        for msg in msgs {
            match msg {
                SplitProgress::Started { total_sheets } => {
                    self.split_status = format!("Splitting {} sheets...", total_sheets);
                }
                SplitProgress::SheetStarted { index, total, sheet_name } => {
                    self.split_progress_ratio = (index as f32 - 1.0) / total as f32;
                    self.split_status = format!("Splitting ({}/{}): {}", index, total, sheet_name);
                }
                SplitProgress::SheetCompleted { index, total, sheet_name, rows_written, output_path } => {
                    self.split_progress_ratio = index as f32 / total as f32;
                    self.push_split_log(format!(
                        "[OK] '{}' -> {} rows written to {:?}",
                        sheet_name,
                        rows_written,
                        output_path.file_name().unwrap_or_default()
                    ));
                    self.split_output_files.push(output_path);
                }
                SplitProgress::SheetFailed { sheet_name, error, .. } => {
                    self.push_split_log(format!("[ERROR] Sheet '{}': {}", sheet_name, error));
                }
                SplitProgress::Cancelled => {
                    self.is_splitting = false;
                    self.split_elapsed = self.split_start_time.take().map(|t| t.elapsed());
                    self.split_status = "Split operation cancelled by user.".to_string();
                    self.push_split_log("[CANCELLED] Process halted.".to_string());
                }
                SplitProgress::Finished { total_sheets, output_files, failed_sheets } => {
                    self.is_splitting = false;
                    self.split_elapsed = self.split_start_time.take().map(|t| t.elapsed());
                    self.split_progress_ratio = 1.0;
                    let time_suffix = self
                        .split_elapsed
                        .map(|d| format!(" in {}", format_duration(d)))
                        .unwrap_or_default();
                    if failed_sheets.is_empty() {
                        self.split_status = format!(
                            "Success! Successfully split into {} files{}.",
                            total_sheets, time_suffix
                        );
                    } else {
                        self.split_status = format!(
                            "Finished with {} errors ({} sheets generated){}.",
                            failed_sheets.len(),
                            output_files.len(),
                            time_suffix
                        );
                    }
                }
                SplitProgress::FatalError { error } => {
                    self.is_splitting = false;
                    self.split_elapsed = self.split_start_time.take().map(|t| t.elapsed());
                    self.split_status = format!("Fatal error: {}", error);
                    self.push_split_log(format!("[FATAL] {}", error));
                }
            }
        }
    }
}

fn format_duration(d: Duration) -> String {
    let total_secs = d.as_secs();
    if total_secs < 60 {
        format!("{:.1}s", d.as_secs_f64())
    } else if total_secs < 3600 {
        format!("{}m {:02}s", total_secs / 60, total_secs % 60)
    } else {
        format!(
            "{}h {:02}m {:02}s",
            total_secs / 3600,
            (total_secs % 3600) / 60,
            total_secs % 60
        )
    }
}

fn render_timing_label(
    ui: &mut egui::Ui,
    is_running: bool,
    start_time: Option<Instant>,
    elapsed_done: Option<Duration>,
    progress_ratio: f32,
) {
    if is_running {
        if let Some(start) = start_time {
            let elapsed = start.elapsed();
            let remaining_str = if progress_ratio > 0.01 && progress_ratio < 1.0 {
                let rem_secs =
                    elapsed.as_secs_f64() * (1.0 - progress_ratio as f64) / progress_ratio as f64;
                format!("~{}", format_duration(Duration::from_secs_f64(rem_secs)))
            } else {
                "calculating...".to_string()
            };
            ui.label(
                RichText::new(format!(
                    "⏱ Elapsed: {}  •  Remaining: {}",
                    format_duration(elapsed),
                    remaining_str
                ))
                .small()
                .color(Color32::from_rgb(165, 180, 252)),
            );
        }
    } else if let Some(elapsed) = elapsed_done {
        ui.label(
            RichText::new(format!("⏱ Time taken: {}", format_duration(elapsed)))
                .small()
                .color(Color32::from_rgb(52, 211, 153)),
        );
    }
}

fn is_excel_or_csv(p: &Path) -> bool {
    let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("").to_lowercase();
    matches!(ext.as_str(), "xlsx" | "xls" | "xlsm" | "xlsb" | "csv" | "tsv")
}

fn make_file_entry(path: PathBuf, header_abs_idx: usize, trim: bool) -> FileEntry {
    let display_name = path
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_else(|| "Unknown".to_string());

    let size_bytes = fs::metadata(&path).map(|m| m.len()).unwrap_or(0);
    let size_str = if size_bytes < 1024 {
        format!("{} B", size_bytes)
    } else if size_bytes < 1024 * 1024 {
        format!("{:.1} KB", size_bytes as f64 / 1024.0)
    } else {
        format!("{:.2} MB", size_bytes as f64 / (1024.0 * 1024.0))
    };

    let ext = path.extension().and_then(|e| e.to_str()).unwrap_or("").to_lowercase();
    let (sheet_names, headers) = if matches!(ext.as_str(), "csv" | "tsv") {
        let hdr = WorkbookSource::open(&path)
            .and_then(|mut s| s.read_header_row("CSV", header_abs_idx, trim))
            .unwrap_or_default();
        (vec!["(CSV)".to_string()], hdr)
    } else if let Ok(mut src) = WorkbookSource::open(&path) {
        let names = src.sheet_names();
        let hdr = names
            .first()
            .and_then(|s| src.read_header_row(s, header_abs_idx, trim).ok())
            .unwrap_or_default();
        (names, hdr)
    } else {
        (Vec::new(), Vec::new())
    };

    FileEntry {
        path,
        display_name,
        size_str,
        sheet_names,
        headers,
    }
}

impl eframe::App for ExcelCombineApp {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        let effective_dark = resolve_effective_dark(ctx, self.config.theme);
        if self.last_effective_dark != Some(effective_dark) {
            apply_custom_theme(ctx, self.config.theme);
            self.last_effective_dark = Some(effective_dark);
        }

        self.check_file_scan();
        self.check_combine_progress();
        self.check_split_progress();
        self.check_preview_events();
        self.dispatch_dirty_output_previews();
        self.handle_global_shortcuts(ctx);

        // Handle Drag & Drop onto the application window
        ctx.input(|i| {
            if !i.raw.dropped_files.is_empty() {
                let paths: Vec<PathBuf> = i
                    .raw
                    .dropped_files
                    .iter()
                    .filter_map(|f| f.path.clone())
                    .collect();

                if self.active_tab == AppTab::Combiner {
                    self.add_paths(paths);
                } else if let Some(first) = paths.into_iter().next() {
                    if is_excel_or_csv(&first) {
                        self.set_splitter_source(first);
                    }
                }
            }
        });

        // Request repaint while processing
        if self.is_combining || self.is_splitting || self.is_scanning_files {
            ctx.request_repaint_after(std::time::Duration::from_millis(100));
        }

        egui::CentralPanel::default().show(ctx, |ui| {
            ui.add_space(4.0);

            // Tab Header Bar
            ui.horizontal(|ui| {
                ui.heading("📊 Excel & CSV Toolset");
                ui.add_space(20.0);

                let combiner_tab_btn = ui.selectable_label(self.active_tab == AppTab::Combiner, "📊 Combiner");
                if combiner_tab_btn.clicked() {
                    self.active_tab = AppTab::Combiner;
                }

                let splitter_tab_btn = ui.selectable_label(self.active_tab == AppTab::Splitter, "✂ Splitter");
                if splitter_tab_btn.clicked() {
                    self.active_tab = AppTab::Splitter;
                }

                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    let mut theme_changed = false;
                    if ui
                        .selectable_label(self.config.theme == ThemeMode::Dark, "Dark")
                        .clicked()
                    {
                        self.config.theme = ThemeMode::Dark;
                        theme_changed = true;
                    }
                    if ui
                        .selectable_label(self.config.theme == ThemeMode::Light, "Light")
                        .clicked()
                    {
                        self.config.theme = ThemeMode::Light;
                        theme_changed = true;
                    }
                    if ui
                        .selectable_label(self.config.theme == ThemeMode::Auto, "Auto")
                        .clicked()
                    {
                        self.config.theme = ThemeMode::Auto;
                        theme_changed = true;
                    }
                    ui.weak("Theme:");
                    if theme_changed {
                        apply_custom_theme(ctx, self.config.theme);
                        self.last_effective_dark =
                            Some(resolve_effective_dark(ctx, self.config.theme));
                        self.save_combine_config();
                    }
                });
            });

            ui.separator();

            match self.active_tab {
                AppTab::Combiner => self.render_combiner_tab(ui),
                AppTab::Splitter => self.render_splitter_tab(ui),
            }
        });

        // Floating modals (always above central panel, Esc closes)
        self.render_preview_modal(ctx);
        self.render_uid_preview_modal(ctx);
        self.render_split_groups_modal(ctx);
        self.render_filters_modal(ctx);
        self.render_columns_modal(ctx);
    }
}

impl ExcelCombineApp {
    fn next_preview_req_id(&mut self) -> u64 {
        self.preview_req_counter += 1;
        self.preview_req_counter
    }

    fn cache_get_preview(&mut self, key: &str) -> Option<SheetPreview> {
        let pos = self.preview_cache.iter().position(|(k, _)| k == key)?;
        let (_, val) = self.preview_cache.remove(pos)?;
        self.preview_cache.push_back((key.to_string(), val.clone()));
        Some(val)
    }

    fn cache_put_preview(&mut self, key: String, val: SheetPreview) {
        if let Some(pos) = self.preview_cache.iter().position(|(k, _)| k == &key) {
            self.preview_cache.remove(pos);
        }
        self.preview_cache.push_back((key, val));
        while self.preview_cache.len() > 5 {
            self.preview_cache.pop_front();
        }
    }

    fn evict_cache_for_path(&mut self, path: &Path) {
        let prefix = format!("{}::", path.to_string_lossy());
        self.preview_cache.retain(|(k, _)| !k.starts_with(&prefix));
    }

    fn check_preview_events(&mut self) {
        let events: Vec<_> = self.preview_rx.try_iter().collect();
        for ev in events {
            match ev {
                AsyncPreviewEvent::Sheet {
                    req_id,
                    cache_key,
                    result,
                } => {
                    if let Ok(ref p) = result {
                        if let Some(ck) = cache_key {
                            self.cache_put_preview(ck, p.clone());
                        }
                    }
                    if let Some(ref mut modal) = self.preview_modal {
                        if modal.req_id == req_id {
                            match result {
                                Ok(p) => {
                                    modal.preview = Some(p);
                                    modal.error = None;
                                }
                                Err(e) => modal.error = Some(e),
                            }
                        }
                    }
                }
                AsyncPreviewEvent::CombineOut { req_id, result } => {
                    if req_id == self.combine_out_preview_req_id {
                        match result {
                            Ok(p) => {
                                if self.combine_out_preview_tab >= p.tabs.len() {
                                    self.combine_out_preview_tab = 0;
                                }
                                self.combine_out_preview = Some(p);
                                self.combine_out_preview_err = None;
                            }
                            Err(e) => {
                                self.combine_out_preview_err = Some(e);
                            }
                        }
                    }
                }
                AsyncPreviewEvent::SplitOut { req_id, result } => {
                    if req_id == self.split_out_preview_req_id {
                        match result {
                            Ok(p) => {
                                if self.split_out_preview_tab >= p.groups.len() {
                                    self.split_out_preview_tab = 0;
                                }
                                self.split_out_preview = Some(p);
                                self.split_out_preview_err = None;
                            }
                            Err(e) => {
                                self.split_out_preview_err = Some(e);
                            }
                        }
                    }
                }
                AsyncPreviewEvent::HeaderReinspect { path, headers } => {
                    if let Some(f) = self.files.iter_mut().find(|f| f.path == path) {
                        f.headers = headers;
                    }
                }
            }
        }
    }

    fn dispatch_dirty_output_previews(&mut self) {
        if self.combine_out_preview_dirty {
            self.combine_out_preview_dirty = false;
            if self.files.is_empty() {
                self.combine_out_preview = None;
                self.combine_out_preview_err = None;
            } else {
                let req_id = self.next_preview_req_id();
                self.combine_out_preview_req_id = req_id;
                let paths: Vec<PathBuf> = self.files.iter().map(|f| f.path.clone()).collect();
                let mut cfg = self.config.clone();
                if let SheetMode::SelectedSubset(_) = cfg.sheet_mode {
                    cfg.sheet_mode =
                        SheetMode::SelectedSubset(self.selected_sheets_set.iter().cloned().collect());
                }
                let rows_per_file = cfg.preview_rows_per_file.clamp(1, 50);
                let tx = self.preview_tx.clone();
                thread::spawn(move || {
                    let result = preview_combine_output_paths(&paths, &cfg, rows_per_file, 20);
                    let _ = tx.send(AsyncPreviewEvent::CombineOut { req_id, result });
                });
            }
        }

        if self.split_out_preview_dirty {
            self.split_out_preview_dirty = false;
            let Some(source) = self.splitter_source.clone() else {
                self.split_out_preview = None;
                self.split_out_preview_err = None;
                return;
            };
            let req_id = self.next_preview_req_id();
            self.split_out_preview_req_id = req_id;
            let mut cfg = self.splitter_config.clone();
            cfg.sheets_to_split = self.splitter_selected_sheets.iter().cloned().collect();
            let tx = self.preview_tx.clone();
            thread::spawn(move || {
                let result = preview_split_output_path(&source, &cfg, 40);
                let _ = tx.send(AsyncPreviewEvent::SplitOut { req_id, result });
            });
        }
    }

    fn reinspect_all_file_headers(&self) {
        let header_abs_idx = self
            .config
            .exclude_top_rows
            .saturating_add(self.config.header_row_no.saturating_sub(1));
        let trim = self.config.trim_whitespace;
        let items: Vec<(PathBuf, String)> = self
            .files
            .iter()
            .map(|f| {
                (
                    f.path.clone(),
                    f.sheet_names
                        .first()
                        .cloned()
                        .unwrap_or_else(|| "CSV".to_string()),
                )
            })
            .collect();
        let tx = self.preview_tx.clone();
        thread::spawn(move || {
            for (path, sheet) in items {
                let headers = WorkbookSource::open(&path)
                    .and_then(|mut s| s.read_header_row(&sheet, header_abs_idx, trim))
                    .unwrap_or_default();
                let _ = tx.send(AsyncPreviewEvent::HeaderReinspect { path, headers });
            }
        });
    }

    fn open_combine_file_preview(&mut self, file_idx: usize, sheet_name: String, max_rows: usize) {
        let Some(entry) = self.files.get(file_idx) else {
            return;
        };
        let path = entry.path.clone();
        let target_sheet = if sheet_name.is_empty() {
            entry.sheet_names.first().cloned().unwrap_or_default()
        } else {
            sheet_name
        };
        let cache_key = format!("{}::{}::{}", path.to_string_lossy(), target_sheet, max_rows);
        let req_id = self.next_preview_req_id();
        if let Some(cached) = self.cache_get_preview(&cache_key) {
            self.preview_modal = Some(PreviewModalState {
                kind: PreviewModalKind::CombineFile {
                    file_idx,
                    sheet_name: target_sheet,
                    max_rows,
                },
                preview: Some(cached),
                search: String::new(),
                error: None,
                req_id,
            });
            return;
        }
        self.preview_modal = Some(PreviewModalState {
            kind: PreviewModalKind::CombineFile {
                file_idx,
                sheet_name: target_sheet.clone(),
                max_rows,
            },
            preview: None,
            search: String::new(),
            error: None,
            req_id,
        });
        let tx = self.preview_tx.clone();
        thread::spawn(move || {
            let result = WorkbookSource::open(&path)
                .and_then(|mut s| s.preview_sheet_bounded(&target_sheet, false, max_rows, 50, false));
            let _ = tx.send(AsyncPreviewEvent::Sheet {
                req_id,
                cache_key: Some(cache_key),
                result,
            });
        });
    }

    fn open_split_source_preview(&mut self, sheet_name: String, max_rows: usize) {
        let Some(path) = self.splitter_source.clone() else {
            return;
        };
        let target_sheet = if sheet_name.is_empty() {
            self.splitter_config.target_sheet.clone()
        } else {
            sheet_name
        };
        let req_id = self.next_preview_req_id();
        self.preview_modal = Some(PreviewModalState {
            kind: PreviewModalKind::SplitSource {
                sheet_name: target_sheet.clone(),
                max_rows,
            },
            preview: None,
            search: String::new(),
            error: None,
            req_id,
        });
        let tx = self.preview_tx.clone();
        thread::spawn(move || {
            let result = WorkbookSource::open(&path)
                .and_then(|mut s| s.preview_sheet_bounded(&target_sheet, false, max_rows, 50, false));
            let _ = tx.send(AsyncPreviewEvent::Sheet {
                req_id,
                cache_key: None,
                result,
            });
        });
    }

    fn open_split_generated_preview(&mut self, path: PathBuf, max_rows: usize) {
        let sheet_names = WorkbookSource::open(&path)
            .map(|s| s.sheet_names())
            .unwrap_or_default();
        let first_sheet = sheet_names.first().cloned().unwrap_or_default();
        let req_id = self.next_preview_req_id();
        self.preview_modal = Some(PreviewModalState {
            kind: PreviewModalKind::SplitGenerated {
                path: path.clone(),
                sheet_names,
                sheet_name: first_sheet.clone(),
                max_rows,
            },
            preview: None,
            search: String::new(),
            error: None,
            req_id,
        });
        let tx = self.preview_tx.clone();
        thread::spawn(move || {
            let result = WorkbookSource::open(&path)
                .and_then(|mut s| s.preview_sheet_bounded(&first_sheet, false, max_rows, 50, false));
            let _ = tx.send(AsyncPreviewEvent::Sheet {
                req_id,
                cache_key: None,
                result,
            });
        });
    }

    fn handle_global_shortcuts(&mut self, ctx: &egui::Context) {
        let wants_kb = ctx.wants_keyboard_input();

        if ctx.input(|i| i.key_pressed(egui::Key::Escape)) {
            if self.preview_modal.is_some() {
                self.preview_modal = None;
                return;
            }
            if self.show_uid_modal {
                self.show_uid_modal = false;
                return;
            }
            if self.show_split_groups_modal {
                self.show_split_groups_modal = false;
                return;
            }
            if self.rules_modal_scope.is_some() {
                self.rules_modal_scope = None;
                return;
            }
            if self.columns_modal_scope.is_some() {
                self.columns_modal_scope = None;
                return;
            }
        }

        // ArrowUp / ArrowDown cycle files ONLY while preview modal is open (NO queue reorder shortcuts!)
        if let Some(ref modal) = self.preview_modal {
            if !wants_kb {
                if let PreviewModalKind::CombineFile {
                    file_idx, max_rows, ..
                } = modal.kind.clone()
                {
                    if ctx.input(|i| i.key_pressed(egui::Key::ArrowUp)) && file_idx > 0 {
                        let next = file_idx - 1;
                        let sn = self.files[next]
                            .sheet_names
                            .first()
                            .cloned()
                            .unwrap_or_default();
                        self.open_combine_file_preview(next, sn, max_rows);
                        return;
                    }
                    if ctx.input(|i| i.key_pressed(egui::Key::ArrowDown))
                        && file_idx + 1 < self.files.len()
                    {
                        let next = file_idx + 1;
                        let sn = self.files[next]
                            .sheet_names
                            .first()
                            .cloned()
                            .unwrap_or_default();
                        self.open_combine_file_preview(next, sn, max_rows);
                        return;
                    }
                }
            }
            return;
        }

        if wants_kb {
            return;
        }

        // Space = quick preview selected file
        if ctx.input(|i| i.key_pressed(egui::Key::Space)) && self.active_tab == AppTab::Combiner {
            if let Some(idx) = self.selected_file_idx {
                if let Some(entry) = self.files.get(idx) {
                    let sn = entry.sheet_names.first().cloned().unwrap_or_default();
                    self.open_combine_file_preview(idx, sn, 50);
                }
            }
        }

        // Ctrl+Enter = run Combine / Split
        if ctx.input(|i| i.modifiers.command && i.key_pressed(egui::Key::Enter)) {
            if self.active_tab == AppTab::Combiner && !self.is_combining && !self.files.is_empty() {
                self.start_combining();
            } else if self.active_tab == AppTab::Splitter
                && !self.is_splitting
                && self.splitter_source.is_some()
            {
                self.start_splitting();
            }
        }
    }

    fn discovered_headers_for_scope(&self, scope: RulesScope) -> Vec<String> {
        let mut seen = HashSet::new();
        let mut out = Vec::new();
        let mut push = |h: &str| {
            let t = h.trim();
            if !t.is_empty() && seen.insert(t.to_lowercase()) {
                out.push(t.to_string());
            }
        };
        match scope {
            RulesScope::Combine => {
                for f in &self.files {
                    for h in &f.headers {
                        push(h);
                    }
                }
            }
            RulesScope::Split => {
                if let Some(ref p) = self.splitter_preview {
                    let hdr_idx = self
                        .splitter_config
                        .exclude_top_rows
                        .saturating_add(self.splitter_config.header_row_no.saturating_sub(1));
                    if let Some(row) = p.rows.get(hdr_idx) {
                        for h in row {
                            push(h);
                        }
                    }
                }
            }
        }
        out
    }

    fn render_combiner_output_preview_card(&mut self, ui: &mut egui::Ui) {
        let card_height = 220.0;
        let frame_resp = egui::Frame::group(ui.style())
            .inner_margin(egui::Margin::same(8.0))
            .show(ui, |ui| {
                ui.set_min_height(card_height);
                ui.set_max_height(card_height);
                ui.set_width(ui.available_width());

                ui.horizontal(|ui| {
                    ui.label(RichText::new("Output Preview").strong());
                    if let Some(ref p) = self.combine_out_preview {
                        let warn = if p.warnings.is_empty() {
                            String::new()
                        } else {
                            format!(" • ⚠{}", p.warnings.len())
                        };
                        ui.weak(format!("{} tab(s){}", p.total_tabs, warn));
                    } else if self.files.is_empty() {
                        ui.weak("No files");
                    } else {
                        ui.weak("Loading…");
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let can_expand = self.combine_out_preview.is_some();
                        if ui
                            .add_enabled(can_expand, egui::Button::new("⤢").small())
                            .on_hover_text("Open full output preview popup")
                            .clicked()
                        {
                            self.preview_modal = Some(PreviewModalState {
                                kind: PreviewModalKind::CombineOutput {
                                    tab_idx: self.combine_out_preview_tab,
                                },
                                preview: None,
                                search: String::new(),
                                error: None,
                                req_id: 0,
                            });
                        }
                        if ui
                            .add(
                                egui::DragValue::new(&mut self.config.preview_rows_per_file)
                                    .range(1..=50),
                            )
                            .on_hover_text("Sample data rows per file (excluding header)")
                            .changed()
                        {
                            self.combine_out_preview_dirty = true;
                        }
                        ui.weak("Rows/file:");
                    });
                });

                if let Some(ref err) = self.combine_out_preview_err {
                    ui.colored_label(Color32::from_rgb(248, 113, 113), err);
                    return;
                }

                let Some(ref p) = self.combine_out_preview else {
                    ui.centered_and_justified(|ui| {
                        ui.weak("Add Excel or CSV files to see a lightweight output preview.");
                    });
                    return;
                };

                if p.tabs.len() > 1 {
                    egui::ScrollArea::horizontal()
                        .id_salt("combine_out_prev_tabs")
                        .show(ui, |ui| {
                            ui.horizontal(|ui| {
                                for (idx, tab) in p.tabs.iter().enumerate() {
                                    if ui
                                        .selectable_label(
                                            idx == self.combine_out_preview_tab,
                                            &tab.tab_name,
                                        )
                                        .clicked()
                                    {
                                        self.combine_out_preview_tab = idx;
                                    }
                                }
                            });
                        });
                }

                let active_tab = p
                    .tabs
                    .get(self.combine_out_preview_tab)
                    .or_else(|| p.tabs.first());

                if let Some(tab) = active_tab {
                    egui::ScrollArea::both()
                        .id_salt("combine_out_prev_grid")
                        .max_height(145.0)
                        .show(ui, |ui| {
                            let max_cols = tab
                                .headers
                                .len()
                                .max(tab.rows.iter().map(|r| r.len()).max().unwrap_or(0))
                                .min(12);
                            if max_cols == 0 {
                                ui.weak("No rows matched current settings.");
                            } else {
                                egui::Grid::new("combine_out_prev_table")
                                    .striped(true)
                                    .min_col_width(55.0)
                                    .show(ui, |ui| {
                                        for c in 0..max_cols {
                                            let h = tab
                                                .headers
                                                .get(c)
                                                .map(String::as_str)
                                                .unwrap_or("");
                                            ui.label(RichText::new(h).strong().small());
                                        }
                                        ui.end_row();
                                        for row in tab.rows.iter().take(6) {
                                            for c in 0..max_cols {
                                                let v =
                                                    row.get(c).map(String::as_str).unwrap_or("");
                                                ui.label(RichText::new(v).monospace().small());
                                            }
                                            ui.end_row();
                                        }
                                    });
                            }
                        });
                }
            });

        let interact = frame_resp.response.interact(egui::Sense::click());
        if interact.clicked() && self.combine_out_preview.is_some() {
            self.preview_modal = Some(PreviewModalState {
                kind: PreviewModalKind::CombineOutput {
                    tab_idx: self.combine_out_preview_tab,
                },
                preview: None,
                search: String::new(),
                error: None,
                req_id: 0,
            });
        }
    }

    fn render_splitter_output_preview_card(&mut self, ui: &mut egui::Ui) {
        let card_height = 220.0;
        let frame_resp = egui::Frame::group(ui.style())
            .inner_margin(egui::Margin::same(8.0))
            .show(ui, |ui| {
                ui.set_min_height(card_height);
                ui.set_max_height(card_height);
                ui.set_width(ui.available_width());

                ui.horizontal(|ui| {
                    ui.label(RichText::new("Output Preview").strong());
                    if let Some(ref p) = self.split_out_preview {
                        let noun = if p.split_mode == SplitMode::ByColumn
                            && p.column_split_output == ColumnSplitOutput::SingleWorkbookSheets
                        {
                            "tab(s)"
                        } else {
                            "file(s)"
                        };
                        ui.weak(format!("{} {}", p.total_groups, noun));
                    } else if self.splitter_source.is_none() {
                        ui.weak("No source");
                    } else {
                        ui.weak("Loading…");
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let can_expand = self.split_out_preview.is_some();
                        if ui
                            .add_enabled(can_expand, egui::Button::new("⤢").small())
                            .on_hover_text("Open full split output preview")
                            .clicked()
                        {
                            self.preview_modal = Some(PreviewModalState {
                                kind: PreviewModalKind::SplitOutput {
                                    tab_idx: self.split_out_preview_tab,
                                },
                                preview: None,
                                search: String::new(),
                                error: None,
                                req_id: 0,
                            });
                        }
                        if ui
                            .add(
                                egui::DragValue::new(
                                    &mut self.splitter_config.preview_rows_per_group,
                                )
                                .range(1..=25),
                            )
                            .changed()
                        {
                            self.split_out_preview_dirty = true;
                        }
                        ui.weak("Rows/grp:");
                    });
                });

                if let Some(ref err) = self.split_out_preview_err {
                    ui.colored_label(Color32::from_rgb(248, 113, 113), err);
                    return;
                }

                let Some(ref p) = self.split_out_preview else {
                    ui.centered_and_justified(|ui| {
                        ui.weak("Select a workbook to preview projected split files or tabs.");
                    });
                    return;
                };

                egui::ScrollArea::horizontal()
                    .id_salt("split_out_prev_tabs")
                    .show(ui, |ui| {
                        ui.horizontal(|ui| {
                            for (idx, g) in p.groups.iter().take(20).enumerate() {
                                if ui
                                    .selectable_label(
                                        idx == self.split_out_preview_tab,
                                        format!("{} ({})", g.output_name, g.row_count),
                                    )
                                    .clicked()
                                {
                                    self.split_out_preview_tab = idx;
                                }
                            }
                        });
                    });

                if let Some(grp) = p
                    .groups
                    .get(self.split_out_preview_tab)
                    .or_else(|| p.groups.first())
                {
                    egui::ScrollArea::both()
                        .id_salt("split_out_prev_grid")
                        .max_height(145.0)
                        .show(ui, |ui| {
                            let max_cols = p.headers.len().min(12);
                            if max_cols == 0 {
                                ui.weak("No rows.");
                            } else {
                                egui::Grid::new("split_out_prev_table")
                                    .striped(true)
                                    .min_col_width(55.0)
                                    .show(ui, |ui| {
                                        for c in 0..max_cols {
                                            ui.label(RichText::new(&p.headers[c]).strong().small());
                                        }
                                        ui.end_row();
                                        for row in grp.sample_rows.iter().take(6) {
                                            for c in 0..max_cols {
                                                let v =
                                                    row.get(c).map(String::as_str).unwrap_or("");
                                                ui.label(RichText::new(v).monospace().small());
                                            }
                                            ui.end_row();
                                        }
                                    });
                            }
                        });
                }
            });

        if frame_resp.response.interact(egui::Sense::click()).clicked()
            && self.split_out_preview.is_some()
        {
            self.preview_modal = Some(PreviewModalState {
                kind: PreviewModalKind::SplitOutput {
                    tab_idx: self.split_out_preview_tab,
                },
                preview: None,
                search: String::new(),
                error: None,
                req_id: 0,
            });
        }
    }

    fn render_preview_modal(&mut self, ctx: &egui::Context) {
        let Some(ref mut modal) = self.preview_modal else {
            return;
        };

        let mut open = true;
        let mut next_action: Option<PreviewModalKind> = None;

        let title = match &modal.kind {
            PreviewModalKind::CombineFile { file_idx, .. } => self
                .files
                .get(*file_idx)
                .map(|f| format!("Preview: {}", f.display_name))
                .unwrap_or_else(|| "Preview".to_string()),
            PreviewModalKind::CombineOutput { .. } => self
                .combine_out_preview
                .as_ref()
                .map(|p| format!("Output Preview: {}", p.output_filename))
                .unwrap_or_else(|| "Output Preview".to_string()),
            PreviewModalKind::SplitSource { .. } => self
                .splitter_source
                .as_ref()
                .and_then(|p| p.file_name())
                .map(|n| format!("Source Preview: {}", n.to_string_lossy()))
                .unwrap_or_else(|| "Source Preview".to_string()),
            PreviewModalKind::SplitGenerated { path, .. } => path
                .file_name()
                .map(|n| format!("Generated: {}", n.to_string_lossy()))
                .unwrap_or_else(|| "Generated File".to_string()),
            PreviewModalKind::SplitOutput { .. } => "Split Output Preview".to_string(),
        };

        egui::Window::new(title)
            .id(egui::Id::new("lightweight_preview_modal"))
            .open(&mut open)
            .resizable(true)
            .default_size(Vec2::new(900.0, 560.0))
            .collapsible(false)
            .show(ctx, |ui| {
                // Header toolbar: Prev/Next file cycling + search
                ui.horizontal(|ui| {
                    if let PreviewModalKind::CombineFile {
                        file_idx, max_rows, ..
                    } = modal.kind.clone()
                    {
                        if self.files.len() > 1 {
                            if ui
                                .add_enabled(file_idx > 0, egui::Button::new("↑ Prev"))
                                .clicked()
                            {
                                let next = file_idx - 1;
                                let sn = self.files[next]
                                    .sheet_names
                                    .first()
                                    .cloned()
                                    .unwrap_or_default();
                                next_action = Some(PreviewModalKind::CombineFile {
                                    file_idx: next,
                                    sheet_name: sn,
                                    max_rows,
                                });
                            }
                            ui.monospace(format!("{}/{}", file_idx + 1, self.files.len()));
                            if ui
                                .add_enabled(
                                    file_idx + 1 < self.files.len(),
                                    egui::Button::new("↓ Next"),
                                )
                                .clicked()
                            {
                                let next = file_idx + 1;
                                let sn = self.files[next]
                                    .sheet_names
                                    .first()
                                    .cloned()
                                    .unwrap_or_default();
                                next_action = Some(PreviewModalKind::CombineFile {
                                    file_idx: next,
                                    sheet_name: sn,
                                    max_rows,
                                });
                            }
                        }
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        ui.add(
                            egui::TextEdit::singleline(&mut modal.search)
                                .hint_text("Filter visible rows…")
                                .desired_width(200.0),
                        );
                    });
                });

                ui.separator();

                let q = modal.search.trim().to_lowercase();

                match &mut modal.kind {
                    PreviewModalKind::CombineFile {
                        file_idx,
                        sheet_name,
                        max_rows,
                    } => {
                        if let Some(entry) = self.files.get(*file_idx) {
                            if entry.sheet_names.len() > 1 {
                                ui.horizontal_wrapped(|ui| {
                                    for sn in &entry.sheet_names {
                                        if ui.selectable_label(sn == sheet_name, sn).clicked() {
                                            next_action = Some(PreviewModalKind::CombineFile {
                                                file_idx: *file_idx,
                                                sheet_name: sn.clone(),
                                                max_rows: *max_rows,
                                            });
                                        }
                                    }
                                });
                            }
                        }
                        if let Some(ref err) = modal.error {
                            ui.colored_label(Color32::from_rgb(248, 113, 113), err);
                        } else if let Some(ref p) = modal.preview {
                            let hdr_idx = self
                                .config
                                .exclude_top_rows
                                .saturating_add(self.config.header_row_no.saturating_sub(1));
                            render_modal_sheet_table(ui, None, &p.rows, Some(hdr_idx), &q);
                            ui.horizontal(|ui| {
                                ui.weak(format!(
                                    "Showing {} rows{}",
                                    p.rows.len(),
                                    if p.has_more { "+" } else { "" }
                                ));
                                if p.has_more && ui.small_button("Load more (200 rows)").clicked() {
                                    next_action = Some(PreviewModalKind::CombineFile {
                                        file_idx: *file_idx,
                                        sheet_name: sheet_name.clone(),
                                        max_rows: 200,
                                    });
                                }
                                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                                    ui.weak("↑/↓ cycle files · Esc close");
                                });
                            });
                        } else {
                            ui.horizontal(|ui| {
                                ui.spinner();
                                ui.label("Loading preview…");
                            });
                        }
                    }
                    PreviewModalKind::CombineOutput { tab_idx } => {
                        if let Some(ref p) = self.combine_out_preview {
                            if !p.warnings.is_empty() {
                                ui.colored_label(
                                    Color32::from_rgb(251, 191, 36),
                                    p.warnings.join(" | "),
                                );
                            }
                            if p.tabs.len() > 1 {
                                ui.horizontal_wrapped(|ui| {
                                    for (i, t) in p.tabs.iter().enumerate() {
                                        if ui.selectable_label(*tab_idx == i, &t.tab_name).clicked()
                                        {
                                            *tab_idx = i;
                                        }
                                    }
                                });
                            }
                            if let Some(t) = p.tabs.get(*tab_idx).or_else(|| p.tabs.first()) {
                                render_modal_sheet_table(ui, Some(&t.headers), &t.rows, None, &q);
                                ui.weak(format!(
                                    "Tab '{}' — {} sampled row(s){}",
                                    t.tab_name,
                                    t.rows.len(),
                                    if t.has_more {
                                        " (more in full combine)"
                                    } else {
                                        ""
                                    }
                                ));
                            }
                        }
                    }
                    PreviewModalKind::SplitSource {
                        sheet_name,
                        max_rows,
                    } => {
                        if self.splitter_detected_sheets.len() > 1 {
                            ui.horizontal_wrapped(|ui| {
                                for (sn, _) in &self.splitter_detected_sheets {
                                    if ui.selectable_label(sn == sheet_name, sn).clicked() {
                                        next_action = Some(PreviewModalKind::SplitSource {
                                            sheet_name: sn.clone(),
                                            max_rows: *max_rows,
                                        });
                                    }
                                }
                            });
                        }
                        if let Some(ref p) = modal.preview {
                            let hdr_idx = self
                                .splitter_config
                                .exclude_top_rows
                                .saturating_add(self.splitter_config.header_row_no.saturating_sub(1));
                            render_modal_sheet_table(ui, None, &p.rows, Some(hdr_idx), &q);
                            ui.horizontal(|ui| {
                                ui.weak(format!("Showing {} rows", p.rows.len()));
                                if p.has_more && ui.small_button("Load more (200 rows)").clicked() {
                                    next_action = Some(PreviewModalKind::SplitSource {
                                        sheet_name: sheet_name.clone(),
                                        max_rows: 200,
                                    });
                                }
                            });
                        } else {
                            ui.spinner();
                        }
                    }
                    PreviewModalKind::SplitGenerated {
                        path,
                        sheet_names,
                        sheet_name,
                        max_rows,
                    } => {
                        if sheet_names.len() > 1 {
                            ui.horizontal_wrapped(|ui| {
                                for sn in sheet_names.iter() {
                                    if ui.selectable_label(sn == sheet_name, sn).clicked() {
                                        next_action = Some(PreviewModalKind::SplitGenerated {
                                            path: path.clone(),
                                            sheet_names: sheet_names.clone(),
                                            sheet_name: sn.clone(),
                                            max_rows: *max_rows,
                                        });
                                    }
                                }
                            });
                        }
                        if let Some(ref p) = modal.preview {
                            render_modal_sheet_table(ui, None, &p.rows, Some(0), &q);
                            ui.weak(format!("Showing {} rows", p.rows.len()));
                        } else {
                            ui.spinner();
                        }
                    }
                    PreviewModalKind::SplitOutput { tab_idx } => {
                        if let Some(ref p) = self.split_out_preview {
                            ui.horizontal_wrapped(|ui| {
                                for (i, g) in p.groups.iter().enumerate() {
                                    if ui
                                        .selectable_label(
                                            *tab_idx == i,
                                            format!("{} ({})", g.output_name, g.row_count),
                                        )
                                        .clicked()
                                    {
                                        *tab_idx = i;
                                    }
                                }
                            });
                            if let Some(g) = p.groups.get(*tab_idx).or_else(|| p.groups.first()) {
                                render_modal_sheet_table(
                                    ui,
                                    Some(&p.headers),
                                    &g.sample_rows,
                                    None,
                                    &q,
                                );
                                ui.weak(format!(
                                    "Group '{}' → {} ({} total rows)",
                                    g.group_key, g.output_name, g.row_count
                                ));
                            }
                        }
                    }
                }
            });

        if !open {
            self.preview_modal = None;
            return;
        }
        if let Some(action) = next_action {
            match action {
                PreviewModalKind::CombineFile {
                    file_idx,
                    sheet_name,
                    max_rows,
                } => self.open_combine_file_preview(file_idx, sheet_name, max_rows),
                PreviewModalKind::SplitSource {
                    sheet_name,
                    max_rows,
                } => self.open_split_source_preview(sheet_name, max_rows),
                PreviewModalKind::SplitGenerated {
                    path,
                    sheet_name,
                    max_rows,
                    ..
                } => {
                    let req_id = self.next_preview_req_id();
                    if let Some(ref mut m) = self.preview_modal {
                        m.req_id = req_id;
                        m.preview = None;
                        if let PreviewModalKind::SplitGenerated {
                            sheet_name: ref mut s,
                            max_rows: ref mut mr,
                            ..
                        } = m.kind
                        {
                            *s = sheet_name.clone();
                            *mr = max_rows;
                        }
                    }
                    let tx = self.preview_tx.clone();
                    thread::spawn(move || {
                        let result = WorkbookSource::open(&path).and_then(|mut s| {
                            s.preview_sheet_bounded(&sheet_name, false, max_rows, 50, false)
                        });
                        let _ = tx.send(AsyncPreviewEvent::Sheet {
                            req_id,
                            cache_key: None,
                            result,
                        });
                    });
                }
                _ => {}
            }
        }
    }

    fn render_uid_preview_modal(&mut self, ctx: &egui::Context) {
        if !self.show_uid_modal {
            return;
        }
        if self.uid_preview_cache.is_none() {
            let names: Vec<String> = self.files.iter().map(|f| f.display_name.clone()).collect();
            self.uid_preview_cache = Some(extract_unique_ids(
                &names,
                self.config.unique_id_mode,
                self.config.unique_id_token_index,
                &self.config.unique_id_regex,
            ));
        }
        let mut open = true;
        egui::Window::new("Unique Identifier Preview")
            .open(&mut open)
            .resizable(true)
            .default_size(Vec2::new(660.0, 400.0))
            .show(ctx, |ui| {
                if let Some(ref res) = self.uid_preview_cache {
                    if let Some(ref err) = res.regex_error {
                        ui.colored_label(Color32::from_rgb(248, 113, 113), err);
                    }
                    egui::ScrollArea::both().show(ui, |ui| {
                        egui::Grid::new("uid_preview_grid")
                            .striped(true)
                            .show(ui, |ui| {
                                ui.label(RichText::new("Filename").strong());
                                ui.label(RichText::new("Extracted ID").strong());
                                ui.label(RichText::new("Tab Name (max 31)").strong());
                                ui.label(RichText::new("Status").strong());
                                ui.end_row();
                                for m in &res.mappings {
                                    ui.label(&m.filename);
                                    ui.monospace(&m.unique_id);
                                    ui.monospace(&m.suggested_tab_name);
                                    let mut flags = Vec::new();
                                    if m.was_disambiguated {
                                        flags.push("deduped");
                                    }
                                    if m.was_truncated {
                                        flags.push("truncated");
                                    }
                                    if !m.regex_matched {
                                        flags.push("no match");
                                    }
                                    if flags.is_empty() {
                                        ui.colored_label(Color32::from_rgb(52, 211, 153), "OK");
                                    } else {
                                        ui.colored_label(
                                            Color32::from_rgb(251, 191, 36),
                                            flags.join(", "),
                                        );
                                    }
                                    ui.end_row();
                                }
                            });
                    });
                }
            });
        if !open {
            self.show_uid_modal = false;
        }
    }

    fn render_split_groups_modal(&mut self, ctx: &egui::Context) {
        if !self.show_split_groups_modal {
            return;
        }
        let mut open = true;
        egui::Window::new("Split Groups Preview")
            .open(&mut open)
            .resizable(true)
            .default_size(Vec2::new(620.0, 400.0))
            .show(ctx, |ui| {
                if let Some(ref p) = self.split_out_preview {
                    if !p.warnings.is_empty() {
                        ui.colored_label(
                            Color32::from_rgb(251, 191, 36),
                            p.warnings.join(" | "),
                        );
                    }
                    ui.label(format!(
                        "{} group(s) • {} blank-key row(s)",
                        p.total_groups, p.blank_row_count
                    ));
                    egui::ScrollArea::both().show(ui, |ui| {
                        egui::Grid::new("split_groups_grid")
                            .striped(true)
                            .show(ui, |ui| {
                                ui.label(RichText::new("Group Key").strong());
                                ui.label(RichText::new("Output Name").strong());
                                ui.label(RichText::new("Rows").strong());
                                ui.label(RichText::new("Notes").strong());
                                ui.end_row();
                                for g in &p.groups {
                                    ui.label(&g.group_key);
                                    ui.monospace(&g.output_name);
                                    ui.label(g.row_count.to_string());
                                    let mut notes = Vec::new();
                                    if g.was_truncated {
                                        notes.push("truncated");
                                    }
                                    if g.was_deduplicated {
                                        notes.push("deduped");
                                    }
                                    if notes.is_empty() {
                                        ui.colored_label(Color32::from_rgb(52, 211, 153), "OK");
                                    } else {
                                        ui.colored_label(
                                            Color32::from_rgb(251, 191, 36),
                                            notes.join(", "),
                                        );
                                    }
                                    ui.end_row();
                                }
                            });
                    });
                } else {
                    ui.spinner();
                }
            });
        if !open {
            self.show_split_groups_modal = false;
        }
    }

    fn render_filters_modal(&mut self, ctx: &egui::Context) {
        let Some(scope) = self.rules_modal_scope else {
            return;
        };
        let mut open = true;
        let mut save_clicked = false;
        let title = match scope {
            RulesScope::Combine => "Row Filters (Combiner)",
            RulesScope::Split => "Row Filters (Splitter)",
        };
        egui::Window::new(title)
            .open(&mut open)
            .resizable(true)
            .default_size(Vec2::new(680.0, 380.0))
            .show(ctx, |ui| {
                ui.horizontal(|ui| {
                    ui.radio_value(&mut self.draft_filter_logic, RowFilterLogic::And, "Match ALL (AND)");
                    ui.radio_value(&mut self.draft_filter_logic, RowFilterLogic::Or, "Match ANY (OR)");
                    if ui.button("➕ Add Filter").clicked() {
                        self.draft_filters.push(RowFilterRule::default());
                    }
                });
                ui.separator();
                let mut remove_idx = None;
                egui::ScrollArea::vertical().max_height(240.0).show(ui, |ui| {
                    for (idx, rule) in self.draft_filters.iter_mut().enumerate() {
                        ui.horizontal(|ui| {
                            ui.add(
                                egui::TextEdit::singleline(&mut rule.column)
                                    .hint_text("Column")
                                    .desired_width(130.0),
                            );
                            egui::ComboBox::from_id_salt(format!("flt_op_{}", idx))
                                .selected_text(filter_op_label(rule.operator))
                                .show_ui(ui, |ui| {
                                    for &op in ALL_FILTER_OPS {
                                        ui.selectable_value(
                                            &mut rule.operator,
                                            op,
                                            filter_op_label(op),
                                        );
                                    }
                                });
                            let needs_val = !matches!(
                                rule.operator,
                                RowFilterOperator::IsEmpty | RowFilterOperator::IsNotEmpty
                            );
                            ui.add_enabled(
                                needs_val,
                                egui::TextEdit::singleline(&mut rule.value)
                                    .hint_text("Value")
                                    .desired_width(130.0),
                            );
                            ui.checkbox(&mut rule.case_sensitive, "Aa");
                            if ui.small_button("❌").clicked() {
                                remove_idx = Some(idx);
                            }
                        });
                    }
                });
                if let Some(idx) = remove_idx {
                    self.draft_filters.remove(idx);
                }
                ui.separator();
                ui.horizontal(|ui| {
                    if ui.button("Done").clicked() {
                        save_clicked = true;
                    }
                    ui.weak("Evaluated against original headers before renaming/dropping.");
                });
            });

        if save_clicked {
            let cleaned: Vec<RowFilterRule> = self
                .draft_filters
                .iter()
                .filter(|r| !r.column.trim().is_empty())
                .cloned()
                .collect();
            match scope {
                RulesScope::Combine => {
                    self.config.row_filters = cleaned;
                    self.config.row_filter_logic = self.draft_filter_logic;
                    self.combine_out_preview_dirty = true;
                }
                RulesScope::Split => {
                    self.splitter_config.row_filters = cleaned;
                    self.splitter_config.row_filter_logic = self.draft_filter_logic;
                    self.split_out_preview_dirty = true;
                }
            }
            self.rules_modal_scope = None;
        } else if !open {
            self.rules_modal_scope = None;
        }
    }

    fn render_columns_modal(&mut self, ctx: &egui::Context) {
        let Some(scope) = self.columns_modal_scope else {
            return;
        };
        let mut open = true;
        let mut save_clicked = false;
        let title = match scope {
            RulesScope::Combine => "Column Mapping (Combiner)",
            RulesScope::Split => "Column Mapping (Splitter)",
        };
        egui::Window::new(title)
            .open(&mut open)
            .resizable(true)
            .default_size(Vec2::new(560.0, 380.0))
            .show(ctx, |ui| {
                if self.draft_column_rules.is_empty() {
                    ui.weak("Load files with headers first to rename or drop columns.");
                } else {
                    egui::ScrollArea::vertical().max_height(260.0).show(ui, |ui| {
                        egui::Grid::new("col_rules_grid")
                            .striped(true)
                            .show(ui, |ui| {
                                ui.label(RichText::new("Keep").strong());
                                ui.label(RichText::new("Source Column").strong());
                                ui.label(RichText::new("Rename To").strong());
                                ui.end_row();
                                for rule in &mut self.draft_column_rules {
                                    let mut keep = !rule.drop;
                                    if ui.checkbox(&mut keep, "").changed() {
                                        rule.drop = !keep;
                                    }
                                    ui.monospace(&rule.source_name);
                                    ui.add_enabled(
                                        !rule.drop,
                                        egui::TextEdit::singleline(&mut rule.rename_to)
                                            .hint_text("(keep name)")
                                            .desired_width(180.0),
                                    );
                                    ui.end_row();
                                }
                            });
                    });
                }
                ui.separator();
                ui.horizontal(|ui| {
                    if ui.button("Done").clicked() {
                        save_clicked = true;
                    }
                    if ui.button("Reset All").clicked() {
                        for r in &mut self.draft_column_rules {
                            r.drop = false;
                            r.rename_to.clear();
                        }
                    }
                });
            });

        if save_clicked {
            let cleaned: Vec<ColumnRule> = self
                .draft_column_rules
                .iter()
                .filter(|r| r.drop || !r.rename_to.trim().is_empty())
                .cloned()
                .collect();
            match scope {
                RulesScope::Combine => {
                    self.config.column_rules = cleaned;
                    self.combine_out_preview_dirty = true;
                }
                RulesScope::Split => {
                    self.splitter_config.column_rules = cleaned;
                    self.split_out_preview_dirty = true;
                }
            }
            self.columns_modal_scope = None;
        } else if !open {
            self.columns_modal_scope = None;
        }
    }
}

const ALL_FILTER_OPS: &[RowFilterOperator] = &[
    RowFilterOperator::Equals,
    RowFilterOperator::NotEquals,
    RowFilterOperator::Contains,
    RowFilterOperator::NotContains,
    RowFilterOperator::StartsWith,
    RowFilterOperator::EndsWith,
    RowFilterOperator::IsEmpty,
    RowFilterOperator::IsNotEmpty,
    RowFilterOperator::GreaterThan,
    RowFilterOperator::LessThan,
    RowFilterOperator::GreaterOrEqual,
    RowFilterOperator::LessOrEqual,
];

fn filter_op_label(op: RowFilterOperator) -> &'static str {
    match op {
        RowFilterOperator::Equals => "=",
        RowFilterOperator::NotEquals => "≠",
        RowFilterOperator::Contains => "contains",
        RowFilterOperator::NotContains => "not contains",
        RowFilterOperator::StartsWith => "starts with",
        RowFilterOperator::EndsWith => "ends with",
        RowFilterOperator::IsEmpty => "is empty",
        RowFilterOperator::IsNotEmpty => "is not empty",
        RowFilterOperator::GreaterThan => ">",
        RowFilterOperator::LessThan => "<",
        RowFilterOperator::GreaterOrEqual => ">=",
        RowFilterOperator::LessOrEqual => "<=",
    }
}

fn render_modal_sheet_table(
    ui: &mut egui::Ui,
    headers: Option<&[String]>,
    rows: &[Vec<String>],
    header_abs_idx: Option<usize>,
    search_lower: &str,
) {
    let max_cols = headers
        .map(|h| h.len())
        .unwrap_or(0)
        .max(rows.iter().map(|r| r.len()).max().unwrap_or(0))
        .min(50);
    egui::ScrollArea::both()
        .id_salt("modal_preview_table_scroll")
        .max_height(420.0)
        .show(ui, |ui| {
            egui::Grid::new("modal_preview_grid")
                .striped(true)
                .min_col_width(56.0)
                .show(ui, |ui| {
                    ui.label(RichText::new("#").strong().small());
                    for c in 0..max_cols {
                        let label = headers
                            .and_then(|h| h.get(c))
                            .map(String::as_str)
                            .unwrap_or("");
                        let text = if label.is_empty() {
                            col_index_to_letters(c)
                        } else {
                            label.to_string()
                        };
                        ui.label(RichText::new(text).strong().small());
                    }
                    ui.end_row();

                    for (r_idx, row) in rows.iter().enumerate() {
                        if !search_lower.is_empty()
                            && !row
                                .iter()
                                .any(|cell| cell.to_lowercase().contains(search_lower))
                        {
                            continue;
                        }
                        let is_skip = header_abs_idx.is_some_and(|h| r_idx < h);
                        let is_hdr = header_abs_idx.is_some_and(|h| r_idx == h);
                        let tag = if is_hdr {
                            format!("{} (Header)", r_idx + 1)
                        } else if is_skip {
                            format!("{} (Skip)", r_idx + 1)
                        } else {
                            format!("{}", r_idx + 1)
                        };
                        let mut r_txt = RichText::new(tag).small();
                        if is_hdr {
                            r_txt = r_txt.strong();
                        } else if is_skip {
                            r_txt = r_txt.weak();
                        }
                        ui.label(r_txt);

                        for c in 0..max_cols {
                            let val = row.get(c).map(String::as_str).unwrap_or("");
                            let mut c_txt = RichText::new(val).monospace().small();
                            if is_hdr {
                                c_txt = c_txt.strong();
                            } else if is_skip {
                                c_txt = c_txt.weak();
                            }
                            ui.label(c_txt);
                        }
                        ui.end_row();
                    }
                });
        });
}

impl ExcelCombineApp {
    fn render_combiner_tab(&mut self, ui: &mut egui::Ui) {
        let wide = ui.available_width() >= 880.0;
        if wide {
            let right_w = (ui.available_width() * 0.42).clamp(360.0, 480.0);
            let left_w = (ui.available_width() - right_w - 16.0).max(360.0);
            ui.horizontal_top(|ui| {
                ui.allocate_ui_with_layout(
                    Vec2::new(left_w, ui.available_height()),
                    egui::Layout::top_down(egui::Align::LEFT),
                    |ui| {
                        egui::ScrollArea::vertical()
                            .id_salt("combiner_left_scroll")
                            .show(ui, |ui| {
                                self.render_combiner_left_pane(ui);
                            });
                    },
                );
                ui.add_space(8.0);
                ui.allocate_ui_with_layout(
                    Vec2::new(right_w, ui.available_height()),
                    egui::Layout::top_down(egui::Align::LEFT),
                    |ui| {
                        self.render_combiner_output_preview_card(ui);
                        ui.add_space(6.0);
                        egui::ScrollArea::vertical()
                            .id_salt("combiner_right_scroll")
                            .show(ui, |ui| {
                                self.render_combiner_config_pane(ui);
                            });
                    },
                );
            });
        } else {
            egui::ScrollArea::vertical()
                .id_salt("combiner_stack_scroll")
                .show(ui, |ui| {
                    self.render_combiner_output_preview_card(ui);
                    ui.add_space(6.0);
                    self.render_combiner_left_pane(ui);
                    ui.add_space(6.0);
                    self.render_combiner_config_pane(ui);
                });
        }
    }

    fn render_combiner_left_pane(&mut self, ui: &mut egui::Ui) {
        // File Selection Bar (drag-to-reorder only — no Move Up / Move Down buttons or keyboard shortcuts)
        ui.horizontal_wrapped(|ui| {
            ui.label(RichText::new("📂 Input Files:").strong());

            if ui.button("➕ Add Files").clicked() && !self.is_combining {
                if let Some(picked) = rfd::FileDialog::new()
                    .add_filter("Excel & CSV", &["xlsx", "xls", "xlsm", "xlsb", "csv", "tsv"])
                    .pick_files()
                {
                    self.add_paths(picked);
                }
            }

            if ui.button("📁 Add Folder").clicked() && !self.is_combining {
                if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                    self.add_paths(vec![folder]);
                }
            }

            if ui.button("🗑 Clear All").clicked() && !self.is_combining {
                self.files.clear();
                self.file_paths_set.clear();
                self.preview_cache.clear();
                self.selected_file_idx = None;
                self.all_unique_sheets.clear();
                self.uid_preview_cache = None;
                self.update_suggested_output_filename();
                self.combine_out_preview_dirty = true;
            }

            ui.label(format!("({} selected)", self.files.len()));
            if self.is_scanning_files {
                ui.spinner();
                ui.weak("Scanning...");
            }
        });
        ui.weak("Click filename to preview • Drag ⠿ handle to reorder");

        // Compute baseline headers for E3 mismatch badge
        let base_headers: Vec<String> = self
            .files
            .iter()
            .find(|f| !f.headers.is_empty())
            .map(|f| f.headers.clone())
            .unwrap_or_default();
        let base_set: HashSet<String> =
            base_headers.iter().map(|h| h.to_lowercase()).collect();

        // File Table Box with mouse drag-to-reorder (E4)
        egui::Frame::group(ui.style()).show(ui, |ui| {
            egui::ScrollArea::vertical()
                .id_salt("combiner_queue_scroll")
                .max_height(180.0)
                .show(ui, |ui| {
                    if self.files.is_empty() {
                        ui.label("Drag and drop files/folders here, or use the buttons above.");
                    } else {
                        let mut to_remove = None;
                        let mut open_preview_idx: Option<usize> = None;
                        let mut swap_move: Option<(usize, usize)> = None;

                        for (idx, entry) in self.files.iter().enumerate() {
                            let row_resp = ui.horizontal(|ui| {
                                // Drag handle
                                let handle = ui.add(
                                    egui::Label::new(RichText::new("⠿").weak())
                                        .sense(egui::Sense::drag()),
                                );
                                if handle.drag_started() && !self.is_combining {
                                    self.drag_source_idx = Some(idx);
                                }

                                if ui.small_button("❌").clicked() && !self.is_combining {
                                    to_remove = Some(idx);
                                }

                                ui.weak(format!("{}.", idx + 1));

                                // Click filename opens preview popup (#1)
                                if ui
                                    .link(RichText::new(&entry.display_name).strong())
                                    .on_hover_text("Click to preview file")
                                    .clicked()
                                {
                                    self.selected_file_idx = Some(idx);
                                    open_preview_idx = Some(idx);
                                }

                                // E3: Header mismatch badge
                                if idx > 0 && !base_set.is_empty() && !entry.headers.is_empty() {
                                    let this_set: HashSet<String> =
                                        entry.headers.iter().map(|h| h.to_lowercase()).collect();
                                    let missing: Vec<&String> = base_headers
                                        .iter()
                                        .filter(|h| !this_set.contains(&h.to_lowercase()))
                                        .collect();
                                    let added: Vec<&String> = entry
                                        .headers
                                        .iter()
                                        .filter(|h| !base_set.contains(&h.to_lowercase()))
                                        .collect();
                                    if !missing.is_empty() || !added.is_empty() {
                                        let badge = format!("⚠+{}/-{}", added.len(), missing.len());
                                        let tip = format!(
                                            "New: {:?} | Missing: {:?}",
                                            added, missing
                                        );
                                        ui.colored_label(Color32::from_rgb(251, 191, 36), badge)
                                            .on_hover_text(tip);
                                    }
                                }

                                let sheets_summary = if entry.sheet_names.len() <= 2 {
                                    entry.sheet_names.join(", ")
                                } else {
                                    format!("{} sheets", entry.sheet_names.len())
                                };
                                let is_selected = self.selected_file_idx == Some(idx);
                                if ui
                                    .selectable_label(
                                        is_selected,
                                        format!("[{}] ({})", entry.size_str, sheets_summary),
                                    )
                                    .clicked()
                                {
                                    self.selected_file_idx = Some(idx);
                                }
                            });

                            // Highlight drop target during mouse drag
                            if let Some(src_idx) = self.drag_source_idx {
                                if src_idx != idx {
                                    let rect = row_resp.response.rect;
                                    let pointer_pos = ui.input(|i| i.pointer.hover_pos());
                                    if let Some(pos) = pointer_pos {
                                        if rect.contains(pos) {
                                            ui.painter().hline(
                                                rect.x_range(),
                                                if pos.y < rect.center().y {
                                                    rect.top()
                                                } else {
                                                    rect.bottom()
                                                },
                                                Stroke::new(2.0_f32, Color32::from_rgb(99, 102, 241)),
                                            );
                                            if ui.input(|i| i.pointer.any_released()) {
                                                let insert_before = pos.y < rect.center().y;
                                                let mut target = idx;
                                                if src_idx < idx {
                                                    target -= 1;
                                                }
                                                if !insert_before {
                                                    target += 1;
                                                }
                                                swap_move = Some((src_idx, target));
                                            }
                                        }
                                    }
                                }
                            }
                        }

                        if ui.input(|i| i.pointer.any_released()) {
                            self.drag_source_idx = None;
                        }
                        if let Some((from, to)) = swap_move {
                            let item = self.files.remove(from);
                            let dest = to.min(self.files.len());
                            self.files.insert(dest, item);
                            self.selected_file_idx = Some(dest);
                            self.uid_preview_cache = None;
                            self.update_suggested_output_filename();
                            self.combine_out_preview_dirty = true;
                        }
                        if let Some(idx) = open_preview_idx {
                            let sn = self.files[idx]
                                .sheet_names
                                .first()
                                .cloned()
                                .unwrap_or_default();
                            self.open_combine_file_preview(idx, sn, 50);
                        }
                        if let Some(idx) = to_remove {
                            let removed = self.files.remove(idx);
                            self.file_paths_set.remove(&removed.path);
                            self.evict_cache_for_path(&removed.path);
                            if self.selected_file_idx == Some(idx) {
                                self.selected_file_idx = None;
                            } else if let Some(sel) = self.selected_file_idx {
                                if sel > idx {
                                    self.selected_file_idx = Some(sel - 1);
                                }
                            }
                            self.refresh_sheet_inventory();
                            self.uid_preview_cache = None;
                            self.update_suggested_output_filename();
                            self.combine_out_preview_dirty = true;
                        }
                    }
                });
        });

        ui.add_space(8.0);
        ui.separator();

        // Action & Status
        ui.horizontal(|ui| {
            let combine_btn = egui::Button::new(if self.is_combining {
                "⏳ Combining..."
            } else {
                "🚀 Combine Files"
            })
            .min_size(Vec2::new(150.0, 30.0));

            if ui
                .add_enabled(!self.is_combining && !self.files.is_empty(), combine_btn)
                .clicked()
            {
                self.start_combining();
            }

            if self.is_combining {
                let cancel_btn = egui::Button::new("🛑 Stop")
                    .fill(Color32::from_rgb(185, 28, 28))
                    .min_size(Vec2::new(90.0, 30.0));
                if ui.add(cancel_btn).clicked() {
                    self.cancel_combining();
                }
                ui.spinner();
            }

            ui.label(RichText::new(&self.combine_status).strong());
        });

        ui.add(egui::ProgressBar::new(self.combine_progress_ratio).show_percentage());
        render_timing_label(
            ui,
            self.is_combining,
            self.combine_start_time,
            self.combine_elapsed,
            self.combine_progress_ratio,
        );

        // Post-Combine Quick Action Banner
        if let Some(ref out_path) = self.combine_last_output {
            ui.add_space(4.0);
            egui::Frame::group(ui.style())
                .fill(Color32::from_rgba_premultiplied(16, 185, 129, 30))
                .show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label(
                            RichText::new("✅ Output Ready:")
                                .color(Color32::from_rgb(52, 211, 153))
                                .strong(),
                        );
                        ui.label(format!("{:?}", out_path.file_name().unwrap_or_default()));
                        if ui.button("📊 Open File").clicked() {
                            let _ = open::that(out_path);
                        }
                        if ui.button("📁 Open Folder").clicked() {
                            if let Some(parent) = out_path.parent() {
                                let _ = open::that(parent);
                            }
                        }
                    });
                });
        }

        // Warnings Box
        if !self.combine_warnings.is_empty() {
            ui.add_space(4.0);
            egui::Frame::group(ui.style())
                .fill(Color32::from_rgba_premultiplied(245, 158, 11, 25))
                .show(ui, |ui| {
                    ui.label(
                        RichText::new(format!("⚠️ {} Warnings:", self.combine_warnings.len()))
                            .color(Color32::from_rgb(251, 191, 36))
                            .strong(),
                    );
                    for w in self.combine_warnings.iter().take(4) {
                        ui.label(RichText::new(w).small());
                    }
                    if self.combine_warnings.len() > 4 {
                        ui.label(
                            RichText::new(format!(
                                "... and {} more (see Activity Log)",
                                self.combine_warnings.len() - 4
                            ))
                            .small()
                            .weak(),
                        );
                    }
                });
        }

        // Activity Log
        if !self.combine_logs.is_empty() {
            ui.add_space(4.0);
            ui.horizontal(|ui| {
                ui.label(RichText::new("Activity Log:").small());
                if ui.small_button("Clear").clicked() {
                    self.combine_logs.clear();
                }
            });
            egui::Frame::dark_canvas(ui.style()).show(ui, |ui| {
                egui::ScrollArea::vertical()
                    .id_salt("combine_log_scroll")
                    .max_height(100.0)
                    .show(ui, |ui| {
                        for line in &self.combine_logs {
                            ui.label(RichText::new(line).monospace().small());
                        }
                    });
            });
        }
    }

    fn render_combiner_config_pane(&mut self, ui: &mut egui::Ui) {
        ui.label(RichText::new("⚙ Output & Sheet Configuration:").strong());

        // Presets Bar (E5)
        ui.horizontal(|ui| {
            let mut load_name: Option<String> = None;
            egui::ComboBox::from_id_salt("combine_preset_combo")
                .selected_text(if self.selected_combine_preset.is_empty() {
                    "Presets…"
                } else {
                    &self.selected_combine_preset
                })
                .show_ui(ui, |ui| {
                    for p in &self.presets.combine_presets {
                        if ui
                            .selectable_value(
                                &mut self.selected_combine_preset,
                                p.name.clone(),
                                &p.name,
                            )
                            .clicked()
                        {
                            load_name = Some(p.name.clone());
                        }
                    }
                });
            if let Some(name) = load_name {
                if let Some(found) = self
                    .presets
                    .combine_presets
                    .iter()
                    .find(|p| p.name == name)
                {
                    self.config = found.config.clone();
                    self.output_filename_is_custom =
                        !is_default_combine_filename(&self.config.output_filename);
                    self.combine_out_preview_dirty = true;
                }
            }
            ui.add(
                egui::TextEdit::singleline(&mut self.new_preset_name)
                    .hint_text("Preset name")
                    .desired_width(100.0),
            );
            if ui.small_button("Save").clicked() && !self.new_preset_name.trim().is_empty() {
                let name = self.new_preset_name.trim().to_string();
                self.presets
                    .combine_presets
                    .retain(|p| !p.name.eq_ignore_ascii_case(&name));
                let mut cfg = self.config.clone();
                if !self.output_filename_is_custom {
                    let ext = match cfg.output_format {
                        OutputFormat::Xlsx => ".xlsx",
                        OutputFormat::Csv => ".csv",
                    };
                    cfg.output_filename = format!("{}{}", DEFAULT_COMBINE_FILENAME_STEM, ext);
                }
                self.presets.combine_presets.push(ConfigPreset {
                    name: name.clone(),
                    version: 1,
                    config: cfg,
                });
                self.presets.save();
                self.selected_combine_preset = name;
                self.new_preset_name.clear();
            }
            if !self.selected_combine_preset.is_empty() && ui.small_button("🗑").clicked() {
                let del = self.selected_combine_preset.clone();
                self.presets.combine_presets.retain(|p| p.name != del);
                self.presets.save();
                self.selected_combine_preset.clear();
            }
        });

        // Output Folder
        ui.horizontal(|ui| {
            ui.label("Output Folder:");
            ui.text_edit_singleline(&mut self.config.output_folder);
            if ui.button("📂 Browse").clicked() && !self.is_combining {
                if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                    self.config.output_folder = folder.to_string_lossy().to_string();
                }
            }
        });

        // Output Filename + Reset to Auto (E7)
        ui.horizontal(|ui| {
            ui.label("Filename:");
            if ui
                .text_edit_singleline(&mut self.config.output_filename)
                .changed()
            {
                self.output_filename_is_custom = !self.config.output_filename.trim().is_empty();
            }
            if ui
                .small_button("↻ Auto")
                .on_hover_text("Reset to auto-suggested common-text name")
                .clicked()
            {
                self.output_filename_is_custom = false;
                self.update_suggested_output_filename();
            }
        });

        // Format & Layout
        ui.horizontal(|ui| {
            ui.label("Format:");
            let mut fmt_changed = false;
            fmt_changed |= ui
                .radio_value(&mut self.config.output_format, OutputFormat::Xlsx, "XLSX")
                .changed();
            fmt_changed |= ui
                .radio_value(&mut self.config.output_format, OutputFormat::Csv, "CSV")
                .changed();
            if fmt_changed {
                if self.config.output_format == OutputFormat::Csv
                    && self.config.output_layout == CombineOutputLayout::SeparateTabs
                {
                    self.config.output_layout = CombineOutputLayout::SingleSheet;
                }
                self.update_suggested_output_filename();
                self.combine_out_preview_dirty = true;
            }
        });

        ui.horizontal(|ui| {
            ui.label("Layout:");
            if ui
                .radio_value(
                    &mut self.config.output_layout,
                    CombineOutputLayout::SingleSheet,
                    "Single Sheet",
                )
                .changed()
            {
                self.combine_out_preview_dirty = true;
            }
            let is_xlsx = self.config.output_format == OutputFormat::Xlsx;
            ui.add_enabled_ui(is_xlsx, |ui| {
                if ui
                    .radio_value(
                        &mut self.config.output_layout,
                        CombineOutputLayout::SeparateTabs,
                        "Separate Tabs (.xlsx)",
                    )
                    .changed()
                {
                    self.combine_out_preview_dirty = true;
                }
            });
        });

        if self.config.output_format == OutputFormat::Xlsx
            && self.config.output_layout == CombineOutputLayout::SingleSheet
        {
            ui.horizontal(|ui| {
                ui.label("Sheet Name:");
                if ui
                    .text_edit_singleline(&mut self.config.combined_sheet_name)
                    .changed()
                {
                    self.combine_out_preview_dirty = true;
                }
            });
        }

        if self.config.output_format == OutputFormat::Xlsx
            && self.config.output_layout == CombineOutputLayout::SeparateTabs
        {
            egui::Frame::group(ui.style()).show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label("Grouping:");
                    if ui
                        .radio_value(
                            &mut self.config.separate_tabs_grouping,
                            SeparateTabsGrouping::PerFileAndSheet,
                            "Per (file, sheet)",
                        )
                        .changed()
                        || ui
                            .radio_value(
                                &mut self.config.separate_tabs_grouping,
                                SeparateTabsGrouping::PerFile,
                                "Per file",
                            )
                            .changed()
                    {
                        self.combine_out_preview_dirty = true;
                    }
                });
                if ui
                    .checkbox(
                        &mut self.config.use_unique_id_for_tab_names,
                        "Use Unique ID for tab names",
                    )
                    .changed()
                    || ui
                        .checkbox(&mut self.config.add_index_sheet, "Add Summary / Index tab")
                        .changed()
                {
                    self.combine_out_preview_dirty = true;
                }
            });
        }

        // Sheet Selection Mode
        ui.horizontal_wrapped(|ui| {
            ui.label("Sheets:");
            if ui
                .radio_value(&mut self.config.sheet_mode, SheetMode::FirstOnly, "First")
                .changed()
                || ui
                    .radio_value(&mut self.config.sheet_mode, SheetMode::AllSheets, "All")
                    .changed()
            {
                self.combine_out_preview_dirty = true;
            }
            let is_custom = matches!(self.config.sheet_mode, SheetMode::SelectedSubset(_));
            if ui.selectable_label(is_custom, "Multi-select…").clicked() && !is_custom {
                let list: Vec<String> = self.selected_sheets_set.iter().cloned().collect();
                self.config.sheet_mode = SheetMode::SelectedSubset(list);
                self.combine_out_preview_dirty = true;
            }
        });

        if matches!(self.config.sheet_mode, SheetMode::SelectedSubset(_)) {
            egui::Frame::group(ui.style()).show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label(RichText::new("Select sheets:").small().strong());
                    if ui.small_button("All").clicked() {
                        for s in &self.all_unique_sheets {
                            self.selected_sheets_set.insert(s.clone());
                        }
                        self.combine_out_preview_dirty = true;
                    }
                    if ui.small_button("None").clicked() {
                        self.selected_sheets_set.clear();
                        self.combine_out_preview_dirty = true;
                    }
                });
                ui.horizontal_wrapped(|ui| {
                    for s in &self.all_unique_sheets {
                        let mut checked = self.selected_sheets_set.contains(s);
                        if ui.checkbox(&mut checked, s).changed() {
                            if checked {
                                self.selected_sheets_set.insert(s.clone());
                            } else {
                                self.selected_sheets_set.remove(s);
                            }
                            self.combine_out_preview_dirty = true;
                        }
                    }
                });
            });
        }

        // Skip Top / Header / Skip Bottom (E1)
        ui.horizontal_wrapped(|ui| {
            let mut hdr_changed = false;
            ui.label("Skip Top:");
            hdr_changed |= ui
                .add(egui::DragValue::new(&mut self.config.exclude_top_rows).range(0..=1000))
                .changed();
            ui.label("Header:");
            hdr_changed |= ui
                .add(egui::DragValue::new(&mut self.config.header_row_no).range(1..=1000))
                .changed();
            ui.label("Skip Bottom:");
            if ui
                .add(egui::DragValue::new(&mut self.config.exclude_bottom_rows).range(0..=1000))
                .changed()
            {
                self.combine_out_preview_dirty = true;
            }
            if hdr_changed {
                self.reinspect_all_file_headers();
                self.combine_out_preview_dirty = true;
            }
        });

        // Column Alignment
        ui.horizontal_wrapped(|ui| {
            ui.label("Alignment:");
            if ui
                .radio_value(
                    &mut self.config.alignment_strategy,
                    AlignmentStrategy::ByPosition,
                    "By Position",
                )
                .changed()
                || ui
                    .radio_value(
                        &mut self.config.alignment_strategy,
                        AlignmentStrategy::ByHeaderName,
                        "By Header Name",
                    )
                    .changed()
            {
                self.combine_out_preview_dirty = true;
            }
        });

        // Unique ID Sub-panel (#3)
        egui::Frame::group(ui.style()).show(ui, |ui| {
            ui.horizontal(|ui| {
                if ui
                    .checkbox(&mut self.config.add_unique_id_column, "Add Unique ID column")
                    .changed()
                {
                    self.combine_out_preview_dirty = true;
                }
                if ui
                    .add_enabled(!self.files.is_empty(), egui::Button::new("Preview IDs").small())
                    .clicked()
                {
                    self.uid_preview_cache = None;
                    self.show_uid_modal = true;
                }
            });
            ui.horizontal(|ui| {
                ui.label("Column:");
                if ui
                    .add(
                        egui::TextEdit::singleline(&mut self.config.unique_id_column_name)
                            .desired_width(90.0),
                    )
                    .changed()
                {
                    self.combine_out_preview_dirty = true;
                }
                let mode_label = match self.config.unique_id_mode {
                    UniqueIdMode::AutoDistinctTokens => "Auto",
                    UniqueIdMode::FirstToken => "First Token",
                    UniqueIdMode::LastToken => "Last Token",
                    UniqueIdMode::TokenIndex => "Token Index",
                    UniqueIdMode::Regex => "Regex",
                };
                egui::ComboBox::from_id_salt("uid_mode_combo")
                    .selected_text(mode_label)
                    .show_ui(ui, |ui| {
                        for (val, lbl) in [
                            (UniqueIdMode::AutoDistinctTokens, "Auto (Distinct Tokens)"),
                            (UniqueIdMode::FirstToken, "First Token"),
                            (UniqueIdMode::LastToken, "Last Token"),
                            (UniqueIdMode::TokenIndex, "Token Index"),
                            (UniqueIdMode::Regex, "Custom Regex"),
                        ] {
                            if ui
                                .selectable_value(&mut self.config.unique_id_mode, val, lbl)
                                .changed()
                            {
                                self.uid_preview_cache = None;
                                self.combine_out_preview_dirty = true;
                            }
                        }
                    });
            });
            if self.config.unique_id_mode == UniqueIdMode::TokenIndex {
                ui.horizontal(|ui| {
                    ui.label("Index (1=first, -1=last):");
                    if ui
                        .add(
                            egui::DragValue::new(&mut self.config.unique_id_token_index)
                                .range(-50..=50),
                        )
                        .changed()
                    {
                        self.uid_preview_cache = None;
                        self.combine_out_preview_dirty = true;
                    }
                });
            }
            if self.config.unique_id_mode == UniqueIdMode::Regex {
                ui.horizontal(|ui| {
                    ui.label("Pattern:");
                    if ui
                        .add(
                            egui::TextEdit::singleline(&mut self.config.unique_id_regex)
                                .hint_text(r"e.g. DIV-([A-Z]+)"),
                        )
                        .changed()
                    {
                        self.uid_preview_cache = None;
                        self.combine_out_preview_dirty = true;
                    }
                });
            }
        });

        // Filters & Columns Buttons (E9 & E10)
        ui.horizontal(|ui| {
            let f_count = self.config.row_filters.len();
            if ui.button(format!("🔍 Filters ({})", f_count)).clicked() {
                self.draft_filters = self.config.row_filters.clone();
                self.draft_filter_logic = self.config.row_filter_logic;
                self.rules_modal_scope = Some(RulesScope::Combine);
            }
            let c_count = self.config.column_rules.len();
            let c_label = if c_count > 0 {
                format!("🗂 Columns ({} edited)", c_count)
            } else {
                "🗂 Columns (all)".to_string()
            };
            if ui.button(c_label).clicked() {
                let headers = self.discovered_headers_for_scope(RulesScope::Combine);
                self.draft_column_rules = headers
                    .into_iter()
                    .map(|h| {
                        self.config
                            .column_rules
                            .iter()
                            .find(|r| r.source_name.eq_ignore_ascii_case(&h))
                            .cloned()
                            .unwrap_or(ColumnRule {
                                source_name: h,
                                rename_to: String::new(),
                                drop: false,
                            })
                    })
                    .collect();
                self.columns_modal_scope = Some(RulesScope::Combine);
            }
        });

        ui.horizontal_wrapped(|ui| {
            let mut changed = false;
            changed |= ui
                .checkbox(&mut self.config.add_source_column, "Source_File")
                .changed();
            changed |= ui
                .checkbox(&mut self.config.add_source_sheet_column, "Source_Sheet")
                .changed();
            changed |= ui
                .checkbox(&mut self.config.trim_whitespace, "Trim")
                .changed();
            changed |= ui
                .checkbox(&mut self.config.skip_empty_rows, "Skip Empty")
                .changed();
            changed |= ui
                .checkbox(&mut self.config.deduplicate_rows, "Deduplicate")
                .changed();
            ui.checkbox(&mut self.config.style_headers, "Bold & Auto-fit");
            ui.checkbox(&mut self.config.warn_on_mismatched_columns, "Warn Mismatch");
            ui.checkbox(&mut self.config.auto_open_output, "Auto-open Folder");
            if changed {
                self.combine_out_preview_dirty = true;
            }
        });

        // CSV typed parsing (E8 — OFF by default)
        egui::Frame::group(ui.style()).show(ui, |ui| {
            if ui
                .checkbox(
                    &mut self.config.parse_csv_types,
                    "Parse CSV numbers & ISO dates (DD-MM-YYYY)",
                )
                .changed()
            {
                self.combine_out_preview_dirty = true;
            }
            if self.config.parse_csv_types {
                ui.checkbox(
                    &mut self.config.only_convert_columns_without_leading_zeros,
                    "Only convert columns with no leading zeros (warns otherwise)",
                );
            }
        });
    }

    fn render_splitter_tab(&mut self, ui: &mut egui::Ui) {
        let wide = ui.available_width() >= 880.0;
        if wide {
            let right_w = (ui.available_width() * 0.42).clamp(360.0, 480.0);
            let left_w = (ui.available_width() - right_w - 16.0).max(360.0);
            ui.horizontal_top(|ui| {
                ui.allocate_ui_with_layout(
                    Vec2::new(left_w, ui.available_height()),
                    egui::Layout::top_down(egui::Align::LEFT),
                    |ui| {
                        egui::ScrollArea::vertical()
                            .id_salt("splitter_left_scroll")
                            .show(ui, |ui| {
                                self.render_splitter_left_pane(ui);
                            });
                    },
                );
                ui.add_space(8.0);
                ui.allocate_ui_with_layout(
                    Vec2::new(right_w, ui.available_height()),
                    egui::Layout::top_down(egui::Align::LEFT),
                    |ui| {
                        self.render_splitter_output_preview_card(ui);
                        ui.add_space(6.0);
                        egui::ScrollArea::vertical()
                            .id_salt("splitter_right_scroll")
                            .show(ui, |ui| {
                                self.render_splitter_config_pane(ui);
                            });
                    },
                );
            });
        } else {
            egui::ScrollArea::vertical()
                .id_salt("splitter_stack_scroll")
                .show(ui, |ui| {
                    self.render_splitter_output_preview_card(ui);
                    ui.add_space(6.0);
                    self.render_splitter_left_pane(ui);
                    ui.add_space(6.0);
                    self.render_splitter_config_pane(ui);
                });
        }
    }

    fn render_splitter_left_pane(&mut self, ui: &mut egui::Ui) {
        ui.label(RichText::new("✂ Split Workbook or Tab into Individual Files / Tabs").strong());

        // Source File + Preview button (S1)
        ui.horizontal_wrapped(|ui| {
            ui.label("Source File:");
            let disp = self
                .splitter_source
                .as_ref()
                .and_then(|p| p.file_name())
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_else(|| "No file selected".to_string());
            if self.splitter_source.is_some() {
                if ui.link(RichText::new(disp).strong()).clicked() {
                    let sn = self.splitter_config.target_sheet.clone();
                    self.open_split_source_preview(sn, 50);
                }
            } else {
                ui.monospace(disp);
            }

            if ui.button("📂 Browse").clicked() && !self.is_splitting {
                if let Some(file) = rfd::FileDialog::new()
                    .add_filter(
                        "Excel & CSV Files",
                        &["xlsx", "xls", "xlsm", "xlsb", "csv", "tsv"],
                    )
                    .pick_file()
                {
                    self.set_splitter_source(file);
                }
            }
            if ui
                .add_enabled(self.splitter_source.is_some(), egui::Button::new("👁 Preview"))
                .clicked()
            {
                let sn = self.splitter_config.target_sheet.clone();
                self.open_split_source_preview(sn, 50);
            }
        });

        // Sheets Checklist when BySheet
        if self.splitter_config.split_mode == SplitMode::BySheet
            && !self.splitter_detected_sheets.is_empty()
        {
            ui.add_space(4.0);
            egui::Frame::group(ui.style()).show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label(
                        RichText::new(format!(
                            "Detected Sheets ({}):",
                            self.splitter_detected_sheets.len()
                        ))
                        .strong(),
                    );
                    if ui.small_button("Select All").clicked() {
                        for (name, _) in &self.splitter_detected_sheets {
                            self.splitter_selected_sheets.insert(name.clone());
                        }
                        self.split_out_preview_dirty = true;
                    }
                    if ui.small_button("Deselect All").clicked() {
                        self.splitter_selected_sheets.clear();
                        self.split_out_preview_dirty = true;
                    }
                });

                egui::ScrollArea::vertical()
                    .id_salt("split_sheets_scroll")
                    .max_height(130.0)
                    .show(ui, |ui| {
                        for (sheet_name, row_count) in &self.splitter_detected_sheets {
                            let mut checked = self.splitter_selected_sheets.contains(sheet_name);
                            let label = format!("{} (~{} rows)", sheet_name, row_count);
                            if ui.checkbox(&mut checked, label).changed() {
                                if checked {
                                    self.splitter_selected_sheets.insert(sheet_name.clone());
                                } else {
                                    self.splitter_selected_sheets.remove(sheet_name);
                                }
                                self.split_out_preview_dirty = true;
                            }
                        }
                    });
            });
        }

        ui.add_space(8.0);
        ui.separator();

        // Split Action Bar
        ui.horizontal(|ui| {
            let btn = egui::Button::new(if self.is_splitting {
                "⏳ Splitting..."
            } else if self.splitter_config.split_mode == SplitMode::ByColumn {
                "✂ Split by Column"
            } else {
                "✂ Split Sheets"
            })
            .min_size(Vec2::new(150.0, 30.0));

            let can_split = !self.is_splitting
                && self.splitter_source.is_some()
                && (self.splitter_config.split_mode == SplitMode::ByColumn
                    || !self.splitter_selected_sheets.is_empty());
            if ui.add_enabled(can_split, btn).clicked() {
                self.start_splitting();
            }

            if self.is_splitting {
                let cancel_btn = egui::Button::new("🛑 Stop")
                    .fill(Color32::from_rgb(185, 28, 28))
                    .min_size(Vec2::new(90.0, 30.0));
                if ui.add(cancel_btn).clicked() {
                    self.cancel_splitting();
                }
                ui.spinner();
            }

            ui.label(RichText::new(&self.split_status).strong());
        });

        ui.add(egui::ProgressBar::new(self.split_progress_ratio).show_percentage());
        render_timing_label(
            ui,
            self.is_splitting,
            self.split_start_time,
            self.split_elapsed,
            self.split_progress_ratio,
        );

        // Generated Output Files (clickable for S2 preview!)
        if !self.split_output_files.is_empty() {
            ui.add_space(6.0);
            egui::Frame::group(ui.style())
                .fill(Color32::from_rgba_premultiplied(16, 185, 129, 25))
                .show(ui, |ui| {
                    ui.label(
                        RichText::new(format!(
                            "Generated Files ({}):",
                            self.split_output_files.len()
                        ))
                        .color(Color32::from_rgb(52, 211, 153))
                        .strong(),
                    );
                    let mut preview_path: Option<PathBuf> = None;
                    egui::ScrollArea::vertical()
                        .id_salt("split_results_scroll")
                        .max_height(130.0)
                        .show(ui, |ui| {
                            for p in &self.split_output_files {
                                ui.horizontal(|ui| {
                                    let name = p
                                        .file_name()
                                        .map(|n| n.to_string_lossy().to_string())
                                        .unwrap_or_default();
                                    if ui
                                        .link(name)
                                        .on_hover_text("Click to preview generated file")
                                        .clicked()
                                    {
                                        preview_path = Some(p.clone());
                                    }
                                    if ui.small_button("📂 Open").clicked() {
                                        let _ = open::that(p);
                                    }
                                });
                            }
                        });
                    if let Some(p) = preview_path {
                        self.open_split_generated_preview(p, 50);
                    }
                });
        }

        if !self.split_logs.is_empty() {
            ui.add_space(4.0);
            ui.horizontal(|ui| {
                ui.label(RichText::new("Activity Log:").small());
                if ui.small_button("Clear").clicked() {
                    self.split_logs.clear();
                }
            });
            egui::Frame::dark_canvas(ui.style()).show(ui, |ui| {
                egui::ScrollArea::vertical()
                    .id_salt("split_log_scroll")
                    .max_height(90.0)
                    .show(ui, |ui| {
                        for line in &self.split_logs {
                            ui.label(RichText::new(line).monospace().small());
                        }
                    });
            });
        }
    }

    fn render_splitter_config_pane(&mut self, ui: &mut egui::Ui) {
        ui.label(RichText::new("⚙ Output & Splitting Settings:").strong());

        // Presets Bar (E5)
        ui.horizontal(|ui| {
            let mut load_name: Option<String> = None;
            egui::ComboBox::from_id_salt("split_preset_combo")
                .selected_text(if self.selected_split_preset.is_empty() {
                    "Presets…"
                } else {
                    &self.selected_split_preset
                })
                .show_ui(ui, |ui| {
                    for p in &self.presets.splitter_presets {
                        if ui
                            .selectable_value(
                                &mut self.selected_split_preset,
                                p.name.clone(),
                                &p.name,
                            )
                            .clicked()
                        {
                            load_name = Some(p.name.clone());
                        }
                    }
                });
            if let Some(name) = load_name {
                if let Some(found) = self
                    .presets
                    .splitter_presets
                    .iter()
                    .find(|p| p.name == name)
                {
                    self.splitter_config = found.config.clone();
                    self.split_out_preview_dirty = true;
                }
            }
            ui.add(
                egui::TextEdit::singleline(&mut self.new_preset_name)
                    .hint_text("Preset name")
                    .desired_width(100.0),
            );
            if ui.small_button("Save").clicked() && !self.new_preset_name.trim().is_empty() {
                let name = self.new_preset_name.trim().to_string();
                self.presets
                    .splitter_presets
                    .retain(|p| !p.name.eq_ignore_ascii_case(&name));
                self.presets.splitter_presets.push(ConfigPreset {
                    name: name.clone(),
                    version: 1,
                    config: self.splitter_config.clone(),
                });
                self.presets.save();
                self.selected_split_preset = name;
                self.new_preset_name.clear();
            }
            if !self.selected_split_preset.is_empty() && ui.small_button("🗑").clicked() {
                let del = self.selected_split_preset.clone();
                self.presets.splitter_presets.retain(|p| p.name != del);
                self.presets.save();
                self.selected_split_preset.clear();
            }
        });

        ui.horizontal(|ui| {
            ui.label("Mode:");
            if ui
                .radio_value(
                    &mut self.splitter_config.split_mode,
                    SplitMode::BySheet,
                    "By Sheet",
                )
                .changed()
                || ui
                    .radio_value(
                        &mut self.splitter_config.split_mode,
                        SplitMode::ByColumn,
                        "By Column Value",
                    )
                    .changed()
            {
                self.split_out_preview_dirty = true;
            }
        });

        if self.splitter_config.split_mode == SplitMode::ByColumn
            && !self.splitter_detected_sheets.is_empty()
        {
            egui::Frame::group(ui.style()).show(ui, |ui| {
                ui.horizontal(|ui| {
                    ui.label("Target Tab:");
                    let mut changed = false;
                    egui::ComboBox::from_id_salt("split_target_sheet_combo")
                        .selected_text(&self.splitter_config.target_sheet)
                        .show_ui(ui, |ui| {
                            for (sheet_name, row_count) in &self.splitter_detected_sheets {
                                if ui
                                    .selectable_value(
                                        &mut self.splitter_config.target_sheet,
                                        sheet_name.clone(),
                                        format!("{} (~{} rows)", sheet_name, row_count),
                                    )
                                    .changed()
                                {
                                    changed = true;
                                }
                            }
                        });
                    if changed {
                        self.refresh_splitter_preview();
                    }
                });

                let hdr_idx = self
                    .splitter_config
                    .exclude_top_rows
                    .saturating_add(self.splitter_config.header_row_no.saturating_sub(1));
                let hdr_cells: Vec<String> = self
                    .splitter_preview
                    .as_ref()
                    .and_then(|p| p.rows.get(hdr_idx))
                    .cloned()
                    .unwrap_or_default();

                ui.horizontal(|ui| {
                    ui.label("Primary Col:");
                    if ui
                        .add(
                            egui::TextEdit::singleline(&mut self.splitter_config.split_column)
                                .desired_width(48.0),
                        )
                        .changed()
                    {
                        self.split_out_preview_dirty = true;
                    }
                    if ui.small_button("Preview Groups").clicked() {
                        self.split_out_preview_dirty = true;
                        self.show_split_groups_modal = true;
                    }
                });

                // Multi-column split key (S7)
                if !hdr_cells.is_empty() {
                    ui.horizontal(|ui| {
                        ui.weak("Multi-col key:");
                        ui.label("Sep:");
                        if ui
                            .add(
                                egui::TextEdit::singleline(
                                    &mut self.splitter_config.split_key_separator,
                                )
                                .desired_width(48.0),
                            )
                            .changed()
                        {
                            self.split_out_preview_dirty = true;
                        }
                    });
                    ui.horizontal_wrapped(|ui| {
                        for (c_idx, hdr) in hdr_cells.iter().enumerate().take(18) {
                            let letter = col_index_to_letters(c_idx);
                            let mut checked = self
                                .splitter_config
                                .split_columns
                                .iter()
                                .any(|s| s.eq_ignore_ascii_case(&letter));
                            let lbl = if hdr.trim().is_empty() {
                                letter.clone()
                            } else {
                                format!("{}: {}", letter, hdr.trim())
                            };
                            if ui.checkbox(&mut checked, lbl).changed() {
                                if checked {
                                    self.splitter_config.split_columns.push(letter);
                                } else {
                                    self.splitter_config
                                        .split_columns
                                        .retain(|s| !s.eq_ignore_ascii_case(&letter));
                                }
                                self.split_out_preview_dirty = true;
                            }
                        }
                    });
                }

                ui.horizontal(|ui| {
                    if ui
                        .radio_value(
                            &mut self.splitter_config.column_split_output,
                            ColumnSplitOutput::SeparateFiles,
                            "Separate Files",
                        )
                        .changed()
                        || ui
                            .radio_value(
                                &mut self.splitter_config.column_split_output,
                                ColumnSplitOutput::SingleWorkbookSheets,
                                "Tabs in One .xlsx",
                            )
                            .changed()
                    {
                        self.split_out_preview_dirty = true;
                    }
                });

                if self.splitter_config.column_split_output
                    == ColumnSplitOutput::SingleWorkbookSheets
                {
                    if ui
                        .checkbox(
                            &mut self.splitter_config.add_index_sheet,
                            "Add Summary / Index tab",
                        )
                        .changed()
                    {
                        self.split_out_preview_dirty = true;
                    }
                }

                let blank_lbl = match self.splitter_config.blank_key_mode {
                    BlankKeyMode::GroupAsBlank => "Group as '(Blank)'",
                    BlankKeyMode::SkipIfAllBlank => "Skip if all blank",
                    BlankKeyMode::SkipIfAnyBlank => "Skip if any blank",
                };
                egui::ComboBox::from_id_salt("split_blank_mode_combo")
                    .selected_text(blank_lbl)
                    .show_ui(ui, |ui| {
                        for (val, lbl) in [
                            (BlankKeyMode::GroupAsBlank, "Group as '(Blank)'"),
                            (BlankKeyMode::SkipIfAllBlank, "Skip if all blank"),
                            (BlankKeyMode::SkipIfAnyBlank, "Skip if any blank"),
                        ] {
                            if ui
                                .selectable_value(&mut self.splitter_config.blank_key_mode, val, lbl)
                                .changed()
                            {
                                self.splitter_config.skip_blank_split_keys =
                                    val != BlankKeyMode::GroupAsBlank;
                                self.split_out_preview_dirty = true;
                            }
                        }
                    });
            });
        }

        // Output Folder
        ui.horizontal(|ui| {
            ui.label("Output Folder:");
            ui.text_edit_singleline(&mut self.splitter_config.output_folder);
            if ui.button("📂 Browse").clicked() && !self.is_splitting {
                if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                    self.splitter_config.output_folder = folder.to_string_lossy().to_string();
                }
            }
        });

        // Output Format
        let show_format_choice = self.splitter_config.split_mode == SplitMode::BySheet
            || self.splitter_config.column_split_output == ColumnSplitOutput::SeparateFiles;
        if show_format_choice {
            ui.horizontal(|ui| {
                ui.label("Format:");
                if ui
                    .radio_value(
                        &mut self.splitter_config.output_format,
                        OutputFormat::Xlsx,
                        "Separate .xlsx",
                    )
                    .changed()
                    || ui
                        .radio_value(
                            &mut self.splitter_config.output_format,
                            OutputFormat::Csv,
                            "Separate .csv",
                        )
                        .changed()
                {
                    self.split_out_preview_dirty = true;
                }
            });
        }

        // Skip Top / Header / Skip Bottom (E1)
        ui.horizontal_wrapped(|ui| {
            ui.label("Skip Top:");
            if ui
                .add(egui::DragValue::new(&mut self.splitter_config.exclude_top_rows).range(0..=1000))
                .changed()
            {
                self.split_out_preview_dirty = true;
            }
            ui.label("Header:");
            if ui
                .add(egui::DragValue::new(&mut self.splitter_config.header_row_no).range(1..=1000))
                .changed()
            {
                self.split_out_preview_dirty = true;
            }
            ui.label("Skip Bottom:");
            if ui
                .add(
                    egui::DragValue::new(&mut self.splitter_config.exclude_bottom_rows)
                        .range(0..=1000),
                )
                .changed()
            {
                self.split_out_preview_dirty = true;
            }
        });

        // Filename Template + Presets (S5)
        ui.horizontal(|ui| {
            ui.label("Template:");
            if ui
                .add(
                    egui::TextEdit::singleline(&mut self.splitter_config.filename_template)
                        .desired_width(140.0),
                )
                .changed()
            {
                self.split_out_preview_dirty = true;
            }
            egui::ComboBox::from_id_salt("split_tmpl_preset_combo")
                .selected_text("Presets…")
                .show_ui(ui, |ui| {
                    for preset in [
                        "{sheet_name}",
                        "{source_name} - {sheet_name}",
                        "{column_value}",
                        "{source_name} - {column_value}",
                    ] {
                        if ui.selectable_label(false, preset).clicked() {
                            self.splitter_config.filename_template = preset.to_string();
                            self.split_out_preview_dirty = true;
                        }
                    }
                });
        });

        // Filters & Columns Buttons (E9 & E10)
        ui.horizontal(|ui| {
            let f_count = self.splitter_config.row_filters.len();
            if ui.button(format!("🔍 Filters ({})", f_count)).clicked() {
                self.draft_filters = self.splitter_config.row_filters.clone();
                self.draft_filter_logic = self.splitter_config.row_filter_logic;
                self.rules_modal_scope = Some(RulesScope::Split);
            }
            let c_count = self.splitter_config.column_rules.len();
            let c_label = if c_count > 0 {
                format!("🗂 Columns ({} edited)", c_count)
            } else {
                "🗂 Columns (all)".to_string()
            };
            if ui.button(c_label).clicked() {
                let headers = self.discovered_headers_for_scope(RulesScope::Split);
                self.draft_column_rules = headers
                    .into_iter()
                    .map(|h| {
                        self.splitter_config
                            .column_rules
                            .iter()
                            .find(|r| r.source_name.eq_ignore_ascii_case(&h))
                            .cloned()
                            .unwrap_or(ColumnRule {
                                source_name: h,
                                rename_to: String::new(),
                                drop: false,
                            })
                    })
                    .collect();
                self.columns_modal_scope = Some(RulesScope::Split);
            }
        });

        ui.horizontal_wrapped(|ui| {
            ui.checkbox(&mut self.splitter_config.style_headers, "Bold & Auto-fit");
            if ui
                .checkbox(&mut self.splitter_config.skip_empty_rows, "Skip Empty")
                .changed()
                || ui
                    .checkbox(&mut self.splitter_config.trim_whitespace, "Trim")
                    .changed()
            {
                self.split_out_preview_dirty = true;
            }
            ui.checkbox(&mut self.splitter_config.auto_open_output, "Auto-open Folder");
        });

        // CSV typed parsing (E8 — OFF by default)
        egui::Frame::group(ui.style()).show(ui, |ui| {
            if ui
                .checkbox(
                    &mut self.splitter_config.parse_csv_types,
                    "Parse CSV numbers & ISO dates (DD-MM-YYYY)",
                )
                .changed()
            {
                self.split_out_preview_dirty = true;
            }
            if self.splitter_config.parse_csv_types {
                ui.checkbox(
                    &mut self
                        .splitter_config
                        .only_convert_columns_without_leading_zeros,
                    "Only convert columns with no leading zeros",
                );
            }
        });
    }
}

use crate::combiner::{
    is_default_combine_filename, run_combine, suggest_combine_filename, CombineProgress,
    DEFAULT_COMBINE_FILENAME_STEM,
};
use crate::common::{col_index_to_letters, parse_column_ref, SheetPreview, WorkbookSource};
use crate::config::{
    AlignmentStrategy, AppConfig, ColumnSplitOutput, OutputFormat, SheetMode, SplitMode,
    SplitterConfig, ThemeMode,
};
use crate::splitter::{get_workbook_sheet_info, run_split, SplitProgress};
use calamine::{open_workbook_auto, Reader};
use crossbeam_channel::{unbounded, Receiver};
use eframe::egui::{self, Color32, RichText, Stroke, Vec2};
use std::collections::HashSet;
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

        thread::spawn(move || {
            let mut seen = existing;
            for path in paths {
                if path.is_file() {
                    if is_excel_or_csv(&path) && seen.insert(path.clone()) {
                        let _ = tx.send(FileScanEvent::Entry(make_file_entry(path)));
                    }
                } else if path.is_dir() {
                    for entry in WalkDir::new(path).into_iter().filter_map(|e| e.ok()) {
                        let p = entry.path().to_path_buf();
                        if p.is_file() && is_excel_or_csv(&p) && seen.insert(p.clone()) {
                            let _ = tx.send(FileScanEvent::Entry(make_file_entry(p)));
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
        match WorkbookSource::open(path).and_then(|mut s| s.preview_sheet(&target, false, 10)) {
            Ok(preview) => self.splitter_preview = Some(preview),
            Err(_) => self.splitter_preview = None,
        }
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

fn make_file_entry(path: PathBuf) -> FileEntry {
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
    let sheet_names = if matches!(ext.as_str(), "csv" | "tsv") {
        vec!["(CSV)".to_string()]
    } else if let Ok(reader) = open_workbook_auto(&path) {
        reader.sheet_names().to_vec()
    } else {
        Vec::new()
    };

    FileEntry {
        path,
        display_name,
        size_str,
        sheet_names,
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
    }
}

impl ExcelCombineApp {
    fn render_combiner_tab(&mut self, ui: &mut egui::Ui) {
        egui::ScrollArea::vertical().show(ui, |ui| {
            // File Selection Bar
            ui.horizontal(|ui| {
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

                if ui.button("⬆ Move Up").clicked() && !self.is_combining {
                    if let Some(idx) = self.selected_file_idx {
                        if idx > 0 && idx < self.files.len() {
                            self.files.swap(idx, idx - 1);
                            self.selected_file_idx = Some(idx - 1);
                        }
                    }
                }

                if ui.button("⬇ Move Down").clicked() && !self.is_combining {
                    if let Some(idx) = self.selected_file_idx {
                        if idx + 1 < self.files.len() {
                            self.files.swap(idx, idx + 1);
                            self.selected_file_idx = Some(idx + 1);
                        }
                    }
                }

                if ui.button("🗑 Clear All").clicked() && !self.is_combining {
                    self.files.clear();
                    self.file_paths_set.clear();
                    self.selected_file_idx = None;
                    self.all_unique_sheets.clear();
                    self.update_suggested_output_filename();
                }

                ui.label(format!("({} selected)", self.files.len()));
                if self.is_scanning_files {
                    ui.spinner();
                    ui.weak("Scanning...");
                }
            });

            // File Table Box
            egui::Frame::group(ui.style()).show(ui, |ui| {
                egui::ScrollArea::vertical().max_height(140.0).show(ui, |ui| {
                    if self.files.is_empty() {
                        ui.label("Drag and drop files/folders here, or use the buttons above.");
                    } else {
                        let mut to_remove = None;
                        for (idx, entry) in self.files.iter().enumerate() {
                            ui.horizontal(|ui| {
                                if ui.small_button("❌").clicked() && !self.is_combining {
                                    to_remove = Some(idx);
                                }

                                let is_selected = self.selected_file_idx == Some(idx);
                                let sheets_summary = if entry.sheet_names.len() <= 2 {
                                    entry.sheet_names.join(", ")
                                } else {
                                    format!("{} sheets", entry.sheet_names.len())
                                };

                                let label_text = format!("{}. {} [{}] ({})", idx + 1, entry.display_name, entry.size_str, sheets_summary);
                                if ui.selectable_label(is_selected, label_text).clicked() {
                                    self.selected_file_idx = Some(idx);
                                }
                            });
                        }
                        if let Some(idx) = to_remove {
                            let removed = self.files.remove(idx);
                            self.file_paths_set.remove(&removed.path);
                            if self.selected_file_idx == Some(idx) {
                                self.selected_file_idx = None;
                            } else if let Some(sel) = self.selected_file_idx {
                                if sel > idx {
                                    self.selected_file_idx = Some(sel - 1);
                                }
                            }
                            self.refresh_sheet_inventory();
                            self.update_suggested_output_filename();
                        }
                    }
                });
            });

            ui.add_space(6.0);
            ui.label(RichText::new("⚙ Output & Sheet Configuration:").strong());

            // Output Folder
            ui.horizontal(|ui| {
                ui.label("Output Folder:  ");
                ui.text_edit_singleline(&mut self.config.output_folder);
                if ui.button("📂 Browse").clicked() && !self.is_combining {
                    if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                        self.config.output_folder = folder.to_string_lossy().to_string();
                    }
                }
            });

            // Output Filename & Format
            ui.horizontal(|ui| {
                ui.label("Output Filename:");
                if ui.text_edit_singleline(&mut self.config.output_filename).changed() {
                    self.output_filename_is_custom = !self.config.output_filename.trim().is_empty();
                }
                ui.weak("(tokens: {date}, {datetime})");

                ui.add_space(10.0);
                ui.label("Format:");
                let mut format_changed = false;
                format_changed |= ui
                    .radio_value(&mut self.config.output_format, OutputFormat::Xlsx, "XLSX")
                    .changed();
                format_changed |= ui
                    .radio_value(&mut self.config.output_format, OutputFormat::Csv, "CSV")
                    .changed();
                if format_changed {
                    self.update_suggested_output_filename();
                }
            });

            if self.config.output_format == OutputFormat::Xlsx {
                ui.horizontal(|ui| {
                    ui.label("Combined Sheet Name:");
                    ui.text_edit_singleline(&mut self.config.combined_sheet_name);
                });
            }

            // Sheet Selection Mode
            ui.horizontal(|ui| {
                ui.label("Sheet Combine Mode:");
                ui.radio_value(&mut self.config.sheet_mode, SheetMode::FirstOnly, "First sheet only");
                ui.radio_value(&mut self.config.sheet_mode, SheetMode::AllSheets, "All sheets in each file");

                let is_custom = matches!(self.config.sheet_mode, SheetMode::SelectedSubset(_));
                if ui.selectable_label(is_custom, "Specific / Multi-select…").clicked() && !is_custom {
                    let list: Vec<String> = self.selected_sheets_set.iter().cloned().collect();
                    self.config.sheet_mode = SheetMode::SelectedSubset(list);
                }
            });

            // If Multi-select subset mode is active, display available sheets checkboxes
            if matches!(self.config.sheet_mode, SheetMode::SelectedSubset(_)) {
                egui::Frame::group(ui.style()).show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label(RichText::new("Select sheets to include across workbooks:").small().strong());
                        if ui.small_button("Check All").clicked() {
                            for s in &self.all_unique_sheets {
                                self.selected_sheets_set.insert(s.clone());
                            }
                        }
                        if ui.small_button("Uncheck All").clicked() {
                            self.selected_sheets_set.clear();
                        }
                    });

                    if self.all_unique_sheets.is_empty() {
                        ui.weak("(Add Excel files above to discover sheet names)");
                    } else {
                        ui.horizontal_wrapped(|ui| {
                            for s in &self.all_unique_sheets {
                                let mut checked = self.selected_sheets_set.contains(s);
                                if ui.checkbox(&mut checked, s).changed() {
                                    if checked {
                                        self.selected_sheets_set.insert(s.clone());
                                    } else {
                                        self.selected_sheets_set.remove(s);
                                    }
                                }
                            }
                        });
                    }
                });
            }

            // Exclude top rows & Header row number
            ui.horizontal(|ui| {
                ui.label("Exclude Top Rows from each file:");
                ui.add(egui::DragValue::new(&mut self.config.exclude_top_rows).range(0..=1000));
                ui.add_space(20.0);
                ui.label("Header Row No (1-based):");
                ui.add(egui::DragValue::new(&mut self.config.header_row_no).range(1..=1000));
            });

            ui.add_space(6.0);
            ui.label(RichText::new("🔧 Rules & Alignment Options:").strong());

            ui.horizontal(|ui| {
                ui.label("Column Alignment:");
                ui.radio_value(&mut self.config.alignment_strategy, AlignmentStrategy::ByPosition, "By Position/Index");
                ui.radio_value(&mut self.config.alignment_strategy, AlignmentStrategy::ByHeaderName, "By Header Name (Full Union)");
            });

            ui.horizontal_wrapped(|ui| {
                ui.checkbox(&mut self.config.add_source_column, "Add 'Source_File' column");
                ui.checkbox(&mut self.config.add_source_sheet_column, "Add 'Source_Sheet' column");
                ui.checkbox(&mut self.config.trim_whitespace, "Trim Whitespace");
                ui.checkbox(&mut self.config.skip_empty_rows, "Skip Empty Rows");
                ui.checkbox(&mut self.config.deduplicate_rows, "Deduplicate Rows");
                ui.checkbox(&mut self.config.style_headers, "Bold Headers & Auto-fit Columns");
                ui.checkbox(&mut self.config.warn_on_mismatched_columns, "Warn on Mismatched Columns");
                ui.checkbox(&mut self.config.auto_open_output, "Auto-open Folder");
            });

            ui.add_space(8.0);
            ui.separator();

            // Action & Status
            ui.horizontal(|ui| {
                let combine_btn = egui::Button::new(if self.is_combining { "⏳ Combining..." } else { "🚀 Combine Files" })
                    .min_size(Vec2::new(150.0, 30.0));

                if ui.add_enabled(!self.is_combining && !self.files.is_empty(), combine_btn).clicked() {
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
                egui::Frame::group(ui.style()).fill(Color32::from_rgba_premultiplied(16, 185, 129, 30)).show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label(RichText::new("✅ Output Ready:").color(Color32::from_rgb(52, 211, 153)).strong());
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
                egui::Frame::group(ui.style()).fill(Color32::from_rgba_premultiplied(245, 158, 11, 25)).show(ui, |ui| {
                    ui.label(RichText::new(format!("⚠️ {} Column Mismatch Warnings:", self.combine_warnings.len())).color(Color32::from_rgb(251, 191, 36)).strong());
                    for w in self.combine_warnings.iter().take(3) {
                        ui.label(RichText::new(w).small());
                    }
                    if self.combine_warnings.len() > 3 {
                        ui.label(RichText::new(format!("... and {} more warnings (see Activity Log)", self.combine_warnings.len() - 3)).small().weak());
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
                    egui::ScrollArea::vertical().max_height(90.0).show(ui, |ui| {
                        for line in &self.combine_logs {
                            ui.label(RichText::new(line).monospace().small());
                        }
                    });
                });
            }
        });
    }

    fn render_splitter_tab(&mut self, ui: &mut egui::Ui) {
        egui::ScrollArea::vertical().show(ui, |ui| {
            ui.label(RichText::new("✂ Split Workbook or Tab into Individual Files / Tabs").strong());
            ui.label("Split sheets into separate files, or split a single tab by unique values in any column.");

            ui.add_space(6.0);

            // Source File
            ui.horizontal(|ui| {
                ui.label("Source File:");
                let disp = self
                    .splitter_source
                    .as_ref()
                    .map(|p| p.to_string_lossy().to_string())
                    .unwrap_or_else(|| "No file selected".to_string());
                ui.monospace(disp);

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
            });

            // Split Mode Selector
            ui.add_space(4.0);
            ui.horizontal(|ui| {
                ui.label(RichText::new("Split Mode:").strong());
                ui.radio_value(
                    &mut self.splitter_config.split_mode,
                    SplitMode::BySheet,
                    "By Sheet (Workbook -> Files)",
                );
                ui.radio_value(
                    &mut self.splitter_config.split_mode,
                    SplitMode::ByColumn,
                    "By Column Value (Tab -> Files / Tabs)",
                );
            });

            if self.splitter_config.split_mode == SplitMode::BySheet {
                // Sheets Checklist
                if !self.splitter_detected_sheets.is_empty() {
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
                            }
                            if ui.small_button("Deselect All").clicked() {
                                self.splitter_selected_sheets.clear();
                            }
                            ui.weak(format!("({} selected)", self.splitter_selected_sheets.len()));
                        });

                        egui::ScrollArea::vertical().max_height(110.0).show(ui, |ui| {
                            for (sheet_name, row_count) in &self.splitter_detected_sheets {
                                let mut checked = self.splitter_selected_sheets.contains(sheet_name);
                                let label = format!("{} (~{} rows)", sheet_name, row_count);
                                if ui.checkbox(&mut checked, label).changed() {
                                    if checked {
                                        self.splitter_selected_sheets.insert(sheet_name.clone());
                                    } else {
                                        self.splitter_selected_sheets.remove(sheet_name);
                                    }
                                }
                            }
                        });
                    });
                }
            } else if !self.splitter_detected_sheets.is_empty() {
                ui.add_space(4.0);
                egui::Frame::group(ui.style()).show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label("Target Tab:");
                        let current_target = if self.splitter_config.target_sheet.is_empty() {
                            self.splitter_detected_sheets[0].0.clone()
                        } else {
                            self.splitter_config.target_sheet.clone()
                        };
                        let mut changed_sheet = false;
                        egui::ComboBox::from_id_salt("split_target_sheet_combo")
                            .selected_text(&current_target)
                            .show_ui(ui, |ui| {
                                for (sheet_name, row_count) in &self.splitter_detected_sheets {
                                    let label = format!("{} (~{} rows)", sheet_name, row_count);
                                    if ui
                                        .selectable_value(
                                            &mut self.splitter_config.target_sheet,
                                            sheet_name.clone(),
                                            label,
                                        )
                                        .changed()
                                    {
                                        changed_sheet = true;
                                    }
                                }
                            });
                        if changed_sheet {
                            self.refresh_splitter_preview();
                        }
                    });

                    let header_abs_idx = self
                        .splitter_config
                        .exclude_top_rows
                        .saturating_add(self.splitter_config.header_row_no.saturating_sub(1));
                    let header_cells: Vec<String> = self
                        .splitter_preview
                        .as_ref()
                        .and_then(|p| p.rows.get(header_abs_idx))
                        .cloned()
                        .unwrap_or_default();

                    ui.horizontal(|ui| {
                        ui.label("Split by Column:");
                        let current_col_idx =
                            parse_column_ref(&self.splitter_config.split_column).unwrap_or(0);
                        let current_letter = col_index_to_letters(current_col_idx);
                        let current_hdr = header_cells
                            .get(current_col_idx)
                            .filter(|s| !s.trim().is_empty())
                            .map(|s| format!("{} — {}", current_letter, s))
                            .unwrap_or_else(|| format!("Column {}", current_letter));

                        egui::ComboBox::from_id_salt("split_col_combo")
                            .selected_text(current_hdr)
                            .show_ui(ui, |ui| {
                                let col_count = header_cells.len().max(1);
                                for c_idx in 0..col_count {
                                    let letter = col_index_to_letters(c_idx);
                                    let label = header_cells
                                        .get(c_idx)
                                        .filter(|s| !s.trim().is_empty())
                                        .map(|s| format!("{} — {}", letter, s))
                                        .unwrap_or_else(|| format!("Column {}", letter));
                                    ui.selectable_value(
                                        &mut self.splitter_config.split_column,
                                        letter,
                                        label,
                                    );
                                }
                            });

                        ui.label("or Column Ref:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.splitter_config.split_column)
                                .desired_width(48.0),
                        );
                        ui.weak("(A, B, or 1-based)");
                    });

                    ui.horizontal(|ui| {
                        ui.label("Split Output Target:");
                        ui.radio_value(
                            &mut self.splitter_config.column_split_output,
                            ColumnSplitOutput::SeparateFiles,
                            "Separate Files (.xlsx / .csv)",
                        );
                        ui.radio_value(
                            &mut self.splitter_config.column_split_output,
                            ColumnSplitOutput::SingleWorkbookSheets,
                            "Separate Tabs in One .xlsx",
                        );
                    });

                    ui.checkbox(
                        &mut self.splitter_config.skip_blank_split_keys,
                        "Skip rows where split column is blank (otherwise grouped into '(Blank)')",
                    );
                });
            }

            // Data Preview (First 10 Rows)
            if let Some(preview) = &self.splitter_preview {
                ui.add_space(4.0);
                egui::CollapsingHeader::new(format!(
                    "Preview: '{}' (first {} of {} rows)",
                    preview.sheet_name,
                    preview.rows.len(),
                    preview.total_rows
                ))
                .default_open(false)
                .show(ui, |ui| {
                    let header_abs_idx = self
                        .splitter_config
                        .exclude_top_rows
                        .saturating_add(self.splitter_config.header_row_no.saturating_sub(1));
                    let max_cols = preview.rows.iter().map(|r| r.len()).max().unwrap_or(0).min(12);
                    egui::ScrollArea::horizontal().max_height(160.0).show(ui, |ui| {
                        egui::Grid::new("splitter_preview_grid")
                            .striped(true)
                            .min_col_width(60.0)
                            .show(ui, |ui| {
                                ui.label(RichText::new("Row").strong().small());
                                for c_idx in 0..max_cols {
                                    ui.label(
                                        RichText::new(col_index_to_letters(c_idx))
                                            .strong()
                                            .small(),
                                    );
                                }
                                ui.end_row();

                                for (r_idx, row) in preview.rows.iter().enumerate() {
                                    let tag = if r_idx == header_abs_idx {
                                        format!("{} (Header)", r_idx + 1)
                                    } else if r_idx < header_abs_idx {
                                        format!("{} (Skip)", r_idx + 1)
                                    } else {
                                        format!("{}", r_idx + 1)
                                    };
                                    let row_txt = RichText::new(tag).small();
                                    let row_txt = if r_idx == header_abs_idx {
                                        row_txt.strong()
                                    } else if r_idx < header_abs_idx {
                                        row_txt.weak()
                                    } else {
                                        row_txt
                                    };
                                    ui.label(row_txt);

                                    for c_idx in 0..max_cols {
                                        let val = row.get(c_idx).map(String::as_str).unwrap_or("");
                                        let cell_txt = RichText::new(val).small();
                                        let cell_txt = if r_idx == header_abs_idx {
                                            cell_txt.strong()
                                        } else if r_idx < header_abs_idx {
                                            cell_txt.weak()
                                        } else {
                                            cell_txt
                                        };
                                        ui.label(cell_txt);
                                    }
                                    ui.end_row();
                                }
                            });
                    });
                });
            }

            ui.add_space(6.0);
            ui.label(RichText::new("⚙ Output & Splitting Settings:").strong());

            // Output Folder
            ui.horizontal(|ui| {
                ui.label("Output Folder:  ");
                ui.text_edit_singleline(&mut self.splitter_config.output_folder);
                if ui.button("📂 Browse").clicked() && !self.is_splitting {
                    if let Some(folder) = rfd::FileDialog::new().pick_folder() {
                        self.splitter_config.output_folder = folder.to_string_lossy().to_string();
                    }
                }
            });

            // Output Format & Filename Template
            let show_format_choice = self.splitter_config.split_mode == SplitMode::BySheet
                || self.splitter_config.column_split_output == ColumnSplitOutput::SeparateFiles;
            if show_format_choice {
                ui.horizontal(|ui| {
                    ui.label("Output Format:");
                    ui.radio_value(
                        &mut self.splitter_config.output_format,
                        OutputFormat::Xlsx,
                        "Separate .xlsx",
                    );
                    ui.radio_value(
                        &mut self.splitter_config.output_format,
                        OutputFormat::Csv,
                        "Separate .csv",
                    );
                });
            }

            ui.horizontal(|ui| {
                ui.label("Skip Top Rows:");
                ui.add(egui::DragValue::new(&mut self.splitter_config.exclude_top_rows).range(0..=1000));
                ui.add_space(12.0);
                ui.label("Header Row No (1-based):");
                ui.add(egui::DragValue::new(&mut self.splitter_config.header_row_no).range(1..=1000));
            });

            ui.horizontal(|ui| {
                ui.label("Filename Template:");
                ui.text_edit_singleline(&mut self.splitter_config.filename_template);
                ui.weak("(tokens: {sheet_name}, {column_value}, {source_name}, {date})");
            });

            // Rules & Options
            ui.horizontal_wrapped(|ui| {
                ui.checkbox(&mut self.splitter_config.style_headers, "Bold Headers & Auto-fit Columns");
                ui.checkbox(&mut self.splitter_config.skip_empty_rows, "Skip Empty Rows");
                ui.checkbox(&mut self.splitter_config.trim_whitespace, "Trim Whitespace");
                ui.checkbox(&mut self.splitter_config.auto_open_output, "Auto-open Output Folder");
            });

            ui.add_space(8.0);
            ui.separator();

            // Split Action Bar
            ui.horizontal(|ui| {
                let btn = egui::Button::new(if self.is_splitting { "⏳ Splitting..." } else { "✂ Split Sheets" })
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

            // Output Files list
            if !self.split_output_files.is_empty() {
                ui.add_space(6.0);
                egui::Frame::group(ui.style()).fill(Color32::from_rgba_premultiplied(16, 185, 129, 25)).show(ui, |ui| {
                    ui.label(RichText::new(format!("Generated Files ({}):", self.split_output_files.len())).color(Color32::from_rgb(52, 211, 153)).strong());
                    egui::ScrollArea::vertical().max_height(100.0).show(ui, |ui| {
                        for p in &self.split_output_files {
                            ui.horizontal(|ui| {
                                ui.label(p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default());
                                if ui.small_button("📂 Open").clicked() {
                                    let _ = open::that(p);
                                }
                            });
                        }
                    });
                });
            }

            // Split Activity Log
            if !self.split_logs.is_empty() {
                ui.add_space(4.0);
                ui.horizontal(|ui| {
                    ui.label(RichText::new("Activity Log:").small());
                    if ui.small_button("Clear").clicked() {
                        self.split_logs.clear();
                    }
                });
                egui::Frame::dark_canvas(ui.style()).show(ui, |ui| {
                    egui::ScrollArea::vertical().max_height(80.0).show(ui, |ui| {
                        for line in &self.split_logs {
                            ui.label(RichText::new(line).monospace().small());
                        }
                    });
                });
            }
        });
    }
}

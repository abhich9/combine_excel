use serde::{Deserialize, Serialize};

#[cfg(feature = "desktop")]
use std::fs;
#[cfg(feature = "desktop")]
use std::path::PathBuf;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum ThemeMode {
    #[default]
    Auto,
    Light,
    Dark,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum AlignmentStrategy {
    #[default]
    ByPosition,
    ByHeaderName,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum OutputFormat {
    #[default]
    Xlsx,
    Csv,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum SheetMode {
    #[default]
    FirstOnly,
    AllSheets,
    SpecificByName(String),
    SelectedSubset(Vec<String>),
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(default)]
pub struct AppConfig {
    pub output_folder: String,
    pub output_filename: String,
    pub combined_sheet_name: String,
    pub sheet_selector: String,
    pub sheet_mode: SheetMode,
    pub exclude_top_rows: usize,
    pub header_row_no: usize,
    pub alignment_strategy: AlignmentStrategy,
    pub warn_on_mismatched_columns: bool,
    pub add_source_column: bool,
    pub add_source_sheet_column: bool,
    pub trim_whitespace: bool,
    pub skip_empty_rows: bool,
    pub deduplicate_rows: bool,
    pub style_headers: bool,
    pub auto_open_output: bool,
    pub output_format: OutputFormat,
    pub theme: ThemeMode,
}

impl Default for AppConfig {
    fn default() -> Self {
        Self {
            output_folder: String::new(),
            output_filename: "Combined_Output.xlsx".to_string(),
            combined_sheet_name: "Combined".to_string(),
            sheet_selector: String::new(),
            sheet_mode: SheetMode::FirstOnly,
            exclude_top_rows: 0,
            header_row_no: 1,
            alignment_strategy: AlignmentStrategy::ByPosition,
            warn_on_mismatched_columns: true,
            add_source_column: false,
            add_source_sheet_column: false,
            trim_whitespace: true,
            skip_empty_rows: true,
            deduplicate_rows: false,
            style_headers: true,
            auto_open_output: true,
            output_format: OutputFormat::Xlsx,
            theme: ThemeMode::Auto,
        }
    }
}

#[cfg(feature = "desktop")]
fn resolve_config_path(filename: &str) -> PathBuf {
    let local = PathBuf::from(filename);
    if local.exists() {
        return local;
    }
    if let Ok(appdata) = std::env::var("APPDATA") {
        let dir = PathBuf::from(appdata).join("ExcelCombine");
        if fs::create_dir_all(&dir).is_ok() {
            return dir.join(filename);
        }
    }
    local
}

#[cfg(feature = "desktop")]
impl AppConfig {
    pub fn config_path() -> PathBuf {
        resolve_config_path("settings.json")
    }

    pub fn load() -> Self {
        let path = Self::config_path();
        if path.exists() {
            if let Ok(content) = fs::read_to_string(&path) {
                if let Ok(config) = serde_json::from_str::<AppConfig>(&content) {
                    return config;
                }
            }
        }
        AppConfig::default()
    }

    pub fn save(&self) {
        let path = Self::config_path();
        if let Ok(json) = serde_json::to_string_pretty(self) {
            let _ = fs::write(path, json);
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum SplitMode {
    #[default]
    BySheet,
    ByColumn,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum ColumnSplitOutput {
    #[default]
    SeparateFiles,
    SingleWorkbookSheets,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(default)]
pub struct SplitterConfig {
    pub source_file: String,
    pub output_folder: String,
    pub output_format: OutputFormat,
    pub split_mode: SplitMode,
    pub column_split_output: ColumnSplitOutput,
    pub target_sheet: String,
    pub split_column: String,
    pub exclude_top_rows: usize,
    pub header_row_no: usize,
    pub skip_blank_split_keys: bool,
    pub sheets_to_split: Vec<String>, // Empty means all sheets
    pub skip_empty_rows: bool,
    pub trim_whitespace: bool,
    pub style_headers: bool,
    pub filename_template: String, // e.g. "{sheet_name}"
    pub auto_open_output: bool,
}

impl Default for SplitterConfig {
    fn default() -> Self {
        Self {
            source_file: String::new(),
            output_folder: String::new(),
            output_format: OutputFormat::Xlsx,
            split_mode: SplitMode::BySheet,
            column_split_output: ColumnSplitOutput::SeparateFiles,
            target_sheet: String::new(),
            split_column: "A".to_string(),
            exclude_top_rows: 0,
            header_row_no: 1,
            skip_blank_split_keys: false,
            sheets_to_split: Vec::new(),
            skip_empty_rows: true,
            trim_whitespace: true,
            style_headers: true,
            filename_template: "{sheet_name}".to_string(),
            auto_open_output: true,
        }
    }
}

#[cfg(feature = "desktop")]
impl SplitterConfig {
    pub fn config_path() -> PathBuf {
        resolve_config_path("splitter_settings.json")
    }

    pub fn load() -> Self {
        let path = Self::config_path();
        if path.exists() {
            if let Ok(content) = fs::read_to_string(&path) {
                if let Ok(config) = serde_json::from_str::<SplitterConfig>(&content) {
                    return config;
                }
            }
        }
        SplitterConfig::default()
    }

    pub fn save(&self) {
        let path = Self::config_path();
        if let Ok(json) = serde_json::to_string_pretty(self) {
            let _ = fs::write(path, json);
        }
    }
}

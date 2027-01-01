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

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum CombineOutputLayout {
    #[default]
    SingleSheet,
    SeparateTabs,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum SeparateTabsGrouping {
    #[default]
    PerFileAndSheet,
    PerFile,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum UniqueIdMode {
    #[default]
    AutoDistinctTokens,
    FirstToken,
    LastToken,
    TokenIndex,
    Regex,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum BlankKeyMode {
    #[default]
    GroupAsBlank,
    SkipIfAllBlank,
    SkipIfAnyBlank,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum RowFilterOperator {
    #[default]
    Equals,
    NotEquals,
    Contains,
    NotContains,
    StartsWith,
    EndsWith,
    IsEmpty,
    IsNotEmpty,
    GreaterThan,
    LessThan,
    GreaterOrEqual,
    LessOrEqual,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize, Default)]
pub enum RowFilterLogic {
    #[default]
    And,
    Or,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub struct RowFilterRule {
    pub column: String,
    pub operator: RowFilterOperator,
    pub value: String,
    pub case_sensitive: bool,
}

impl Default for RowFilterRule {
    fn default() -> Self {
        Self {
            column: String::new(),
            operator: RowFilterOperator::Equals,
            value: String::new(),
            case_sensitive: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub struct ColumnRule {
    pub source_name: String,
    pub rename_to: String,
    pub drop: bool,
}

impl Default for ColumnRule {
    fn default() -> Self {
        Self {
            source_name: String::new(),
            rename_to: String::new(),
            drop: false,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(default)]
pub struct ConfigPreset<T: Default> {
    pub name: String,
    pub version: u32,
    pub config: T,
}

impl<T: Default> Default for ConfigPreset<T> {
    fn default() -> Self {
        Self {
            name: String::new(),
            version: 1,
            config: T::default(),
        }
    }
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
    pub output_layout: CombineOutputLayout,
    pub separate_tabs_grouping: SeparateTabsGrouping,
    pub use_unique_id_for_tab_names: bool,
    pub add_index_sheet: bool,
    pub add_unique_id_column: bool,
    pub unique_id_column_name: String,
    pub unique_id_mode: UniqueIdMode,
    pub unique_id_token_index: i32,
    pub unique_id_regex: String,
    pub exclude_bottom_rows: usize,
    pub preview_rows_per_file: usize,
    pub parse_csv_types: bool,
    pub only_convert_columns_without_leading_zeros: bool,
    pub row_filters: Vec<RowFilterRule>,
    pub row_filter_logic: RowFilterLogic,
    pub column_rules: Vec<ColumnRule>,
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
            output_layout: CombineOutputLayout::SingleSheet,
            separate_tabs_grouping: SeparateTabsGrouping::PerFileAndSheet,
            use_unique_id_for_tab_names: true,
            add_index_sheet: false,
            add_unique_id_column: false,
            unique_id_column_name: "File_ID".to_string(),
            unique_id_mode: UniqueIdMode::AutoDistinctTokens,
            unique_id_token_index: 1,
            unique_id_regex: String::new(),
            exclude_bottom_rows: 0,
            preview_rows_per_file: 5,
            parse_csv_types: false,
            only_convert_columns_without_leading_zeros: true,
            row_filters: Vec::new(),
            row_filter_logic: RowFilterLogic::And,
            column_rules: Vec::new(),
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
    pub split_columns: Vec<String>,
    pub split_key_separator: String,
    pub exclude_top_rows: usize,
    pub exclude_bottom_rows: usize,
    pub header_row_no: usize,
    pub skip_blank_split_keys: bool,
    pub blank_key_mode: BlankKeyMode,
    pub add_index_sheet: bool,
    pub preview_rows_per_group: usize,
    pub parse_csv_types: bool,
    pub only_convert_columns_without_leading_zeros: bool,
    pub row_filters: Vec<RowFilterRule>,
    pub row_filter_logic: RowFilterLogic,
    pub column_rules: Vec<ColumnRule>,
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
            split_columns: Vec::new(),
            split_key_separator: " - ".to_string(),
            exclude_top_rows: 0,
            exclude_bottom_rows: 0,
            header_row_no: 1,
            skip_blank_split_keys: false,
            blank_key_mode: BlankKeyMode::GroupAsBlank,
            add_index_sheet: false,
            preview_rows_per_group: 5,
            parse_csv_types: false,
            only_convert_columns_without_leading_zeros: true,
            row_filters: Vec::new(),
            row_filter_logic: RowFilterLogic::And,
            column_rules: Vec::new(),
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
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(default)]
pub struct PresetsStore {
    pub combine_presets: Vec<ConfigPreset<AppConfig>>,
    pub splitter_presets: Vec<ConfigPreset<SplitterConfig>>,
}

#[cfg(feature = "desktop")]
impl PresetsStore {
    pub fn config_path() -> PathBuf {
        resolve_config_path("presets.json")
    }

    pub fn load() -> Self {
        let path = Self::config_path();
        if path.exists() {
            if let Ok(content) = fs::read_to_string(&path) {
                if let Ok(store) = serde_json::from_str::<PresetsStore>(&content) {
                    return store;
                }
            }
        }
        PresetsStore::default()
    }

    pub fn save(&self) {
        let path = Self::config_path();
        if let Ok(json) = serde_json::to_string_pretty(self) {
            let _ = fs::write(path, json);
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

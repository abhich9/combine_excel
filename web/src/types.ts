export type ThemeMode = 'Auto' | 'Light' | 'Dark';
export type AlignmentStrategy = 'ByPosition' | 'ByHeaderName';
export type OutputFormat = 'Xlsx' | 'Csv';
export type CombineOutputLayout = 'SingleSheet' | 'SeparateTabs';
export type SeparateTabsGrouping = 'PerFileAndSheet' | 'PerFile';
export type UniqueIdMode =
  | 'AutoDistinctTokens'
  | 'FirstToken'
  | 'LastToken'
  | 'TokenIndex'
  | 'Regex';
export type BlankKeyMode = 'GroupAsBlank' | 'SkipIfAllBlank' | 'SkipIfAnyBlank';
export type RowFilterOperator =
  | 'Equals'
  | 'NotEquals'
  | 'Contains'
  | 'NotContains'
  | 'StartsWith'
  | 'EndsWith'
  | 'IsEmpty'
  | 'IsNotEmpty'
  | 'GreaterThan'
  | 'LessThan'
  | 'GreaterOrEqual'
  | 'LessOrEqual';
export type RowFilterLogic = 'And' | 'Or';
export type SplitMode = 'BySheet' | 'ByColumn';
export type ColumnSplitOutput = 'SeparateFiles' | 'SingleWorkbookSheets';

export interface RowFilterRule {
  column: string;
  operator: RowFilterOperator;
  value: string;
  case_sensitive: boolean;
}

export interface ColumnRule {
  source_name: string;
  rename_to: string;
  drop: boolean;
}

export interface ConfigPreset<T> {
  name: string;
  version: number;
  config: T;
}

export type SheetMode =
  | 'FirstOnly'
  | 'AllSheets'
  | { SpecificByName: string }
  | { SelectedSubset: string[] };

export interface AppConfig {
  output_folder: string;
  output_filename: string;
  combined_sheet_name: string;
  sheet_selector: string;
  sheet_mode: SheetMode;
  exclude_top_rows: number;
  header_row_no: number;
  alignment_strategy: AlignmentStrategy;
  warn_on_mismatched_columns: boolean;
  add_source_column: boolean;
  add_source_sheet_column: boolean;
  trim_whitespace: boolean;
  skip_empty_rows: boolean;
  deduplicate_rows: boolean;
  style_headers: boolean;
  auto_open_output: boolean;
  output_format: OutputFormat;
  output_layout: CombineOutputLayout;
  separate_tabs_grouping: SeparateTabsGrouping;
  use_unique_id_for_tab_names: boolean;
  add_index_sheet: boolean;
  add_unique_id_column: boolean;
  unique_id_column_name: string;
  unique_id_mode: UniqueIdMode;
  unique_id_token_index: number;
  unique_id_regex: string;
  exclude_bottom_rows: number;
  preview_rows_per_file: number;
  parse_csv_types: boolean;
  only_convert_columns_without_leading_zeros: boolean;
  row_filters: RowFilterRule[];
  row_filter_logic: RowFilterLogic;
  column_rules: ColumnRule[];
  theme?: ThemeMode;
}

export interface SplitterConfig {
  source_file: string;
  output_folder: string;
  output_format: OutputFormat;
  split_mode: SplitMode;
  column_split_output: ColumnSplitOutput;
  target_sheet: string;
  split_column: string;
  split_columns: string[];
  split_key_separator: string;
  exclude_top_rows: number;
  exclude_bottom_rows: number;
  header_row_no: number;
  skip_blank_split_keys: boolean;
  blank_key_mode: BlankKeyMode;
  add_index_sheet: boolean;
  preview_rows_per_group: number;
  parse_csv_types: boolean;
  only_convert_columns_without_leading_zeros: boolean;
  row_filters: RowFilterRule[];
  row_filter_logic: RowFilterLogic;
  column_rules: ColumnRule[];
  sheets_to_split: string[];
  skip_empty_rows: boolean;
  trim_whitespace: boolean;
  style_headers: boolean;
  filename_template: string;
  auto_open_output: boolean;
}

export interface SheetPreview {
  sheet_name: string;
  rows: string[][];
  total_rows: number;
  has_more?: boolean;
  total_cols?: number;
}

export interface FileIdMapping {
  filename: string;
  unique_id: string;
  suggested_tab_name: string;
  was_disambiguated: boolean;
  was_truncated: boolean;
  regex_matched: boolean;
}

export interface UniqueIdExtractionResult {
  mappings: FileIdMapping[];
  regex_error: string | null;
}

export interface OutputTabPreview {
  tab_name: string;
  headers: string[];
  rows: string[][];
  source_count: number;
  has_more: boolean;
}

export interface CombineOutputPreview {
  output_filename: string;
  output_layout: CombineOutputLayout;
  tabs: OutputTabPreview[];
  total_tabs: number;
  warnings: string[];
}

export interface SplitGroupPreview {
  group_key: string;
  output_name: string;
  row_count: number;
  sample_rows: string[][];
  was_truncated: boolean;
  was_deduplicated: boolean;
}

export interface SplitOutputPreview {
  split_mode: SplitMode;
  column_split_output: ColumnSplitOutput;
  target_sheet: string;
  headers: string[];
  groups: SplitGroupPreview[];
  total_groups: number;
  blank_row_count: number;
  warnings: string[];
}

export interface SheetInfo {
  name: string;
  row_count: number;
}

export interface WorkbookInspection {
  sheet_names: string[];
  sheets: SheetInfo[];
}

export type CombineEvent =
  | { type: 'FileStarted'; index: number; total: number; filename: string }
  | { type: 'RowProgress'; index: number; total: number; filename: string; rows_processed: number }
  | { type: 'FileCompleted'; index: number; total: number; filename: string; rows_added: number }
  | { type: 'FileFailed'; filename: string; error: string }
  | { type: 'Warning'; message: string }
  | { type: 'Cancelled' };

export type SplitEvent =
  | { type: 'Started'; total_sheets: number }
  | { type: 'SheetStarted'; index: number; total: number; sheet_name: string }
  | { type: 'RowProgress'; index: number; total: number; sheet_name: string; rows_written: number }
  | {
      type: 'SheetCompleted';
      index: number;
      total: number;
      sheet_name: string;
      rows_written: number;
      filename: string;
    }
  | { type: 'SheetFailed'; index: number; total: number; sheet_name: string; error: string }
  | { type: 'Cancelled' };

export interface CombineOutputResult {
  filename: string;
  bytes: Uint8Array;
  totalRows: number;
  failedFiles: [string, string][];
  warnings: string[];
  savedToDisk: boolean;
}

export interface SplitSheetSummary {
  filename: string;
  sheet_name: string;
  rows_written: number;
  byte_len: number;
}

export interface SplitOutputResult {
  zipFilename: string;
  zipBytes: Uint8Array;
  files: SplitSheetSummary[];
  failedSheets: [string, string][];
  savedToDisk: boolean;
}

export type WorkerRequest =
  | { id: number; action: 'init' }
  | { id: number; action: 'suggest-combine-filename'; names: string[]; outputFormat: OutputFormat }
  | {
      id: number;
      action: 'preview-unique-ids';
      names: string[];
      mode: UniqueIdMode;
      tokenIndex: number;
      regexPattern: string;
    }
  | {
      id: number;
      action: 'inspect-header-row';
      file: File;
      sheetName: string;
      headerAbsIdx: number;
      trim: boolean;
    }
  | { id: number; action: 'inspect-sheets'; file: File }
  | { id: number; action: 'inspect-workbook'; file: File }
  | {
      id: number;
      action: 'preview-sheet';
      file: File;
      sheetName: string;
      maxRows?: number;
      maxCols?: number;
      fastMode?: boolean;
    }
  | {
      id: number;
      action: 'preview-sheet-bytes';
      filename: string;
      bytes: Uint8Array;
      sheetName: string;
      maxRows?: number;
      maxCols?: number;
      fastMode?: boolean;
    }
  | {
      id: number;
      action: 'preview-combine-output';
      files: File[];
      config: AppConfig;
      rowsPerFile: number;
      maxCols: number;
    }
  | {
      id: number;
      action: 'preview-split-output';
      file: File;
      config: SplitterConfig;
      maxGroups: number;
    }
  | {
      id: number;
      action: 'combine';
      files: File[];
      config: AppConfig;
      saveHandle?: FileSystemFileHandle;
    }
  | {
      id: number;
      action: 'split';
      file: File;
      config: SplitterConfig;
      saveHandle?: FileSystemFileHandle;
    }
  | { id: number; action: 'extract-zip-entry'; zipBytes: Uint8Array; filename: string };

export type WorkerPayload = WorkerRequest extends infer U
  ? U extends WorkerRequest
    ? Omit<U, 'id'>
    : never
  : never;

export type WorkerResponse =
  | {
      id: number;
      ok: true;
      action: 'init';
      version: string;
      defaultCombine: AppConfig;
      defaultSplit: SplitterConfig;
    }
  | { id: number; ok: true; action: 'suggest-combine-filename'; filename: string }
  | { id: number; ok: true; action: 'preview-unique-ids'; result: UniqueIdExtractionResult }
  | { id: number; ok: true; action: 'inspect-header-row'; headers: string[] }
  | { id: number; ok: true; action: 'inspect-sheets'; sheetNames: string[] }
  | { id: number; ok: true; action: 'inspect-workbook'; inspection: WorkbookInspection }
  | { id: number; ok: true; action: 'preview-sheet'; preview: SheetPreview }
  | { id: number; ok: true; action: 'preview-combine-output'; preview: CombineOutputPreview }
  | { id: number; ok: true; action: 'preview-split-output'; preview: SplitOutputPreview }
  | { id: number; ok: true; action: 'progress'; event: CombineEvent | SplitEvent }
  | { id: number; ok: true; action: 'combine'; result: CombineOutputResult }
  | { id: number; ok: true; action: 'split'; result: SplitOutputResult }
  | { id: number; ok: true; action: 'extract-zip-entry'; filename: string; bytes: Uint8Array }
  | { id: number; ok: false; error: string };

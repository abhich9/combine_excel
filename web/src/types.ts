export type ThemeMode = 'Auto' | 'Light' | 'Dark';
export type AlignmentStrategy = 'ByPosition' | 'ByHeaderName';
export type OutputFormat = 'Xlsx' | 'Csv';
export type SplitMode = 'BySheet' | 'ByColumn';
export type ColumnSplitOutput = 'SeparateFiles' | 'SingleWorkbookSheets';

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
  exclude_top_rows: number;
  header_row_no: number;
  skip_blank_split_keys: boolean;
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
  | { id: number; action: 'inspect-sheets'; file: File }
  | { id: number; action: 'inspect-workbook'; file: File }
  | { id: number; action: 'preview-sheet'; file: File; sheetName: string; maxRows?: number }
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
  | { id: number; ok: true; action: 'inspect-sheets'; sheetNames: string[] }
  | { id: number; ok: true; action: 'inspect-workbook'; inspection: WorkbookInspection }
  | { id: number; ok: true; action: 'preview-sheet'; preview: SheetPreview }
  | { id: number; ok: true; action: 'progress'; event: CombineEvent | SplitEvent }
  | { id: number; ok: true; action: 'combine'; result: CombineOutputResult }
  | { id: number; ok: true; action: 'split'; result: SplitOutputResult }
  | { id: number; ok: true; action: 'extract-zip-entry'; filename: string; bytes: Uint8Array }
  | { id: number; ok: false; error: string };

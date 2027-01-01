import '@fontsource/geist/400.css';
import '@fontsource/geist/500.css';
import '@fontsource/geist/600.css';
import '@fontsource/geist-mono/400.css';
import '@fontsource/geist-mono/500.css';
import './tokens.css';
import './styles.css';

import { icons } from './icons';
import type {
  AlignmentStrategy,
  AppConfig,
  BlankKeyMode,
  ColumnRule,
  ColumnSplitOutput,
  CombineEvent,
  CombineOutputLayout,
  CombineOutputPreview,
  CombineOutputResult,
  ConfigPreset,
  OutputFormat,
  RowFilterLogic,
  RowFilterOperator,
  RowFilterRule,
  SeparateTabsGrouping,
  SheetInfo,
  SheetPreview,
  SplitEvent,
  SplitMode,
  SplitOutputPreview,
  SplitOutputResult,
  SplitterConfig,
  UniqueIdMode,
  WorkerPayload,
  WorkerResponse,
} from './types';

type TabId = 'combiner' | 'splitter' | 'desktop';

interface QueuedFile {
  key: string;
  file: File;
  displayName: string;
  sizeStr: string;
  sheetNames: string[];
  headers: string[];
  inspected: boolean;
}

class CancelledError extends Error {
  constructor() {
    super('Operation cancelled by user.');
  }
}

const MAX_LOG_LINES = 500;
const STORAGE_COMBINE_KEY = 'excel_combine_app_config_v2';
const STORAGE_SPLIT_KEY = 'excel_combine_splitter_config_v1';
const STORAGE_THEME_KEY = 'excel_combine_theme_v1';
const STORAGE_COMBINE_PRESETS_KEY = 'excel_combine_presets_v1';
const STORAGE_SPLIT_PRESETS_KEY = 'excel_combine_split_presets_v1';
const SUPPORTED_EXT_RE = /\.(xlsx|xls|xlsm|xlsb|csv|tsv)$/i;

type ThemeChoice = 'auto' | 'light' | 'dark';

function loadThemeChoice(): ThemeChoice {
  try {
    const val = localStorage.getItem(STORAGE_THEME_KEY);
    if (val === 'auto' || val === 'light' || val === 'dark') return val;
  } catch {
    // Ignore storage errors
  }
  return 'auto';
}

function applyThemeChoice(choice: ThemeChoice, persist = true): void {
  document.documentElement.dataset.theme = choice;
  document.querySelectorAll<HTMLButtonElement>('[data-theme-choice]').forEach((btn) => {
    const active = btn.dataset.themeChoice === choice;
    btn.classList.toggle('is-active', active);
    btn.setAttribute('aria-pressed', active ? 'true' : 'false');
  });
  if (persist) {
    try {
      localStorage.setItem(STORAGE_THEME_KEY, choice);
    } catch {
      // Ignore storage errors
    }
  }
}

// --- Worker Client (supports clean termination on Stop/Cancel) ---
class WasmWorkerClient {
  private worker: Worker | null = null;
  private nextId = 1;
  private pending = new Map<
    number,
    {
      resolve: (res: WorkerResponse) => void;
      reject: (err: Error) => void;
      onProgress?: (ev: CombineEvent | SplitEvent) => void;
    }
  >();

  private ensureWorker(): Worker {
    if (this.worker) return this.worker;
    const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
    worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
      const msg = e.data;
      const entry = this.pending.get(msg.id);
      if (!entry) return;

      if (!msg.ok) {
        this.pending.delete(msg.id);
        entry.reject(new Error(msg.error));
        return;
      }

      if (msg.action === 'progress') {
        entry.onProgress?.(msg.event);
        return;
      }

      this.pending.delete(msg.id);
      entry.resolve(msg);
    };

    worker.onerror = (err) => {
      const failure = new Error(err.message || 'Worker execution failed');
      for (const [, entry] of this.pending) {
        entry.reject(failure);
      }
      this.pending.clear();
      this.worker?.terminate();
      this.worker = null;
    };

    this.worker = worker;
    return worker;
  }

  request(
    payload: WorkerPayload,
    onProgress?: (ev: CombineEvent | SplitEvent) => void,
  ): Promise<WorkerResponse> {
    const worker = this.ensureWorker();
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject, onProgress });
      worker.postMessage({ ...payload, id });
    });
  }

  cancelAllAndReset(): void {
    if (this.worker) {
      this.worker.terminate();
      this.worker = null;
    }
    const err = new CancelledError();
    for (const [, entry] of this.pending) {
      entry.reject(err);
    }
    this.pending.clear();
  }
}

const workerClient = new WasmWorkerClient();

// --- Formatting & Utility Helpers ---
function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing DOM element #${id}`);
  return el as T;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes}\u00A0B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)}\u00A0KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)}\u00A0MB`;
}

function formatDurationMs(ms: number): string {
  const totalSecs = Math.floor(ms / 1000);
  if (totalSecs < 60) {
    return `${(ms / 1000).toFixed(1)}s`;
  }
  if (totalSecs < 3600) {
    const mins = Math.floor(totalSecs / 60);
    const secs = totalSecs % 60;
    return `${mins}m ${String(secs).padStart(2, '0')}s`;
  }
  const hrs = Math.floor(totalSecs / 3600);
  const mins = Math.floor((totalSecs % 3600) / 60);
  const secs = totalSecs % 60;
  return `${hrs}h ${String(mins).padStart(2, '0')}m ${String(secs).padStart(2, '0')}s`;
}

function mimeForFilename(filename: string): string {
  const lower = filename.toLowerCase();
  if (lower.endsWith('.csv')) return 'text/csv;charset=utf-8';
  if (lower.endsWith('.zip')) return 'application/zip';
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

const hasSavePicker =
  typeof window !== 'undefined' &&
  typeof (window as Window & { showSaveFilePicker?: unknown }).showSaveFilePicker === 'function';

async function pickSaveHandle(
  suggestedName: string,
  description: string,
  mime: string,
  ext: string,
): Promise<FileSystemFileHandle | null> {
  const picker = (
    window as Window & {
      showSaveFilePicker?: (opts: {
        suggestedName: string;
        types: { description: string; accept: Record<string, string[]> }[];
      }) => Promise<FileSystemFileHandle>;
    }
  ).showSaveFilePicker;
  if (!picker) return null;
  try {
    return await picker({
      suggestedName,
      types: [{ description, accept: { [mime]: [ext] } }],
    });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return null;
    }
    throw err;
  }
}

function resolveSuggestedCombineName(): string {
  const raw = combineConfig.output_filename.trim() || 'Combined_Output';
  const ext = combineConfig.output_format === 'Csv' ? '.csv' : '.xlsx';
  const now = new Date();
  const dateStr = now.toISOString().slice(0, 10);
  const dtStr = `${dateStr}_${now.toTimeString().slice(0, 8).replace(/:/g, '-')}`;
  const replaced = raw.replace(/\{date\}/g, dateStr).replace(/\{datetime\}/g, dtStr);
  return replaced.toLowerCase().endsWith(ext) ? replaced : `${replaced}${ext}`;
}

function resolveSuggestedSplitZipName(): string {
  const stem = splitSourceFile?.name.replace(/\.[^.]+$/, '') || 'Workbook';
  return `${stem}_split.zip`;
}

function clampInt(val: string, min: number, max: number, fallback: number): number {
  const parsed = Number.parseInt(val, 10);
  if (Number.isNaN(parsed)) return fallback;
  return Math.min(max, Math.max(min, parsed));
}

// Recursive Drag & Drop traversal (handles both individual files and dropped folders)
async function collectDroppedFiles(dt: DataTransfer): Promise<File[]> {
  const collected: File[] = [];
  const items = dt.items ? Array.from(dt.items) : [];
  const entries = items
    .map((item) => {
      const fn = (item as DataTransferItem & { webkitGetAsEntry?: () => FileSystemEntry | null })
        .webkitGetAsEntry;
      return typeof fn === 'function' ? fn.call(item) : null;
    })
    .filter((e): e is FileSystemEntry => e !== null);

  if (entries.length === 0) {
    return Array.from(dt.files);
  }

  async function walkEntry(entry: FileSystemEntry): Promise<void> {
    if (entry.isFile) {
      const fileEntry = entry as FileSystemFileEntry;
      const file = await new Promise<File | null>((resolve) => {
        fileEntry.file(
          (f) => resolve(f),
          () => resolve(null),
        );
      });
      if (file) collected.push(file);
    } else if (entry.isDirectory) {
      const dirEntry = entry as FileSystemDirectoryEntry;
      const reader = dirEntry.createReader();
      while (true) {
        const batch = await new Promise<FileSystemEntry[]>((resolve) => {
          reader.readEntries(
            (list) => resolve(list),
            () => resolve([]),
          );
        });
        if (batch.length === 0) break;
        for (const child of batch) {
          await walkEntry(child);
        }
      }
    }
  }

  for (const entry of entries) {
    await walkEntry(entry);
  }
  return collected;
}

function injectIcons(): void {
  document.querySelectorAll<HTMLElement>('[data-icon]').forEach((el) => {
    const key = el.dataset.icon as keyof typeof icons | undefined;
    if (key && icons[key]) {
      el.innerHTML = icons[key];
    }
  });
}

// --- Application State ---
const fallbackCombineConfig: AppConfig = {
  output_folder: '',
  output_filename: 'Combined_Output.xlsx',
  combined_sheet_name: 'Combined',
  sheet_selector: '',
  sheet_mode: 'FirstOnly',
  exclude_top_rows: 0,
  header_row_no: 1,
  alignment_strategy: 'ByPosition',
  warn_on_mismatched_columns: true,
  add_source_column: false,
  add_source_sheet_column: false,
  trim_whitespace: true,
  skip_empty_rows: true,
  deduplicate_rows: false,
  style_headers: true,
  auto_open_output: true,
  output_format: 'Xlsx',
  output_layout: 'SingleSheet',
  separate_tabs_grouping: 'PerFileAndSheet',
  use_unique_id_for_tab_names: true,
  add_index_sheet: false,
  add_unique_id_column: false,
  unique_id_column_name: 'File_ID',
  unique_id_mode: 'AutoDistinctTokens',
  unique_id_token_index: 1,
  unique_id_regex: '',
  exclude_bottom_rows: 0,
  preview_rows_per_file: 5,
  parse_csv_types: false,
  only_convert_columns_without_leading_zeros: true,
  row_filters: [],
  row_filter_logic: 'And',
  column_rules: [],
};

const fallbackSplitterConfig: SplitterConfig = {
  source_file: '',
  output_folder: '',
  output_format: 'Xlsx',
  split_mode: 'BySheet',
  column_split_output: 'SeparateFiles',
  target_sheet: '',
  split_column: 'A',
  split_columns: [],
  split_key_separator: ' - ',
  exclude_top_rows: 0,
  exclude_bottom_rows: 0,
  header_row_no: 1,
  skip_blank_split_keys: false,
  blank_key_mode: 'GroupAsBlank',
  add_index_sheet: false,
  preview_rows_per_group: 5,
  parse_csv_types: false,
  only_convert_columns_without_leading_zeros: true,
  row_filters: [],
  row_filter_logic: 'And',
  column_rules: [],
  sheets_to_split: [],
  skip_empty_rows: true,
  trim_whitespace: true,
  style_headers: true,
  filename_template: '{sheet_name}',
  auto_open_output: true,
};

let defaultCombineConfig: AppConfig = structuredClone(fallbackCombineConfig);
let defaultSplitterConfig: SplitterConfig = structuredClone(fallbackSplitterConfig);
let combineConfig: AppConfig = loadSavedConfig(STORAGE_COMBINE_KEY, defaultCombineConfig);
let splitterConfig: SplitterConfig = loadSavedConfig(STORAGE_SPLIT_KEY, defaultSplitterConfig);

// Combiner runtime state
const queuedFiles: QueuedFile[] = [];
const queuedKeys = new Set<string>();
let selectedFileIdx: number | null = null;
const selectedSheetsSet = new Set<string>(
  typeof combineConfig.sheet_mode === 'object' && 'SelectedSubset' in combineConfig.sheet_mode
    ? combineConfig.sheet_mode.SelectedSubset
    : [],
);
let allUniqueSheets: string[] = [];
let scanningCount = 0;
let isCombining = false;
let combineProgressRatio = 0;
let combineStartTime: number | null = null;
let combineTimerHandle: number | null = null;
let combineLogs: string[] = [];
let combineWarnings: string[] = [];
let combineOutputBlob: Blob | null = null;
let combineOutputFilename = '';
let outputFilenameIsCustom = false;
let suggestFilenameSeq = 0;

// Preview LRU cache (last 5 file/sheet previews for instant ArrowUp/ArrowDown cycling)
const previewCache = new Map<string, SheetPreview>();
const MAX_PREVIEW_CACHE = 5;
function putPreviewCache(key: string, val: SheetPreview): void {
  if (previewCache.has(key)) previewCache.delete(key);
  previewCache.set(key, val);
  while (previewCache.size > MAX_PREVIEW_CACHE) {
    const firstKey = previewCache.keys().next().value;
    if (firstKey !== undefined) previewCache.delete(firstKey);
  }
}

// Output preview runtime state
let combineOutputPreview: CombineOutputPreview | null = null;
let combinePreviewActiveTab = 0;
let combinePreviewSeq = 0;
let combinePreviewTimer: number | null = null;

let splitOutputPreview: SplitOutputPreview | null = null;
let splitPreviewActiveTab = 0;
let splitPreviewSeq = 0;
let splitPreviewTimer: number | null = null;

// Drag-to-reorder state (E4 — mouse drag only, zero keyboard Move Up/Down)
let dragSourceIdx: number | null = null;

// Active modal preview state
type PreviewModalState =
  | {
      kind: 'combine-file';
      fileIdx: number;
      sheetName: string;
      maxRows: number;
      preview: SheetPreview | null;
      lastFocus: HTMLElement | null;
    }
  | {
      kind: 'combine-output';
      tabIdx: number;
      lastFocus: HTMLElement | null;
    }
  | {
      kind: 'split-source';
      sheetName: string;
      maxRows: number;
      preview: SheetPreview | null;
      lastFocus: HTMLElement | null;
    }
  | {
      kind: 'split-generated';
      filename: string;
      bytes: Uint8Array;
      sheetNames: string[];
      sheetName: string;
      maxRows: number;
      preview: SheetPreview | null;
      lastFocus: HTMLElement | null;
    }
  | {
      kind: 'split-output';
      tabIdx: number;
      lastFocus: HTMLElement | null;
    };

let activeModal: PreviewModalState | null = null;
let activeModalSeq = 0;
let activeRulesScope: 'combine' | 'split' = 'combine';
let draftFilters: RowFilterRule[] = [];
let draftColumnRules: ColumnRule[] = [];

function isDefaultCombineFilename(name: string): boolean {
  const trimmed = name.trim().toLowerCase();
  return (
    trimmed.length === 0 ||
    trimmed === 'combined_output' ||
    trimmed === 'combined_output.xlsx' ||
    trimmed === 'combined_output.csv'
  );
}

async function refreshSuggestedCombineFilename(): Promise<void> {
  if (outputFilenameIsCustom) return;
  const seq = ++suggestFilenameSeq;
  const names = queuedFiles.map((f) => f.displayName);
  const outputFormat = combineConfig.output_format;
  try {
    const res = await workerClient.request({
      action: 'suggest-combine-filename',
      names,
      outputFormat,
    });
    if (
      seq !== suggestFilenameSeq ||
      outputFilenameIsCustom ||
      !res.ok ||
      res.action !== 'suggest-combine-filename'
    ) {
      return;
    }
    combineConfig.output_filename = res.filename;
    byId<HTMLInputElement>('cfg-output-filename').value = res.filename;
  } catch {
    // Fallback silently if WASM worker is not ready yet
  }
}

// Splitter runtime state
let splitSourceFile: File | null = null;
let splitDetectedSheets: SheetInfo[] = [];
const splitSelectedSheets = new Set<string>();
let splitPreview: SheetPreview | null = null;
let isSplitting = false;
let splitProgressRatio = 0;
let splitStartTime: number | null = null;
let splitTimerHandle: number | null = null;
let splitLogs: string[] = [];
let splitZipBlob: Blob | null = null;
let splitZipFilename = '';

function loadSavedConfig<T extends object>(storageKey: string, defaults: T): T {
  try {
    const raw = localStorage.getItem(storageKey);
    if (!raw) return structuredClone(defaults);
    const parsed = JSON.parse(raw) as Partial<T>;
    return { ...structuredClone(defaults), ...parsed };
  } catch {
    return structuredClone(defaults);
  }
}

function saveCombineConfig(): void {
  try {
    const defaultName =
      combineConfig.output_format === 'Csv' ? 'Combined_Output.csv' : 'Combined_Output.xlsx';
    const toSave = outputFilenameIsCustom
      ? combineConfig
      : { ...combineConfig, output_filename: defaultName };
    localStorage.setItem(STORAGE_COMBINE_KEY, JSON.stringify(toSave));
  } catch {
    // Ignore storage quota errors
  }
}

function saveSplitterConfig(): void {
  try {
    localStorage.setItem(STORAGE_SPLIT_KEY, JSON.stringify(splitterConfig));
  } catch {
    // Ignore storage quota errors
  }
}

function revokeCombineOutput(): void {
  combineOutputBlob = null;
  combineOutputFilename = '';
  byId('combine-output-banner').hidden = true;
}

function revokeSplitOutputs(): void {
  splitZipBlob = null;
  splitZipFilename = '';
  byId('split-output-banner').hidden = true;
  byId('split-results-list').innerHTML = '';
}

// --- Tab Navigation (synced with URL hash) ---
function switchTab(tab: TabId, pushHash = true): void {
  const tabs: TabId[] = ['combiner', 'splitter', 'desktop'];
  for (const t of tabs) {
    const btn = byId<HTMLButtonElement>(`tab-btn-${t}`);
    const panel = byId<HTMLElement>(`panel-${t}`);
    const isSelected = t === tab;
    btn.classList.toggle('is-active', isSelected);
    btn.setAttribute('aria-selected', String(isSelected));
    panel.hidden = !isSelected;
  }
  if (pushHash && window.location.hash !== `#${tab}`) {
    history.replaceState(null, '', `#${tab}`);
  }
}

function readTabFromHash(): TabId {
  const h = window.location.hash.replace('#', '').toLowerCase();
  if (h === 'splitter' || h === 'desktop' || h === 'combiner') {
    return h;
  }
  return 'combiner';
}

// --- Combiner UI Rendering & Logic ---
function pushCombineLog(line: string): void {
  if (combineLogs.length >= MAX_LOG_LINES) {
    combineLogs.shift();
  }
  combineLogs.push(line);
  renderCombineLogs();
}

function renderCombineLogs(): void {
  const box = byId('combine-log-box');
  const clearBtn = byId<HTMLButtonElement>('btn-clear-combine-log');
  if (combineLogs.length === 0) {
    box.hidden = true;
    clearBtn.hidden = true;
    box.textContent = '';
    return;
  }
  box.hidden = false;
  clearBtn.hidden = false;
  box.textContent = combineLogs.join('\n');
  box.scrollTop = box.scrollHeight;
}

function renderCombineWarnings(): void {
  const banner = byId('combine-warn-banner');
  const title = byId('combine-warn-title');
  const list = byId('combine-warn-list');
  if (combineWarnings.length === 0) {
    banner.hidden = true;
    list.innerHTML = '';
    return;
  }
  banner.hidden = false;
  title.textContent = `${combineWarnings.length} Column Mismatch Warning${combineWarnings.length === 1 ? '' : 's'}`;
  list.innerHTML = '';
  for (const w of combineWarnings.slice(0, 3)) {
    const li = document.createElement('li');
    li.textContent = w;
    list.appendChild(li);
  }
  if (combineWarnings.length > 3) {
    const li = document.createElement('li');
    li.textContent = `And ${combineWarnings.length - 3} more warnings in Activity Log.`;
    list.appendChild(li);
  }
}

function setCombineError(msg: string | null): void {
  const banner = byId('combine-error-banner');
  const text = byId('combine-error-text');
  if (!msg) {
    banner.hidden = true;
    text.textContent = '';
  } else {
    banner.hidden = false;
    text.textContent = msg;
  }
}

function updateCombineProgressUI(ratio: number): void {
  combineProgressRatio = Math.max(0, Math.min(1, ratio));
  const pct = Math.round(combineProgressRatio * 100);
  byId('combine-progress-fill').style.transform = `scaleX(${combineProgressRatio})`;
  byId('combine-progress-track').setAttribute('aria-valuenow', String(pct));
  byId('combine-progress-pct').textContent = `${pct}%`;
}

function updateCombineTimingUI(doneElapsedMs?: number): void {
  const badge = byId('combine-timing');
  const text = byId('combine-timing-text');

  if (isCombining && combineStartTime !== null) {
    const elapsedMs = performance.now() - combineStartTime;
    let remainingStr = 'calculating…';
    if (combineProgressRatio > 0.01 && combineProgressRatio < 1.0) {
      const remMs = (elapsedMs * (1 - combineProgressRatio)) / combineProgressRatio;
      remainingStr = `~${formatDurationMs(remMs)}`;
    }
    badge.hidden = false;
    badge.classList.remove('is-done');
    text.textContent = `Elapsed: ${formatDurationMs(elapsedMs)} · Remaining: ${remainingStr}`;
  } else if (doneElapsedMs !== undefined) {
    badge.hidden = false;
    badge.classList.add('is-done');
    text.textContent = `Time taken: ${formatDurationMs(doneElapsedMs)}`;
  } else {
    badge.hidden = true;
    badge.classList.remove('is-done');
  }
}

function refreshSheetInventory(): void {
  const unique: string[] = [];
  for (const entry of queuedFiles) {
    for (const s of entry.sheetNames) {
      if (!unique.includes(s)) {
        unique.push(s);
      }
    }
  }
  allUniqueSheets = unique;
  renderCombineSheetCheckboxes();
}

function renderCombineSheetCheckboxes(): void {
  const container = byId('combine-sheet-checkboxes');
  container.innerHTML = '';
  if (allUniqueSheets.length === 0) {
    const hint = document.createElement('span');
    hint.className = 'field-hint';
    hint.textContent = 'Add Excel files on the left to discover sheet names.';
    container.appendChild(hint);
    return;
  }

  for (const sheet of allUniqueSheets) {
    const label = document.createElement('label');
    label.className = 'check-item';
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.checked = selectedSheetsSet.has(sheet);
    input.disabled = isCombining;
    input.addEventListener('change', () => {
      if (input.checked) {
        selectedSheetsSet.add(sheet);
      } else {
        selectedSheetsSet.delete(sheet);
      }
      combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
      saveCombineConfig();
    });
    const span = document.createElement('span');
    span.textContent = sheet;
    label.append(input, span);
    container.appendChild(label);
  }
}

function renderCombineQueue(): void {
  const countEl = byId('combine-file-count');
  const emptyEl = byId('combine-queue-empty');
  const listEl = byId('combine-file-list');
  const clearBtn = byId<HTMLButtonElement>('btn-clear-files');
  const runBtn = byId<HTMLButtonElement>('btn-run-combine');
  const uidPreviewBtn = byId<HTMLButtonElement>('btn-preview-unique-ids');

  countEl.textContent = `${queuedFiles.length} selected`;
  byId('combine-scan-status').hidden = scanningCount === 0;
  uidPreviewBtn.disabled = queuedFiles.length === 0;

  // Baseline headers for E3 mismatch badge
  const baseHeaders = queuedFiles.find((f) => f.headers.length > 0)?.headers ?? [];
  const baseSet = new Set(baseHeaders.map((h) => h.toLowerCase()));

  if (queuedFiles.length === 0) {
    emptyEl.hidden = false;
    listEl.hidden = true;
    listEl.innerHTML = '';
    selectedFileIdx = null;
  } else {
    emptyEl.hidden = true;
    listEl.hidden = false;
    listEl.innerHTML = '';

    queuedFiles.forEach((entry, idx) => {
      const li = document.createElement('li');
      li.className = 'queue-item';
      li.draggable = !isCombining;
      if (selectedFileIdx === idx) {
        li.classList.add('is-selected');
      }
      li.tabIndex = 0;
      li.addEventListener('click', () => {
        selectedFileIdx = idx;
        renderCombineQueue();
      });
      // Quick preview with Space (NO keyboard Move Up/Down!)
      li.addEventListener('keydown', (e) => {
        if (e.key === ' ') {
          e.preventDefault();
          selectedFileIdx = idx;
          void openCombineFilePreviewModal(idx, li);
        }
      });

      // Mouse Drag-to-Reorder (E4)
      li.addEventListener('dragstart', (e) => {
        if (isCombining) {
          e.preventDefault();
          return;
        }
        dragSourceIdx = idx;
        li.classList.add('is-dragging');
        e.dataTransfer?.setData('text/plain', String(idx));
        if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
      });
      li.addEventListener('dragend', () => {
        dragSourceIdx = null;
        li.classList.remove('is-dragging');
        listEl
          .querySelectorAll('.drag-over-top, .drag-over-bottom')
          .forEach((el) => el.classList.remove('drag-over-top', 'drag-over-bottom'));
      });
      li.addEventListener('dragover', (e) => {
        if (dragSourceIdx === null || dragSourceIdx === idx) return;
        e.preventDefault();
        const rect = li.getBoundingClientRect();
        const isTop = e.clientY < rect.top + rect.height / 2;
        li.classList.toggle('drag-over-top', isTop);
        li.classList.toggle('drag-over-bottom', !isTop);
      });
      li.addEventListener('dragleave', () => {
        li.classList.remove('drag-over-top', 'drag-over-bottom');
      });
      li.addEventListener('drop', (e) => {
        e.preventDefault();
        li.classList.remove('drag-over-top', 'drag-over-bottom');
        if (dragSourceIdx === null || dragSourceIdx === idx) return;
        const rect = li.getBoundingClientRect();
        const insertBefore = e.clientY < rect.top + rect.height / 2;
        const [moved] = queuedFiles.splice(dragSourceIdx, 1);
        let targetIdx = idx;
        if (dragSourceIdx < idx) targetIdx -= 1;
        if (!insertBefore) targetIdx += 1;
        targetIdx = Math.max(0, Math.min(queuedFiles.length, targetIdx));
        queuedFiles.splice(targetIdx, 0, moved);
        selectedFileIdx = targetIdx;
        dragSourceIdx = null;
        renderCombineQueue();
        void refreshSuggestedCombineFilename();
        scheduleCombineOutputPreview();
      });

      const main = document.createElement('div');
      main.className = 'queue-item-main';

      const gripSpan = document.createElement('span');
      gripSpan.className = 'queue-drag-handle';
      gripSpan.title = 'Drag to reorder';
      gripSpan.innerHTML = icons.grip;

      const idxSpan = document.createElement('span');
      idxSpan.className = 'queue-index';
      idxSpan.textContent = `${idx + 1}.`;

      const nameBtn = document.createElement('button');
      nameBtn.type = 'button';
      nameBtn.className = 'queue-name-btn';
      nameBtn.textContent = entry.displayName;
      nameBtn.title = `Click to preview ${entry.displayName}`;
      nameBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        selectedFileIdx = idx;
        void openCombineFilePreviewModal(idx, nameBtn);
      });

      main.append(gripSpan, idxSpan, nameBtn);

      const meta = document.createElement('div');
      meta.className = 'queue-meta';

      // E3: Header Mismatch Badge
      if (idx > 0 && baseSet.size > 0 && entry.headers.length > 0) {
        const thisSet = new Set(entry.headers.map((h) => h.toLowerCase()));
        const missing = baseHeaders.filter((h) => !thisSet.has(h.toLowerCase()));
        const added = entry.headers.filter((h) => !baseSet.has(h.toLowerCase()));
        if (missing.length > 0 || added.length > 0) {
          const badge = document.createElement('span');
          badge.className = 'mismatch-badge';
          badge.innerHTML = `${icons.warning}<span>+${added.length}/-${missing.length}</span>`;
          const parts: string[] = [];
          if (added.length > 0) parts.push(`New: ${added.join(', ')}`);
          if (missing.length > 0) parts.push(`Missing: ${missing.join(', ')}`);
          badge.title = parts.join(' | ');
          meta.append(badge);
        }
      }

      const sheetsSpan = document.createElement('span');
      sheetsSpan.className = 'meta-mono';
      if (!entry.inspected) {
        sheetsSpan.textContent = 'inspecting…';
      } else if (entry.sheetNames.length === 0) {
        sheetsSpan.textContent = 'unreadable';
      } else if (entry.sheetNames.length <= 2) {
        sheetsSpan.textContent = entry.sheetNames.join(', ');
      } else {
        sheetsSpan.textContent = `${entry.sheetNames.length} sheets`;
      }

      const sizeSpan = document.createElement('span');
      sizeSpan.className = 'meta-mono';
      sizeSpan.textContent = entry.sizeStr;

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'icon-btn';
      removeBtn.disabled = isCombining;
      removeBtn.setAttribute('aria-label', `Remove ${entry.displayName}`);
      removeBtn.innerHTML = icons.close;
      removeBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (isCombining) return;
        const [removed] = queuedFiles.splice(idx, 1);
        if (removed) {
          queuedKeys.delete(removed.key);
          for (const ck of Array.from(previewCache.keys())) {
            if (ck.startsWith(`${removed.key}::`)) previewCache.delete(ck);
          }
        }
        if (selectedFileIdx === idx) {
          selectedFileIdx = null;
        } else if (selectedFileIdx !== null && selectedFileIdx > idx) {
          selectedFileIdx -= 1;
        }
        refreshSheetInventory();
        renderCombineQueue();
        void refreshSuggestedCombineFilename();
        scheduleCombineOutputPreview();
      });

      meta.append(sheetsSpan, sizeSpan, removeBtn);
      li.append(main, meta);
      listEl.appendChild(li);
    });
  }

  clearBtn.disabled = isCombining || queuedFiles.length === 0;
  runBtn.disabled = isCombining || queuedFiles.length === 0;
  const saveBtn = byId<HTMLButtonElement>('btn-run-combine-save');
  saveBtn.hidden = !hasSavePicker;
  saveBtn.disabled = isCombining || queuedFiles.length === 0;
}

async function inspectEntryHeader(entry: QueuedFile): Promise<void> {
  const sheetName = entry.sheetNames[0] ?? '';
  const headerAbsIdx =
    Math.max(0, combineConfig.exclude_top_rows) +
    Math.max(0, combineConfig.header_row_no - 1);
  try {
    const res = await workerClient.request({
      action: 'inspect-header-row',
      file: entry.file,
      sheetName,
      headerAbsIdx,
      trim: combineConfig.trim_whitespace,
    });
    if (res.ok && res.action === 'inspect-header-row') {
      entry.headers = res.headers;
    }
  } catch {
    entry.headers = [];
  }
}

async function reinspectAllCombineHeaders(): Promise<void> {
  for (const entry of queuedFiles) {
    await inspectEntryHeader(entry);
  }
  renderCombineQueue();
}

async function addCombineFiles(files: File[]): Promise<void> {
  const newEntries: QueuedFile[] = [];
  for (const file of files) {
    if (!SUPPORTED_EXT_RE.test(file.name)) continue;
    const key = `${file.name}::${file.size}::${file.lastModified}`;
    if (queuedKeys.has(key)) continue;
    queuedKeys.add(key);

    const entry: QueuedFile = {
      key,
      file,
      displayName: file.name,
      sizeStr: formatBytes(file.size),
      sheetNames: [],
      headers: [],
      inspected: false,
    };
    queuedFiles.push(entry);
    newEntries.push(entry);
  }

  if (newEntries.length === 0) return;

  setCombineError(null);
  scanningCount += newEntries.length;
  renderCombineQueue();
  void refreshSuggestedCombineFilename();

  for (const entry of newEntries) {
    try {
      const res = await workerClient.request({ action: 'inspect-sheets', file: entry.file });
      if (res.ok && res.action === 'inspect-sheets') {
        entry.sheetNames = res.sheetNames;
      }
      await inspectEntryHeader(entry);
    } catch {
      entry.sheetNames = [];
      entry.headers = [];
    } finally {
      entry.inspected = true;
      scanningCount = Math.max(0, scanningCount - 1);
      refreshSheetInventory();
      renderCombineQueue();
    }
  }
  scheduleCombineOutputPreview();
}

function syncCombineFormFromConfig(): void {
  byId<HTMLInputElement>('cfg-output-filename').value = combineConfig.output_filename;
  byId<HTMLInputElement>('cfg-combined-sheet-name').value = combineConfig.combined_sheet_name;
  byId<HTMLInputElement>('cfg-sheet-selector').value = combineConfig.sheet_selector;
  byId<HTMLInputElement>('cfg-exclude-top-rows').value = String(combineConfig.exclude_top_rows);
  byId<HTMLInputElement>('cfg-exclude-bottom-rows').value = String(
    combineConfig.exclude_bottom_rows ?? 0,
  );
  byId<HTMLInputElement>('cfg-header-row-no').value = String(combineConfig.header_row_no);
  byId<HTMLInputElement>('cfg-preview-rows-per-file').value = String(
    combineConfig.preview_rows_per_file ?? 5,
  );

  document.querySelectorAll<HTMLInputElement>('input[name="combine-format"]').forEach((r) => {
    r.checked = r.value === combineConfig.output_format;
  });

  document.querySelectorAll<HTMLInputElement>('input[name="output-layout"]').forEach((r) => {
    r.checked = r.value === (combineConfig.output_layout ?? 'SingleSheet');
  });

  document.querySelectorAll<HTMLInputElement>('input[name="sep-tabs-grouping"]').forEach((r) => {
    r.checked = r.value === (combineConfig.separate_tabs_grouping ?? 'PerFileAndSheet');
  });

  byId<HTMLInputElement>('cfg-use-uid-tabs').checked =
    combineConfig.use_unique_id_for_tab_names ?? true;
  byId<HTMLInputElement>('cfg-combine-index-sheet').checked =
    combineConfig.add_index_sheet ?? false;
  byId<HTMLInputElement>('cfg-add-unique-id').checked =
    combineConfig.add_unique_id_column ?? false;
  byId<HTMLInputElement>('cfg-uid-column-name').value =
    combineConfig.unique_id_column_name ?? 'File_ID';
  byId<HTMLSelectElement>('cfg-uid-mode').value =
    combineConfig.unique_id_mode ?? 'AutoDistinctTokens';
  byId<HTMLInputElement>('cfg-uid-token-index').value = String(
    combineConfig.unique_id_token_index ?? 1,
  );
  byId<HTMLInputElement>('cfg-uid-regex').value = combineConfig.unique_id_regex ?? '';

  const modeVal =
    typeof combineConfig.sheet_mode === 'string'
      ? combineConfig.sheet_mode
      : 'SelectedSubset' in combineConfig.sheet_mode
        ? 'SelectedSubset'
        : 'FirstOnly';

  document.querySelectorAll<HTMLInputElement>('input[name="sheet-mode"]').forEach((r) => {
    r.checked = r.value === modeVal;
  });

  document.querySelectorAll<HTMLInputElement>('input[name="alignment"]').forEach((r) => {
    r.checked = r.value === combineConfig.alignment_strategy;
  });

  byId<HTMLInputElement>('cfg-add-source-file').checked = combineConfig.add_source_column;
  byId<HTMLInputElement>('cfg-add-source-sheet').checked = combineConfig.add_source_sheet_column;
  byId<HTMLInputElement>('cfg-trim-whitespace').checked = combineConfig.trim_whitespace;
  byId<HTMLInputElement>('cfg-skip-empty-rows').checked = combineConfig.skip_empty_rows;
  byId<HTMLInputElement>('cfg-deduplicate-rows').checked = combineConfig.deduplicate_rows;
  byId<HTMLInputElement>('cfg-style-headers').checked = combineConfig.style_headers;
  byId<HTMLInputElement>('cfg-warn-mismatch').checked = combineConfig.warn_on_mismatched_columns;
  byId<HTMLInputElement>('cfg-auto-download-combine').checked = combineConfig.auto_open_output;
  byId<HTMLInputElement>('cfg-parse-csv-types').checked = combineConfig.parse_csv_types ?? false;
  byId<HTMLInputElement>('cfg-only-no-leading-zeros').checked =
    combineConfig.only_convert_columns_without_leading_zeros ?? true;

  updateCombineConditionalFields();
  updateRuleButtonLabels();
}

function updateCombineConditionalFields(): void {
  const isCsv = combineConfig.output_format === 'Csv';
  const sepRadio = byId<HTMLInputElement>('radio-layout-separate-tabs');
  sepRadio.disabled = isCsv;
  byId('combine-separate-tabs-csv-hint').hidden = !isCsv;
  if (isCsv && combineConfig.output_layout === 'SeparateTabs') {
    combineConfig.output_layout = 'SingleSheet';
    document.querySelectorAll<HTMLInputElement>('input[name="output-layout"]').forEach((r) => {
      r.checked = r.value === 'SingleSheet';
    });
  }

  const isSep = combineConfig.output_layout === 'SeparateTabs' && !isCsv;
  byId('combine-separate-tabs-panel').hidden = !isSep;
  byId('field-combined-sheet-name').hidden = isCsv || isSep;

  const isSubset =
    typeof combineConfig.sheet_mode === 'object' && 'SelectedSubset' in combineConfig.sheet_mode;
  const isFirst = combineConfig.sheet_mode === 'FirstOnly';
  byId('combine-sheet-subset-well').hidden = !isSubset;
  byId('field-sheet-selector').hidden = !isFirst;

  const uidMode = combineConfig.unique_id_mode ?? 'AutoDistinctTokens';
  byId('field-uid-token-index').hidden = uidMode !== 'TokenIndex';
  byId('field-uid-regex').hidden = uidMode !== 'Regex';
  byId('wrap-combine-leading-zero').hidden = !(combineConfig.parse_csv_types ?? false);
}

function setCombineRunningUI(running: boolean): void {
  isCombining = running;
  byId<HTMLButtonElement>('btn-stop-combine').hidden = !running;
  const runBtn = byId<HTMLButtonElement>('btn-run-combine');
  runBtn.disabled = running || queuedFiles.length === 0;
  runBtn.querySelector('span:last-child')!.textContent = running ? 'Combining…' : 'Combine Files';
  byId<HTMLButtonElement>('btn-run-combine-save').disabled = running || queuedFiles.length === 0;

  document
    .querySelectorAll<HTMLInputElement | HTMLButtonElement>(
      '#panel-combiner aside input, #panel-combiner aside button',
    )
    .forEach((el) => {
      el.disabled = running;
    });

  renderCombineQueue();
  renderCombineSheetCheckboxes();
}

async function startCombine(saveHandle?: FileSystemFileHandle): Promise<void> {
  if (queuedFiles.length === 0 || isCombining) return;

  if (
    typeof combineConfig.sheet_mode === 'object' &&
    'SelectedSubset' in combineConfig.sheet_mode
  ) {
    combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
  }
  saveCombineConfig();

  revokeCombineOutput();
  setCombineError(null);
  combineLogs = [];
  combineWarnings = [];
  renderCombineLogs();
  renderCombineWarnings();

  combineStartTime = performance.now();
  updateCombineProgressUI(0);
  setCombineRunningUI(true);
  byId('combine-status').textContent = `Combining ${queuedFiles.length} file${queuedFiles.length === 1 ? '' : 's'}…`;

  if (combineTimerHandle !== null) clearInterval(combineTimerHandle);
  combineTimerHandle = window.setInterval(() => updateCombineTimingUI(), 200);
  updateCombineTimingUI();

  try {
    const res = await workerClient.request(
      {
        action: 'combine',
        files: queuedFiles.map((q) => q.file),
        config: combineConfig,
        saveHandle,
      },
      (ev) => {
        const ce = ev as CombineEvent;
        if (ce.type === 'FileStarted') {
          updateCombineProgressUI((ce.index - 1) / ce.total);
          byId('combine-status').textContent = `Processing (${ce.index}/${ce.total}): ${ce.filename}`;
        } else if (ce.type === 'RowProgress') {
          byId('combine-status').textContent = `Processing (${ce.index}/${ce.total}): ${ce.filename} (${ce.rows_processed.toLocaleString()} rows)`;
        } else if (ce.type === 'FileCompleted') {
          updateCombineProgressUI(ce.index / ce.total);
          pushCombineLog(`[OK] ${ce.filename} -> ${ce.rows_added} rows merged`);
        } else if (ce.type === 'FileFailed') {
          pushCombineLog(`[ERROR] ${ce.filename}: ${ce.error}`);
        } else if (ce.type === 'Warning') {
          combineWarnings.push(ce.message);
          renderCombineWarnings();
          pushCombineLog(`[WARN] ${ce.message}`);
        }
      },
    );

    if (res.ok && res.action === 'combine') {
      const out: CombineOutputResult = res.result;
      const elapsedMs = combineStartTime !== null ? performance.now() - combineStartTime : 0;
      if (combineTimerHandle !== null) {
        clearInterval(combineTimerHandle);
        combineTimerHandle = null;
      }

      isCombining = false;
      updateCombineProgressUI(1);
      updateCombineTimingUI(elapsedMs);

      if (out.savedToDisk) {
        byId('combine-output-summary').textContent = `Saved to Disk: ${saveHandle?.name ?? out.filename}`;
        byId('combine-output-details').textContent = `${out.totalRows.toLocaleString()} rows written directly to file`;
        byId<HTMLButtonElement>('btn-download-combined').hidden = true;
        byId('combine-output-banner').hidden = false;
      } else {
        combineOutputBlob = new Blob([out.bytes as BlobPart], { type: mimeForFilename(out.filename) });
        combineOutputFilename = out.filename;

        byId('combine-output-summary').textContent = `Output Ready: ${out.filename}`;
        byId('combine-output-details').textContent = `${out.totalRows.toLocaleString()} rows · ${formatBytes(out.bytes.byteLength)}`;
        byId<HTMLButtonElement>('btn-download-combined').hidden = false;
        byId('combine-output-banner').hidden = false;

        if (combineConfig.auto_open_output) {
          triggerBlobDownload(combineOutputBlob, combineOutputFilename);
        }
      }

      if (out.failedFiles.length === 0) {
        byId('combine-status').textContent = `Complete. Combined ${out.totalRows.toLocaleString()} rows into ${out.filename} in ${formatDurationMs(elapsedMs)}.`;
        pushCombineLog(`Output ready: ${out.filename} (${formatDurationMs(elapsedMs)})`);
      } else {
        byId('combine-status').textContent = `Finished with ${out.failedFiles.length + out.warnings.length} warnings. Combined ${out.totalRows.toLocaleString()} rows in ${formatDurationMs(elapsedMs)}.`;
      }

      setCombineRunningUI(false);
    }
  } catch (err) {
    if (combineTimerHandle !== null) {
      clearInterval(combineTimerHandle);
      combineTimerHandle = null;
    }
    const elapsedMs = combineStartTime !== null ? performance.now() - combineStartTime : 0;
    isCombining = false;
    updateCombineTimingUI(elapsedMs);

    if (err instanceof CancelledError) {
      byId('combine-status').textContent = 'Operation cancelled by user.';
      pushCombineLog('[CANCELLED] Process halted by user.');
    } else {
      const msg = err instanceof Error ? err.message : String(err);
      byId('combine-status').textContent = 'Combine failed.';
      setCombineError(msg);
      pushCombineLog(`[FATAL] ${msg}`);
    }
    setCombineRunningUI(false);
  }
}

// --- Splitter UI Rendering & Logic ---
function pushSplitLog(line: string): void {
  if (splitLogs.length >= MAX_LOG_LINES) {
    splitLogs.shift();
  }
  splitLogs.push(line);
  renderSplitLogs();
}

function renderSplitLogs(): void {
  const box = byId('split-log-box');
  const clearBtn = byId<HTMLButtonElement>('btn-clear-split-log');
  if (splitLogs.length === 0) {
    box.hidden = true;
    clearBtn.hidden = true;
    box.textContent = '';
    return;
  }
  box.hidden = false;
  clearBtn.hidden = false;
  box.textContent = splitLogs.join('\n');
  box.scrollTop = box.scrollHeight;
}

function setSplitError(msg: string | null): void {
  const banner = byId('split-error-banner');
  const text = byId('split-error-text');
  if (!msg) {
    banner.hidden = true;
    text.textContent = '';
  } else {
    banner.hidden = false;
    text.textContent = msg;
  }
}

function updateSplitProgressUI(ratio: number): void {
  splitProgressRatio = Math.max(0, Math.min(1, ratio));
  const pct = Math.round(splitProgressRatio * 100);
  byId('split-progress-fill').style.transform = `scaleX(${splitProgressRatio})`;
  byId('split-progress-track').setAttribute('aria-valuenow', String(pct));
  byId('split-progress-pct').textContent = `${pct}%`;
}

function updateSplitTimingUI(doneElapsedMs?: number): void {
  const badge = byId('split-timing');
  const text = byId('split-timing-text');

  if (isSplitting && splitStartTime !== null) {
    const elapsedMs = performance.now() - splitStartTime;
    let remainingStr = 'calculating…';
    if (splitProgressRatio > 0.01 && splitProgressRatio < 1.0) {
      const remMs = (elapsedMs * (1 - splitProgressRatio)) / splitProgressRatio;
      remainingStr = `~${formatDurationMs(remMs)}`;
    }
    badge.hidden = false;
    badge.classList.remove('is-done');
    text.textContent = `Elapsed: ${formatDurationMs(elapsedMs)} · Remaining: ${remainingStr}`;
  } else if (doneElapsedMs !== undefined) {
    badge.hidden = false;
    badge.classList.add('is-done');
    text.textContent = `Time taken: ${formatDurationMs(doneElapsedMs)}`;
  } else {
    badge.hidden = true;
    badge.classList.remove('is-done');
  }
}

function renderSplitSheets(): void {
  const well = byId('split-sheets-well');
  const heading = byId('split-sheets-heading');
  const countEl = byId('split-selected-count');
  const listEl = byId('split-sheet-checkboxes');
  const runBtn = byId<HTMLButtonElement>('btn-run-split');
  const clearBtn = byId<HTMLButtonElement>('btn-clear-split');

  clearBtn.disabled = isSplitting || splitSourceFile === null;
  const saveZipBtn = byId<HTMLButtonElement>('btn-run-split-save');
  saveZipBtn.hidden = !hasSavePicker;

  if (!splitSourceFile || splitDetectedSheets.length === 0) {
    well.hidden = true;
    listEl.innerHTML = '';
    runBtn.disabled = true;
    saveZipBtn.disabled = true;
    return;
  }

  well.hidden = splitterConfig.split_mode === 'ByColumn';
  heading.textContent = `Detected Sheets (${splitDetectedSheets.length})`;
  countEl.textContent = `(${splitSelectedSheets.size} selected)`;
  listEl.innerHTML = '';

  for (const sheet of splitDetectedSheets) {
    const label = document.createElement('label');
    label.className = 'check-item';
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.checked = splitSelectedSheets.has(sheet.name);
    input.disabled = isSplitting;
    input.addEventListener('change', () => {
      if (input.checked) {
        splitSelectedSheets.add(sheet.name);
      } else {
        splitSelectedSheets.delete(sheet.name);
      }
      countEl.textContent = `(${splitSelectedSheets.size} selected)`;
      runBtn.disabled = !canRunSplitNow();
      saveZipBtn.disabled = !canRunSplitNow();
    });
    const span = document.createElement('span');
    span.textContent = `${sheet.name} (~${sheet.row_count.toLocaleString()} rows)`;
    label.append(input, span);
    listEl.appendChild(label);
  }

  runBtn.disabled = !canRunSplitNow();
  saveZipBtn.disabled = !canRunSplitNow();
}

function colIndexToLetters(idx: number): string {
  let n = idx;
  let out = '';
  while (true) {
    const rem = n % 26;
    out = String.fromCharCode(65 + rem) + out;
    if (n < 26) break;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

function parseColRef(spec: string): number {
  const trimmed = spec.trim();
  if (!trimmed) return 0;
  if (/^\d+$/.test(trimmed)) {
    const n = parseInt(trimmed, 10);
    return n > 0 ? n - 1 : 0;
  }
  if (/^[a-zA-Z]+$/.test(trimmed)) {
    let idx = 0;
    for (const ch of trimmed.toUpperCase()) {
      idx = idx * 26 + (ch.charCodeAt(0) - 64);
    }
    return Math.max(0, idx - 1);
  }
  return 0;
}

function canRunSplitNow(): boolean {
  if (isSplitting || splitSourceFile === null) return false;
  if (splitterConfig.split_mode === 'ByColumn') return true;
  return splitSelectedSheets.size > 0;
}

function updateSplitModeUI(): void {
  const isCol = splitterConfig.split_mode === 'ByColumn';
  byId('split-column-options').hidden = !isCol;
  byId('split-sheets-well').hidden = isCol || splitDetectedSheets.length === 0;
  const showFormat = !isCol || splitterConfig.column_split_output === 'SeparateFiles';
  byId('field-split-format').hidden = !showFormat;
  byId('split-index-well').hidden = !isCol || splitterConfig.column_split_output !== 'SingleWorkbookSheets';
  byId('wrap-split-leading-zero').hidden = !(splitterConfig.parse_csv_types ?? false);
  byId<HTMLButtonElement>('btn-preview-split-groups').disabled = !isCol || splitSourceFile === null;
  byId<HTMLButtonElement>('btn-preview-split-source').disabled = splitSourceFile === null;

  const runBtn = byId<HTMLButtonElement>('btn-run-split');
  const saveZipBtn = byId<HTMLButtonElement>('btn-run-split-save');
  runBtn.disabled = !canRunSplitNow();
  saveZipBtn.disabled = !canRunSplitNow();
  if (!isSplitting) {
    runBtn.querySelector('span:last-child')!.textContent = isCol
      ? 'Split by Column'
      : 'Split Sheets';
  }
}

function renderSplitMultiColumnChecks(headerRow: string[], colCount: number): void {
  const container = byId('split-multi-col-checks');
  container.innerHTML = '';
  if (!splitSourceFile || colCount === 0) {
    container.innerHTML = '<span class="field-hint">Load a workbook to pick multiple key columns.</span>';
    return;
  }
  const activeSet = new Set(
    (splitterConfig.split_columns ?? []).map((s) => s.trim().toUpperCase()),
  );
  for (let c = 0; c < Math.min(colCount, 24); c += 1) {
    const letter = colIndexToLetters(c);
    const hdr = (headerRow[c] ?? '').trim();
    const label = document.createElement('label');
    label.className = 'check-item';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = activeSet.has(letter);
    cb.addEventListener('change', () => {
      const next = new Set(
        (splitterConfig.split_columns ?? []).map((s) => s.trim().toUpperCase()).filter(Boolean),
      );
      if (cb.checked) next.add(letter);
      else next.delete(letter);
      splitterConfig.split_columns = Array.from(next);
      saveSplitterConfig();
      scheduleSplitOutputPreview();
    });
    const span = document.createElement('span');
    span.textContent = hdr ? `${letter}: ${hdr}` : letter;
    label.append(cb, span);
    container.appendChild(label);
  }
}

function renderSplitPreviewAndColumns(): void {
  const well = byId('split-preview-well');
  const table = byId('split-preview-table');
  const colSelect = byId<HTMLSelectElement>('cfg-split-column-select');

  const headerAbsIdx =
    Math.max(0, splitterConfig.exclude_top_rows) +
    Math.max(0, splitterConfig.header_row_no - 1);

  if (!splitPreview || splitPreview.rows.length === 0) {
    well.hidden = true;
    table.innerHTML = '';
    colSelect.innerHTML = '<option value="A">Column A</option>';
    renderSplitMultiColumnChecks([], 0);
    return;
  }

  well.hidden = false;
  byId('split-preview-heading').textContent = `Preview: ${splitPreview.sheet_name} (first ${splitPreview.rows.length} rows)`;
  byId('split-preview-meta').textContent = splitPreview.has_more
    ? `${splitPreview.rows.length}+ rows`
    : `${splitPreview.total_rows.toLocaleString()} total rows`;

  const maxCols = Math.min(
    14,
    Math.max(1, ...splitPreview.rows.map((r) => r.length)),
  );

  // Populate column dropdown & multi-col checkboxes from active header row
  const headerRow = splitPreview.rows[headerAbsIdx] ?? [];
  const colCount = Math.max(maxCols, headerRow.length, 1);
  const currentIdx = parseColRef(splitterConfig.split_column);
  colSelect.innerHTML = '';
  for (let c = 0; c < colCount; c += 1) {
    const letter = colIndexToLetters(c);
    const hdr = (headerRow[c] ?? '').trim();
    const opt = document.createElement('option');
    opt.value = letter;
    opt.textContent = hdr ? `${letter} — ${hdr}` : `Column ${letter}`;
    if (c === currentIdx) opt.selected = true;
    colSelect.appendChild(opt);
  }
  renderSplitMultiColumnChecks(headerRow, colCount);

  // Render preview table
  table.innerHTML = '';
  const thead = document.createElement('thead');
  const headTr = document.createElement('tr');
  const rowTh = document.createElement('th');
  rowTh.textContent = 'Row';
  headTr.appendChild(rowTh);
  for (let c = 0; c < maxCols; c += 1) {
    const th = document.createElement('th');
    th.textContent = colIndexToLetters(c);
    headTr.appendChild(th);
  }
  thead.appendChild(headTr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  splitPreview.rows.forEach((row, rIdx) => {
    const tr = document.createElement('tr');
    if (rIdx < headerAbsIdx) {
      tr.classList.add('preview-row-skip');
    } else if (rIdx === headerAbsIdx) {
      tr.classList.add('preview-row-header');
    }

    const rowTd = document.createElement('td');
    const tag =
      rIdx === headerAbsIdx ? ' (Header)' : rIdx < headerAbsIdx ? ' (Skip)' : '';
    rowTd.innerHTML = `${rIdx + 1}<span class="preview-row-badge">${tag}</span>`;
    tr.appendChild(rowTd);

    for (let c = 0; c < maxCols; c += 1) {
      const td = document.createElement('td');
      td.textContent = row[c] ?? '';
      td.title = row[c] ?? '';
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
}

async function refreshSplitPreview(): Promise<void> {
  if (!splitSourceFile) {
    splitPreview = null;
    renderSplitPreviewAndColumns();
    scheduleSplitOutputPreview();
    return;
  }
  const sheetName =
    splitterConfig.target_sheet || splitDetectedSheets[0]?.name || '';
  try {
    const res = await workerClient.request({
      action: 'preview-sheet',
      file: splitSourceFile,
      sheetName,
      maxRows: 12,
      maxCols: 30,
      fastMode: true,
    });
    if (res.ok && res.action === 'preview-sheet') {
      splitPreview = res.preview;
      renderSplitPreviewAndColumns();
    }
  } catch {
    splitPreview = null;
    renderSplitPreviewAndColumns();
  }
  scheduleSplitOutputPreview();
}

async function setSplitSource(file: File): Promise<void> {
  if (!SUPPORTED_EXT_RE.test(file.name)) {
    setSplitError('Please choose an Excel or CSV/TSV file (.xlsx, .xls, .xlsm, .xlsb, .csv, .tsv).');
    return;
  }

  setSplitError(null);
  revokeSplitOutputs();
  splitSourceFile = file;
  splitDetectedSheets = [];
  splitSelectedSheets.clear();
  splitPreview = null;
  byId('split-source-meta').textContent = `${file.name} · ${formatBytes(file.size)}`;
  byId('split-status').textContent = `Inspecting sheets in ${file.name}…`;
  renderSplitSheets();
  renderSplitPreviewAndColumns();

  try {
    const res = await workerClient.request({ action: 'inspect-workbook', file });
    if (res.ok && res.action === 'inspect-workbook') {
      splitDetectedSheets = res.inspection.sheets;
      for (const s of splitDetectedSheets) {
        splitSelectedSheets.add(s.name);
      }

      const targetSelect = byId<HTMLSelectElement>('cfg-split-target-sheet');
      targetSelect.innerHTML = '';
      for (const s of splitDetectedSheets) {
        const opt = document.createElement('option');
        opt.value = s.name;
        opt.textContent = `${s.name} (~${s.row_count.toLocaleString()} rows)`;
        targetSelect.appendChild(opt);
      }
      if (
        splitDetectedSheets.length > 0 &&
        !splitDetectedSheets.some((s) => s.name === splitterConfig.target_sheet)
      ) {
        splitterConfig.target_sheet = splitDetectedSheets[0].name;
      }
      targetSelect.value = splitterConfig.target_sheet;

      byId('split-status').textContent = `Loaded ${splitDetectedSheets.length} sheet${splitDetectedSheets.length === 1 ? '' : 's'} from ${file.name}.`;
      renderSplitSheets();
      updateSplitModeUI();
      await refreshSplitPreview();
    }
  } catch (err) {
    if (err instanceof CancelledError) return;
    const msg = err instanceof Error ? err.message : String(err);
    byId('split-status').textContent = 'Could not inspect workbook.';
    setSplitError(msg);
    renderSplitSheets();
  }
}

function syncSplitFormFromConfig(): void {
  document.querySelectorAll<HTMLInputElement>('input[name="split-mode"]').forEach((r) => {
    r.checked = r.value === splitterConfig.split_mode;
  });
  document.querySelectorAll<HTMLInputElement>('input[name="col-split-output"]').forEach((r) => {
    r.checked = r.value === splitterConfig.column_split_output;
  });
  document.querySelectorAll<HTMLInputElement>('input[name="split-format"]').forEach((r) => {
    r.checked = r.value === splitterConfig.output_format;
  });
  byId<HTMLSelectElement>('cfg-split-target-sheet').value = splitterConfig.target_sheet;
  byId<HTMLInputElement>('cfg-split-column').value = splitterConfig.split_column;
  byId<HTMLInputElement>('cfg-split-key-sep').value = splitterConfig.split_key_separator ?? ' - ';
  byId<HTMLSelectElement>('cfg-split-blank-mode').value =
    splitterConfig.blank_key_mode ?? (splitterConfig.skip_blank_split_keys ? 'SkipIfAllBlank' : 'GroupAsBlank');
  byId<HTMLInputElement>('cfg-split-index-sheet').checked = splitterConfig.add_index_sheet ?? false;
  byId<HTMLInputElement>('cfg-split-exclude-top-rows').value = String(splitterConfig.exclude_top_rows);
  byId<HTMLInputElement>('cfg-split-exclude-bottom-rows').value = String(
    splitterConfig.exclude_bottom_rows ?? 0,
  );
  byId<HTMLInputElement>('cfg-split-header-row-no').value = String(splitterConfig.header_row_no);
  byId<HTMLInputElement>('cfg-split-preview-rows').value = String(
    splitterConfig.preview_rows_per_group ?? 5,
  );
  byId<HTMLInputElement>('cfg-split-template').value = splitterConfig.filename_template;
  byId<HTMLInputElement>('cfg-split-style-headers').checked = splitterConfig.style_headers;
  byId<HTMLInputElement>('cfg-split-skip-empty').checked = splitterConfig.skip_empty_rows;
  byId<HTMLInputElement>('cfg-split-trim').checked = splitterConfig.trim_whitespace;
  byId<HTMLInputElement>('cfg-split-auto-download').checked = splitterConfig.auto_open_output;
  byId<HTMLInputElement>('cfg-split-parse-csv-types').checked = splitterConfig.parse_csv_types ?? false;
  byId<HTMLInputElement>('cfg-split-only-no-leading-zeros').checked =
    splitterConfig.only_convert_columns_without_leading_zeros ?? true;
  updateSplitModeUI();
  renderSplitPreviewAndColumns();
  updateRuleButtonLabels();
}

function setSplitRunningUI(running: boolean): void {
  isSplitting = running;
  byId<HTMLButtonElement>('btn-stop-split').hidden = !running;
  const runBtn = byId<HTMLButtonElement>('btn-run-split');
  runBtn.disabled = !canRunSplitNow();
  runBtn.querySelector('span:last-child')!.textContent = running
    ? 'Splitting…'
    : splitterConfig.split_mode === 'ByColumn'
      ? 'Split by Column'
      : 'Split Sheets';
  byId<HTMLButtonElement>('btn-run-split-save').disabled = !canRunSplitNow();

  document
    .querySelectorAll<HTMLInputElement | HTMLButtonElement | HTMLSelectElement>(
      '#panel-splitter aside input, #panel-splitter aside button, #panel-splitter aside select',
    )
    .forEach((el) => {
      el.disabled = running;
    });

  renderSplitSheets();
  updateSplitModeUI();
}

async function startSplit(saveHandle?: FileSystemFileHandle): Promise<void> {
  if (!canRunSplitNow() || !splitSourceFile) return;

  splitterConfig.sheets_to_split = Array.from(splitSelectedSheets);
  saveSplitterConfig();

  revokeSplitOutputs();
  setSplitError(null);
  splitLogs = [];
  renderSplitLogs();

  splitStartTime = performance.now();
  updateSplitProgressUI(0);
  setSplitRunningUI(true);
  byId('split-status').textContent =
    splitterConfig.split_mode === 'ByColumn'
      ? `Splitting by column ${splitterConfig.split_column || 'A'}…`
      : `Splitting ${splitterConfig.sheets_to_split.length} sheets…`;

  if (splitTimerHandle !== null) clearInterval(splitTimerHandle);
  splitTimerHandle = window.setInterval(() => updateSplitTimingUI(), 200);
  updateSplitTimingUI();

  try {
    const res = await workerClient.request(
      {
        action: 'split',
        file: splitSourceFile,
        config: splitterConfig,
        saveHandle,
      },
      (ev) => {
        const se = ev as SplitEvent;
        if (se.type === 'Started') {
          byId('split-status').textContent = `Splitting ${se.total_sheets} sheets…`;
        } else if (se.type === 'SheetStarted') {
          updateSplitProgressUI((se.index - 1) / se.total);
          byId('split-status').textContent = `Splitting (${se.index}/${se.total}): ${se.sheet_name}`;
        } else if (se.type === 'RowProgress') {
          byId('split-status').textContent = `Splitting (${se.index}/${se.total}): ${se.sheet_name} (${se.rows_written.toLocaleString()} rows)`;
        } else if (se.type === 'SheetCompleted') {
          updateSplitProgressUI(se.index / se.total);
          pushSplitLog(`[OK] '${se.sheet_name}' -> ${se.rows_written} rows -> ${se.filename}`);
        } else if (se.type === 'SheetFailed') {
          pushSplitLog(`[ERROR] Sheet '${se.sheet_name}': ${se.error}`);
        }
      },
    );

    if (res.ok && res.action === 'split') {
      const out: SplitOutputResult = res.result;
      const elapsedMs = splitStartTime !== null ? performance.now() - splitStartTime : 0;
      if (splitTimerHandle !== null) {
        clearInterval(splitTimerHandle);
        splitTimerHandle = null;
      }

      isSplitting = false;
      updateSplitProgressUI(1);
      updateSplitTimingUI(elapsedMs);

      const listEl = byId('split-results-list');
      listEl.innerHTML = '';

      if (out.savedToDisk) {
        byId('split-output-summary').textContent = `Saved ${out.files.length} sheets to ${saveHandle?.name ?? out.zipFilename}`;
        byId<HTMLButtonElement>('btn-download-split-zip').hidden = true;
      } else {
        splitZipBlob = new Blob([out.zipBytes as BlobPart], { type: 'application/zip' });
        splitZipFilename = out.zipFilename;
        byId('split-output-summary').textContent = `Generated Files (${out.files.length}) · ${formatBytes(out.zipBytes.byteLength)} ZIP`;
        byId<HTMLButtonElement>('btn-download-split-zip').hidden = false;
      }

      for (const file of out.files) {
        const li = document.createElement('li');
        li.className = 'split-result-row';

        const left = document.createElement('button');
        left.type = 'button';
        left.className = 'queue-name split-result-btn';
        left.textContent = file.filename;
        left.title = out.savedToDisk ? file.filename : `Click to preview ${file.filename}`;
        if (!out.savedToDisk) {
          left.addEventListener('click', () => void openSplitGeneratedPreview(file.filename, left));
        }

        const right = document.createElement('div');
        right.className = 'queue-meta';

        const info = document.createElement('span');
        info.className = 'meta-mono';
        info.textContent = `${file.rows_written} rows · ${formatBytes(file.byte_len)}`;
        right.append(info);

        if (!out.savedToDisk) {
          const dlBtn = document.createElement('button');
          dlBtn.type = 'button';
          dlBtn.className = 'btn btn-sm';
          dlBtn.innerHTML = `${icons.download}<span>Download</span>`;
          dlBtn.addEventListener('click', async () => {
            if (!splitZipBlob) return;
            dlBtn.disabled = true;
            try {
              const zipBytes = new Uint8Array(await splitZipBlob.arrayBuffer());
              const extractRes = await workerClient.request({
                action: 'extract-zip-entry',
                zipBytes,
                filename: file.filename,
              });
              if (extractRes.ok && extractRes.action === 'extract-zip-entry') {
                const fileBlob = new Blob([extractRes.bytes as BlobPart], {
                  type: mimeForFilename(file.filename),
                });
                triggerBlobDownload(fileBlob, file.filename);
              }
            } catch (err) {
              setSplitError(err instanceof Error ? err.message : String(err));
            } finally {
              dlBtn.disabled = false;
            }
          });
          right.append(dlBtn);
        }

        li.append(left, right);
        listEl.appendChild(li);
      }

      byId('split-output-banner').hidden = false;

      if (out.failedSheets.length === 0) {
        byId('split-status').textContent = `Complete. Split into ${out.files.length} file${out.files.length === 1 ? '' : 's'} in ${formatDurationMs(elapsedMs)}.`;
      } else {
        byId('split-status').textContent = `Finished with ${out.failedSheets.length} errors (${out.files.length} files generated) in ${formatDurationMs(elapsedMs)}.`;
      }

      if (!out.savedToDisk && splitterConfig.auto_open_output && out.files.length > 0 && splitZipBlob) {
        triggerBlobDownload(splitZipBlob, splitZipFilename);
      }
      setSplitRunningUI(false);
    }
  } catch (err) {
    if (splitTimerHandle !== null) {
      clearInterval(splitTimerHandle);
      splitTimerHandle = null;
    }
    const elapsedMs = splitStartTime !== null ? performance.now() - splitStartTime : 0;
    isSplitting = false;
    updateSplitTimingUI(elapsedMs);

    if (err instanceof CancelledError) {
      byId('split-status').textContent = 'Split operation cancelled by user.';
      pushSplitLog('[CANCELLED] Process halted.');
    } else {
      const msg = err instanceof Error ? err.message : String(err);
      byId('split-status').textContent = 'Split failed.';
      setSplitError(msg);
      pushSplitLog(`[FATAL] ${msg}`);
    }
    setSplitRunningUI(false);
  }
}

// --- Desktop Download Discovery ---
interface LocalDownloadManifest {
  version: string;
  filename: string;
  url: string;
  sizeBytes: number;
  sha256?: string;
  platform?: string;
}

async function loadDesktopDownloadInfo(): Promise<void> {
  const link = byId<HTMLAnchorElement>('desktop-download-primary');
  const footerLink = byId<HTMLAnchorElement>('footer-desktop-link');
  const label = byId('desktop-download-label');
  const meta = byId('desktop-download-meta');
  const shaEl = byId('desktop-download-sha');

  try {
    const manifestRes = await fetch('./downloads/manifest.json', { cache: 'no-store' });
    if (manifestRes.ok) {
      const manifest = (await manifestRes.json()) as LocalDownloadManifest;
      if (manifest.url && manifest.filename) {
        link.href = manifest.url;
        link.setAttribute('download', manifest.filename);
        link.removeAttribute('aria-disabled');
        footerLink.href = manifest.url;
        footerLink.setAttribute('download', manifest.filename);
        footerLink.hidden = false;
        label.textContent = `Download for Windows (${manifest.version})`;
        meta.textContent = `Portable Executable · ${manifest.filename} · ${formatBytes(manifest.sizeBytes)}`;
        if (manifest.sha256) {
          shaEl.textContent = `SHA-256: ${manifest.sha256}`;
          shaEl.hidden = false;
        }
        return;
      }
    }
  } catch {
    // Manifest unavailable in local dev without bundled executable
  }

  link.removeAttribute('href');
  link.removeAttribute('download');
  link.setAttribute('aria-disabled', 'true');
  footerLink.hidden = true;
  label.textContent = 'Windows Executable Unavailable';
  meta.textContent = 'Run scripts/build_web.ps1 -IncludeDesktopBundle or deploy via CI to include the Windows .exe.';
}

// --- Event Wiring ---
// --- v2.2.0: Fixed Top-Right Output Previews, Modals, Unique IDs, Filters, Columns & Presets ---
function updateRuleButtonLabels(): void {
  const cf = (combineConfig.row_filters ?? []).filter((r) => r.column.trim()).length;
  const cc = (combineConfig.column_rules ?? []).filter((r) => r.drop || r.rename_to.trim()).length;
  byId('combine-filters-btn-label').textContent = `Filters (${cf})`;
  byId('combine-columns-btn-label').textContent = cc > 0 ? `Columns (${cc} edited)` : 'Columns (all)';

  const sf = (splitterConfig.row_filters ?? []).filter((r) => r.column.trim()).length;
  const sc = (splitterConfig.column_rules ?? []).filter((r) => r.drop || r.rename_to.trim()).length;
  byId('split-filters-btn-label').textContent = `Filters (${sf})`;
  byId('split-columns-btn-label').textContent = sc > 0 ? `Columns (${sc} edited)` : 'Columns (all)';
}

function renderMiniTable(
  table: HTMLTableElement,
  headers: string[],
  rows: string[][],
  maxCols = 14,
): void {
  table.innerHTML = '';
  if (headers.length === 0 && rows.length === 0) {
    table.hidden = true;
    return;
  }
  const colCount = Math.min(
    maxCols,
    Math.max(headers.length, ...rows.map((r) => r.length), 1),
  );
  const thead = document.createElement('thead');
  const htr = document.createElement('tr');
  for (let c = 0; c < colCount; c += 1) {
    const th = document.createElement('th');
    th.textContent = headers[c] ?? colIndexToLetters(c);
    htr.appendChild(th);
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (const row of rows.slice(0, 8)) {
    const tr = document.createElement('tr');
    for (let c = 0; c < colCount; c += 1) {
      const td = document.createElement('td');
      const v = row[c] ?? '';
      td.textContent = v;
      td.title = v;
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  table.hidden = false;
}

function scheduleCombineOutputPreview(): void {
  if (combinePreviewTimer !== null) clearTimeout(combinePreviewTimer);
  combinePreviewTimer = window.setTimeout(() => {
    combinePreviewTimer = null;
    void refreshCombineOutputPreview();
  }, 150);
}

async function refreshCombineOutputPreview(): Promise<void> {
  const metaEl = byId('combine-preview-meta');
  const emptyEl = byId('combine-preview-empty');
  const tableEl = byId<HTMLTableElement>('combine-preview-table');
  const tabsEl = byId('combine-preview-tabs');
  const expandBtn = byId<HTMLButtonElement>('btn-expand-combine-preview');

  if (queuedFiles.length === 0) {
    combineOutputPreview = null;
    metaEl.textContent = 'No files';
    emptyEl.textContent = 'Add Excel or CSV files to see a lightweight output preview here.';
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tableEl.innerHTML = '';
    tabsEl.hidden = true;
    tabsEl.innerHTML = '';
    expandBtn.disabled = true;
    return;
  }

  const seq = ++combinePreviewSeq;
  metaEl.textContent = 'Refreshing…';
  try {
    const res = await workerClient.request({
      action: 'preview-combine-output',
      files: queuedFiles.map((f) => f.file),
      config: combineConfig,
      rowsPerFile: Math.max(1, Math.min(50, combineConfig.preview_rows_per_file || 5)),
      maxCols: 20,
    });
    if (seq !== combinePreviewSeq || !res.ok || res.action !== 'preview-combine-output') return;
    combineOutputPreview = res.preview;
    if (combinePreviewActiveTab >= combineOutputPreview.tabs.length) {
      combinePreviewActiveTab = 0;
    }
    renderCombineOutputPreviewCard();
  } catch (err) {
    if (seq !== combinePreviewSeq) return;
    metaEl.textContent = 'Error';
    emptyEl.textContent = err instanceof Error ? err.message : String(err);
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tabsEl.hidden = true;
  }
}

function renderCombineOutputPreviewCard(): void {
  const metaEl = byId('combine-preview-meta');
  const emptyEl = byId('combine-preview-empty');
  const tableEl = byId<HTMLTableElement>('combine-preview-table');
  const tabsEl = byId('combine-preview-tabs');
  const expandBtn = byId<HTMLButtonElement>('btn-expand-combine-preview');

  if (!combineOutputPreview || combineOutputPreview.tabs.length === 0) {
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tabsEl.hidden = true;
    expandBtn.disabled = true;
    return;
  }

  const p = combineOutputPreview;
  const warnTag = p.warnings.length > 0 ? ` · ⚠${p.warnings.length}` : '';
  metaEl.textContent = `${p.total_tabs} tab${p.total_tabs === 1 ? '' : 's'}${warnTag}`;
  expandBtn.disabled = false;

  if (p.tabs.length > 1) {
    tabsEl.hidden = false;
    tabsEl.innerHTML = '';
    p.tabs.forEach((tab, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `preview-tab-pill${idx === combinePreviewActiveTab ? ' is-active' : ''}`;
      btn.textContent = tab.tab_name;
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        combinePreviewActiveTab = idx;
        renderCombineOutputPreviewCard();
      });
      tabsEl.appendChild(btn);
    });
  } else {
    tabsEl.hidden = true;
    tabsEl.innerHTML = '';
  }

  const active = p.tabs[combinePreviewActiveTab] ?? p.tabs[0];
  if (active.headers.length === 0 && active.rows.length === 0) {
    emptyEl.textContent = 'No rows matched current settings.';
    emptyEl.hidden = false;
    tableEl.hidden = true;
  } else {
    emptyEl.hidden = true;
    renderMiniTable(tableEl, active.headers, active.rows, 14);
  }
}

function scheduleSplitOutputPreview(): void {
  if (splitPreviewTimer !== null) clearTimeout(splitPreviewTimer);
  splitPreviewTimer = window.setTimeout(() => {
    splitPreviewTimer = null;
    void refreshSplitOutputPreview();
  }, 150);
}

async function refreshSplitOutputPreview(): Promise<void> {
  const metaEl = byId('split-output-preview-meta');
  const emptyEl = byId('split-output-preview-empty');
  const tableEl = byId<HTMLTableElement>('split-output-preview-table');
  const tabsEl = byId('split-output-preview-tabs');
  const expandBtn = byId<HTMLButtonElement>('btn-expand-split-preview');

  if (!splitSourceFile) {
    splitOutputPreview = null;
    metaEl.textContent = 'No source';
    emptyEl.textContent = 'Select a workbook to see projected split files or tabs here.';
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tableEl.innerHTML = '';
    tabsEl.hidden = true;
    tabsEl.innerHTML = '';
    expandBtn.disabled = true;
    return;
  }

  const seq = ++splitPreviewSeq;
  metaEl.textContent = 'Refreshing…';
  try {
    const cfgCopy: SplitterConfig = {
      ...splitterConfig,
      sheets_to_split: Array.from(splitSelectedSheets),
    };
    const res = await workerClient.request({
      action: 'preview-split-output',
      file: splitSourceFile,
      config: cfgCopy,
      maxGroups: 40,
    });
    if (seq !== splitPreviewSeq || !res.ok || res.action !== 'preview-split-output') return;
    splitOutputPreview = res.preview;
    if (splitPreviewActiveTab >= splitOutputPreview.groups.length) {
      splitPreviewActiveTab = 0;
    }
    renderSplitOutputPreviewCard();
  } catch (err) {
    if (seq !== splitPreviewSeq) return;
    metaEl.textContent = 'Error';
    emptyEl.textContent = err instanceof Error ? err.message : String(err);
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tabsEl.hidden = true;
  }
}

function renderSplitOutputPreviewCard(): void {
  const metaEl = byId('split-output-preview-meta');
  const emptyEl = byId('split-output-preview-empty');
  const tableEl = byId<HTMLTableElement>('split-output-preview-table');
  const tabsEl = byId('split-output-preview-tabs');
  const expandBtn = byId<HTMLButtonElement>('btn-expand-split-preview');

  if (!splitOutputPreview || splitOutputPreview.groups.length === 0) {
    emptyEl.textContent = 'No split groups matched current settings.';
    emptyEl.hidden = false;
    tableEl.hidden = true;
    tabsEl.hidden = true;
    expandBtn.disabled = true;
    metaEl.textContent = '0 groups';
    return;
  }

  const p = splitOutputPreview;
  const noun =
    p.split_mode === 'ByColumn' && p.column_split_output === 'SingleWorkbookSheets'
      ? 'tab'
      : 'file';
  const warnTag = p.warnings.length > 0 ? ` · ⚠${p.warnings.length}` : '';
  metaEl.textContent = `${p.total_groups} ${noun}${p.total_groups === 1 ? '' : 's'}${warnTag}`;
  expandBtn.disabled = false;

  tabsEl.hidden = false;
  tabsEl.innerHTML = '';
  p.groups.slice(0, 20).forEach((grp, idx) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `preview-tab-pill${idx === splitPreviewActiveTab ? ' is-active' : ''}`;
    btn.textContent = `${grp.output_name} (${grp.row_count})`;
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      splitPreviewActiveTab = idx;
      renderSplitOutputPreviewCard();
    });
    tabsEl.appendChild(btn);
  });

  const active = p.groups[splitPreviewActiveTab] ?? p.groups[0];
  emptyEl.hidden = true;
  renderMiniTable(tableEl, p.headers, active.sample_rows, 14);
}

// --- Reusable Lightweight Preview Modal (#1, #2, S1, S2) ---
function showPreviewDialog(el: HTMLDialogElement): void {
  if (!el.open) el.showModal();
}

function renderModalTable(
  headers: string[] | null,
  rows: string[][],
  headerAbsIdx: number | null,
  footerCount: number,
  searchQuery: string,
): number {
  const table = byId<HTMLTableElement>('preview-dialog-table');
  table.innerHTML = '';
  const q = searchQuery.trim().toLowerCase();

  const maxCols = Math.min(
    50,
    Math.max(headers?.length ?? 0, ...rows.map((r) => r.length), 1),
  );

  const thead = document.createElement('thead');
  const htr = document.createElement('tr');
  const rowTh = document.createElement('th');
  rowTh.textContent = '#';
  htr.appendChild(rowTh);
  for (let c = 0; c < maxCols; c += 1) {
    const th = document.createElement('th');
    th.textContent = headers ? (headers[c] ?? colIndexToLetters(c)) : colIndexToLetters(c);
    htr.appendChild(th);
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  let shown = 0;
  rows.forEach((row, rIdx) => {
    if (q && !row.some((cell) => cell.toLowerCase().includes(q))) {
      return;
    }
    const tr = document.createElement('tr');
    const isSkip = headerAbsIdx !== null && rIdx < headerAbsIdx;
    const isHeader = headerAbsIdx !== null && rIdx === headerAbsIdx;
    const isFooter = footerCount > 0 && headerAbsIdx === null && rIdx >= rows.length - footerCount;
    if (isSkip) tr.classList.add('preview-row-skip');
    else if (isHeader) tr.classList.add('preview-row-header');
    else if (isFooter) tr.classList.add('preview-row-footer');

    const numTd = document.createElement('td');
    const tag = isHeader ? ' (Header)' : isSkip ? ' (Skip)' : isFooter ? ' (Footer)' : '';
    numTd.innerHTML = `${rIdx + 1}<span class="preview-row-badge">${tag}</span>`;
    tr.appendChild(numTd);

    for (let c = 0; c < maxCols; c += 1) {
      const td = document.createElement('td');
      const v = row[c] ?? '';
      td.textContent = v;
      td.title = v;
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
    shown += 1;
  });
  table.appendChild(tbody);
  return shown;
}

function renderActiveModal(): void {
  const state = activeModal;
  if (!state) return;

  const titleEl = byId('preview-dialog-title');
  const metaEl = byId('preview-dialog-meta');
  const cycleGroup = byId('preview-dialog-cycle-group');
  const filePos = byId('preview-dialog-file-pos');
  const prevBtn = byId<HTMLButtonElement>('btn-preview-prev-file');
  const nextBtn = byId<HTMLButtonElement>('btn-preview-next-file');
  const tabsEl = byId('preview-dialog-tabs');
  const warnEl = byId('preview-dialog-warnings');
  const statusEl = byId('preview-dialog-status');
  const loadMoreBtn = byId<HTMLButtonElement>('btn-preview-load-more');
  const loadingEl = byId('preview-dialog-loading');
  const searchVal = byId<HTMLInputElement>('preview-dialog-search').value;

  warnEl.hidden = true;
  warnEl.textContent = '';
  tabsEl.innerHTML = '';
  loadMoreBtn.hidden = true;
  loadingEl.hidden = true;

  if (state.kind === 'combine-file') {
    const entry = queuedFiles[state.fileIdx];
    if (!entry) return;
    titleEl.textContent = entry.displayName;
    metaEl.textContent = `${entry.sizeStr} · ${entry.sheetNames.length} sheet${entry.sheetNames.length === 1 ? '' : 's'}`;
    cycleGroup.hidden = queuedFiles.length <= 1;
    filePos.textContent = `${state.fileIdx + 1} / ${queuedFiles.length}`;
    prevBtn.disabled = state.fileIdx <= 0;
    nextBtn.disabled = state.fileIdx >= queuedFiles.length - 1;

    if (entry.sheetNames.length > 1) {
      tabsEl.hidden = false;
      entry.sheetNames.forEach((sn) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `preview-tab-pill${sn === state.sheetName ? ' is-active' : ''}`;
        btn.textContent = sn;
        btn.addEventListener('click', () => void loadCombineFileModalSheet(state.fileIdx, sn, state.maxRows));
        tabsEl.appendChild(btn);
      });
    } else {
      tabsEl.hidden = true;
    }

    if (!state.preview) {
      loadingEl.hidden = false;
      byId('preview-dialog-table').innerHTML = '';
      statusEl.textContent = 'Loading…';
      return;
    }
    const headerAbsIdx =
      Math.max(0, combineConfig.exclude_top_rows) +
      Math.max(0, combineConfig.header_row_no - 1);
    const shown = renderModalTable(null, state.preview.rows, headerAbsIdx, 0, searchVal);
    statusEl.textContent = `Showing ${shown} of ${state.preview.rows.length}${state.preview.has_more ? '+' : ''} rows`;
    loadMoreBtn.hidden = !state.preview.has_more;
    return;
  }

  if (state.kind === 'combine-output') {
    cycleGroup.hidden = true;
    if (!combineOutputPreview || combineOutputPreview.tabs.length === 0) return;
    titleEl.textContent = combineOutputPreview.output_filename;
    metaEl.textContent = `Output Preview · ${combineOutputPreview.total_tabs} tab${combineOutputPreview.total_tabs === 1 ? '' : 's'}`;
    if (combineOutputPreview.warnings.length > 0) {
      warnEl.hidden = false;
      warnEl.textContent = combineOutputPreview.warnings.join(' | ');
    }
    tabsEl.hidden = combineOutputPreview.tabs.length <= 1;
    combineOutputPreview.tabs.forEach((tab, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `preview-tab-pill${idx === state.tabIdx ? ' is-active' : ''}`;
      btn.textContent = tab.tab_name;
      btn.addEventListener('click', () => {
        if (activeModal && activeModal.kind === 'combine-output') {
          activeModal.tabIdx = idx;
          renderActiveModal();
        }
      });
      tabsEl.appendChild(btn);
    });
    const tab = combineOutputPreview.tabs[state.tabIdx] ?? combineOutputPreview.tabs[0];
    const shown = renderModalTable(tab.headers, tab.rows, null, 0, searchVal);
    statusEl.textContent = `Tab '${tab.tab_name}': showing ${shown} sampled row${shown === 1 ? '' : 's'}${tab.has_more ? ' (more in full combine)' : ''}`;
    return;
  }

  if (state.kind === 'split-source') {
    cycleGroup.hidden = true;
    if (!splitSourceFile) return;
    titleEl.textContent = splitSourceFile.name;
    metaEl.textContent = `${formatBytes(splitSourceFile.size)} · ${splitDetectedSheets.length} sheets`;
    tabsEl.hidden = splitDetectedSheets.length <= 1;
    splitDetectedSheets.forEach((s) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `preview-tab-pill${s.name === state.sheetName ? ' is-active' : ''}`;
      btn.textContent = s.name;
      btn.addEventListener('click', () => void loadSplitSourceModalSheet(s.name, state.maxRows));
      tabsEl.appendChild(btn);
    });
    if (!state.preview) {
      loadingEl.hidden = false;
      byId('preview-dialog-table').innerHTML = '';
      statusEl.textContent = 'Loading…';
      return;
    }
    const headerAbsIdx =
      Math.max(0, splitterConfig.exclude_top_rows) +
      Math.max(0, splitterConfig.header_row_no - 1);
    const shown = renderModalTable(null, state.preview.rows, headerAbsIdx, 0, searchVal);
    statusEl.textContent = `Showing ${shown} of ${state.preview.rows.length}${state.preview.has_more ? '+' : ''} rows`;
    loadMoreBtn.hidden = !state.preview.has_more;
    return;
  }

  if (state.kind === 'split-generated') {
    cycleGroup.hidden = true;
    titleEl.textContent = state.filename;
    metaEl.textContent = `Generated Output · ${formatBytes(state.bytes.byteLength)}`;
    tabsEl.hidden = state.sheetNames.length <= 1;
    state.sheetNames.forEach((sn) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `preview-tab-pill${sn === state.sheetName ? ' is-active' : ''}`;
      btn.textContent = sn;
      btn.addEventListener('click', () => void loadSplitGeneratedModalSheet(sn, state.maxRows));
      tabsEl.appendChild(btn);
    });
    if (!state.preview) {
      loadingEl.hidden = false;
      byId('preview-dialog-table').innerHTML = '';
      statusEl.textContent = 'Loading…';
      return;
    }
    const shown = renderModalTable(null, state.preview.rows, 0, 0, searchVal);
    statusEl.textContent = `Showing ${shown} of ${state.preview.rows.length}${state.preview.has_more ? '+' : ''} rows`;
    loadMoreBtn.hidden = !state.preview.has_more;
    return;
  }

  if (state.kind === 'split-output') {
    cycleGroup.hidden = true;
    if (!splitOutputPreview || splitOutputPreview.groups.length === 0) return;
    titleEl.textContent = `Split Output Preview (${splitOutputPreview.total_groups} groups)`;
    metaEl.textContent =
      splitOutputPreview.split_mode === 'ByColumn'
        ? `Target: ${splitOutputPreview.target_sheet}`
        : 'By Sheet';
    if (splitOutputPreview.warnings.length > 0) {
      warnEl.hidden = false;
      warnEl.textContent = splitOutputPreview.warnings.join(' | ');
    }
    tabsEl.hidden = false;
    splitOutputPreview.groups.forEach((g, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `preview-tab-pill${idx === state.tabIdx ? ' is-active' : ''}`;
      btn.textContent = `${g.output_name} (${g.row_count})`;
      btn.addEventListener('click', () => {
        if (activeModal && activeModal.kind === 'split-output') {
          activeModal.tabIdx = idx;
          renderActiveModal();
        }
      });
      tabsEl.appendChild(btn);
    });
    const grp = splitOutputPreview.groups[state.tabIdx] ?? splitOutputPreview.groups[0];
    const shown = renderModalTable(splitOutputPreview.headers, grp.sample_rows, null, 0, searchVal);
    statusEl.textContent = `Group '${grp.group_key}' → ${grp.output_name}: showing ${shown} sample row(s) of ${grp.row_count}`;
  }
}

async function openCombineFilePreviewModal(fileIdx: number, triggerEl: HTMLElement | null): Promise<void> {
  const entry = queuedFiles[fileIdx];
  if (!entry) return;
  byId<HTMLInputElement>('preview-dialog-search').value = '';
  const initialSheet = entry.sheetNames[0] ?? '';
  activeModal = {
    kind: 'combine-file',
    fileIdx,
    sheetName: initialSheet,
    maxRows: 50,
    preview: null,
    lastFocus: triggerEl,
  };
  showPreviewDialog(byId<HTMLDialogElement>('preview-dialog'));
  renderActiveModal();
  await loadCombineFileModalSheet(fileIdx, initialSheet, 50);
}

async function loadCombineFileModalSheet(
  fileIdx: number,
  sheetName: string,
  maxRows: number,
): Promise<void> {
  const entry = queuedFiles[fileIdx];
  if (!entry || !activeModal || activeModal.kind !== 'combine-file') return;
  const cacheKey = `${entry.key}::${sheetName}::${maxRows}`;
  activeModal.fileIdx = fileIdx;
  activeModal.sheetName = sheetName;
  activeModal.maxRows = maxRows;

  const cached = previewCache.get(cacheKey);
  if (cached) {
    activeModal.preview = cached;
    renderActiveModal();
    return;
  }

  activeModal.preview = null;
  renderActiveModal();
  const seq = ++activeModalSeq;
  try {
    const res = await workerClient.request({
      action: 'preview-sheet',
      file: entry.file,
      sheetName,
      maxRows,
      maxCols: 50,
      fastMode: true,
    });
    if (seq !== activeModalSeq || !activeModal || activeModal.kind !== 'combine-file') return;
    if (res.ok && res.action === 'preview-sheet') {
      putPreviewCache(cacheKey, res.preview);
      activeModal.preview = res.preview;
      renderActiveModal();
    }
  } catch (err) {
    if (seq !== activeModalSeq) return;
    byId('preview-dialog-status').textContent = err instanceof Error ? err.message : String(err);
  }
}

async function openSplitSourcePreviewModal(triggerEl: HTMLElement | null): Promise<void> {
  if (!splitSourceFile) return;
  byId<HTMLInputElement>('preview-dialog-search').value = '';
  const sheetName = splitterConfig.target_sheet || splitDetectedSheets[0]?.name || '';
  activeModal = {
    kind: 'split-source',
    sheetName,
    maxRows: 50,
    preview: null,
    lastFocus: triggerEl,
  };
  showPreviewDialog(byId<HTMLDialogElement>('preview-dialog'));
  await loadSplitSourceModalSheet(sheetName, 50);
}

async function loadSplitSourceModalSheet(sheetName: string, maxRows: number): Promise<void> {
  if (!splitSourceFile || !activeModal || activeModal.kind !== 'split-source') return;
  activeModal.sheetName = sheetName;
  activeModal.maxRows = maxRows;
  activeModal.preview = null;
  renderActiveModal();
  const seq = ++activeModalSeq;
  try {
    const res = await workerClient.request({
      action: 'preview-sheet',
      file: splitSourceFile,
      sheetName,
      maxRows,
      maxCols: 50,
      fastMode: true,
    });
    if (seq !== activeModalSeq || !activeModal || activeModal.kind !== 'split-source') return;
    if (res.ok && res.action === 'preview-sheet') {
      activeModal.preview = res.preview;
      renderActiveModal();
    }
  } catch (err) {
    if (seq !== activeModalSeq) return;
    byId('preview-dialog-status').textContent = err instanceof Error ? err.message : String(err);
  }
}

async function openSplitGeneratedPreview(filename: string, triggerEl: HTMLElement | null): Promise<void> {
  if (!splitZipBlob) return;
  byId<HTMLInputElement>('preview-dialog-search').value = '';
  try {
    const zipBytes = new Uint8Array(await splitZipBlob.arrayBuffer());
    const extractRes = await workerClient.request({
      action: 'extract-zip-entry',
      zipBytes,
      filename,
    });
    if (!extractRes.ok || extractRes.action !== 'extract-zip-entry') return;
    const bytes = extractRes.bytes;
    const f = new File([bytes as BlobPart], filename);
    const sheetsRes = await workerClient.request({ action: 'inspect-sheets', file: f });
    const sheetNames =
      sheetsRes.ok && sheetsRes.action === 'inspect-sheets' ? sheetsRes.sheetNames : [];
    const firstSheet = sheetNames[0] === '(CSV)' ? 'CSV' : (sheetNames[0] ?? '');
    activeModal = {
      kind: 'split-generated',
      filename,
      bytes,
      sheetNames,
      sheetName: firstSheet,
      maxRows: 50,
      preview: null,
      lastFocus: triggerEl,
    };
    showPreviewDialog(byId<HTMLDialogElement>('preview-dialog'));
    await loadSplitGeneratedModalSheet(firstSheet, 50);
  } catch (err) {
    setSplitError(err instanceof Error ? err.message : String(err));
  }
}

async function loadSplitGeneratedModalSheet(sheetName: string, maxRows: number): Promise<void> {
  if (!activeModal || activeModal.kind !== 'split-generated') return;
  activeModal.sheetName = sheetName;
  activeModal.maxRows = maxRows;
  activeModal.preview = null;
  renderActiveModal();
  const seq = ++activeModalSeq;
  try {
    const res = await workerClient.request({
      action: 'preview-sheet-bytes',
      filename: activeModal.filename,
      bytes: activeModal.bytes,
      sheetName,
      maxRows,
      maxCols: 50,
      fastMode: true,
    });
    if (seq !== activeModalSeq || !activeModal || activeModal.kind !== 'split-generated') return;
    if (res.ok && res.action === 'preview-sheet') {
      activeModal.preview = res.preview;
      renderActiveModal();
    }
  } catch (err) {
    if (seq !== activeModalSeq) return;
    byId('preview-dialog-status').textContent = err instanceof Error ? err.message : String(err);
  }
}

function openCombineOutputPreviewModal(triggerEl: HTMLElement | null): void {
  if (!combineOutputPreview || combineOutputPreview.tabs.length === 0) return;
  byId<HTMLInputElement>('preview-dialog-search').value = '';
  activeModal = {
    kind: 'combine-output',
    tabIdx: combinePreviewActiveTab,
    lastFocus: triggerEl,
  };
  showPreviewDialog(byId<HTMLDialogElement>('preview-dialog'));
  renderActiveModal();
}

function openSplitOutputPreviewModal(triggerEl: HTMLElement | null): void {
  if (!splitOutputPreview || splitOutputPreview.groups.length === 0) return;
  byId<HTMLInputElement>('preview-dialog-search').value = '';
  activeModal = {
    kind: 'split-output',
    tabIdx: splitPreviewActiveTab,
    lastFocus: triggerEl,
  };
  showPreviewDialog(byId<HTMLDialogElement>('preview-dialog'));
  renderActiveModal();
}

async function openUniqueIdPreviewModal(): Promise<void> {
  if (queuedFiles.length === 0) return;
  const res = await workerClient.request({
    action: 'preview-unique-ids',
    names: queuedFiles.map((f) => f.displayName),
    mode: combineConfig.unique_id_mode ?? 'AutoDistinctTokens',
    tokenIndex: combineConfig.unique_id_token_index ?? 1,
    regexPattern: combineConfig.unique_id_regex ?? '',
  });
  if (!res.ok || res.action !== 'preview-unique-ids') return;

  const errEl = byId('uid-dialog-error');
  const inlineErr = byId('uid-regex-error');
  if (res.result.regex_error) {
    errEl.hidden = false;
    errEl.textContent = res.result.regex_error;
    inlineErr.hidden = false;
    inlineErr.textContent = res.result.regex_error;
  } else {
    errEl.hidden = true;
    inlineErr.hidden = true;
  }

  byId('uid-dialog-meta').textContent = `${res.result.mappings.length} file${res.result.mappings.length === 1 ? '' : 's'}`;
  const tbody = byId('uid-preview-tbody');
  tbody.innerHTML = '';
  for (const m of res.result.mappings) {
    const tr = document.createElement('tr');
    const flags: string[] = [];
    if (m.was_disambiguated) flags.push('deduped');
    if (m.was_truncated) flags.push('truncated 31');
    if (!m.regex_matched) flags.push('no match (stem)');
    const statusHtml =
      flags.length === 0
        ? '<span class="badge-ok">OK</span>'
        : `<span class="badge-warn">${flags.join(', ')}</span>`;
    tr.innerHTML = `<td></td><td></td><td></td><td>${statusHtml}</td>`;
    tr.children[0].textContent = m.filename;
    tr.children[1].textContent = m.unique_id;
    tr.children[2].textContent = m.suggested_tab_name;
    tbody.appendChild(tr);
  }
  showPreviewDialog(byId<HTMLDialogElement>('uid-preview-dialog'));
}

async function openSplitGroupsPreviewModal(): Promise<void> {
  if (!splitSourceFile) return;
  await refreshSplitOutputPreview();
  if (!splitOutputPreview) return;
  const p = splitOutputPreview;
  byId('split-groups-meta').textContent = `${p.total_groups} group${p.total_groups === 1 ? '' : 's'}`;
  const warnEl = byId('split-groups-warnings');
  if (p.warnings.length > 0) {
    warnEl.hidden = false;
    warnEl.textContent = p.warnings.join(' | ');
  } else {
    warnEl.hidden = true;
  }
  const tbody = byId('split-groups-tbody');
  tbody.innerHTML = '';
  for (const g of p.groups) {
    const notes: string[] = [];
    if (g.was_truncated) notes.push('truncated 31');
    if (g.was_deduplicated) notes.push('deduped');
    const tr = document.createElement('tr');
    tr.innerHTML = `<td></td><td></td><td></td><td>${notes.length === 0 ? '<span class="badge-ok">OK</span>' : `<span class="badge-warn">${notes.join(', ')}</span>`}</td>`;
    tr.children[0].textContent = g.group_key;
    tr.children[1].textContent = g.output_name;
    tr.children[2].textContent = g.row_count.toLocaleString();
    tbody.appendChild(tr);
  }
  byId('split-groups-blank-note').textContent =
    p.blank_row_count > 0 ? `${p.blank_row_count} row(s) had blank key column(s)` : 'No blank keys detected';
  showPreviewDialog(byId<HTMLDialogElement>('split-groups-dialog'));
}

// --- Filters (E9) & Columns (E10) Modals ---
const FILTER_OPERATORS: [RowFilterOperator, string][] = [
  ['Equals', '='],
  ['NotEquals', '≠'],
  ['Contains', 'contains'],
  ['NotContains', 'does not contain'],
  ['StartsWith', 'starts with'],
  ['EndsWith', 'ends with'],
  ['IsEmpty', 'is empty'],
  ['IsNotEmpty', 'is not empty'],
  ['GreaterThan', '>'],
  ['LessThan', '<'],
  ['GreaterOrEqual', '>='],
  ['LessOrEqual', '<='],
];

function discoveredHeadersForScope(scope: 'combine' | 'split'): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  const push = (h: string) => {
    const t = h.trim();
    if (!t || seen.has(t.toLowerCase())) return;
    seen.add(t.toLowerCase());
    out.push(t);
  };
  if (scope === 'combine') {
    for (const f of queuedFiles) for (const h of f.headers) push(h);
  } else if (splitPreview) {
    const hdrIdx =
      Math.max(0, splitterConfig.exclude_top_rows) +
      Math.max(0, splitterConfig.header_row_no - 1);
    for (const h of splitPreview.rows[hdrIdx] ?? []) push(h);
  }
  return out;
}

function renderFiltersDraft(): void {
  const container = byId('filters-rules-list');
  container.innerHTML = '';
  const headers = discoveredHeadersForScope(activeRulesScope);
  if (draftFilters.length === 0) {
    container.innerHTML = '<div class="field-hint">No filters configured. Click "Add Filter" to add one or more conditions.</div>';
    return;
  }
  draftFilters.forEach((rule, idx) => {
    const row = document.createElement('div');
    row.className = 'rule-row';

    const colInput = document.createElement('input');
    colInput.type = 'text';
    colInput.className = 'text-input select-sm';
    colInput.placeholder = headers[0] ?? 'Column name or A';
    colInput.value = rule.column;
    colInput.setAttribute('list', 'hdr-datalist');
    colInput.addEventListener('input', () => {
      rule.column = colInput.value;
    });

    const opSel = document.createElement('select');
    opSel.className = 'select-input select-sm';
    for (const [val, label] of FILTER_OPERATORS) {
      const opt = document.createElement('option');
      opt.value = val;
      opt.textContent = label;
      if (val === rule.operator) opt.selected = true;
      opSel.appendChild(opt);
    }

    const valInput = document.createElement('input');
    valInput.type = 'text';
    valInput.className = 'text-input select-sm';
    valInput.placeholder = 'Value';
    valInput.value = rule.value;
    valInput.disabled = rule.operator === 'IsEmpty' || rule.operator === 'IsNotEmpty';
    valInput.addEventListener('input', () => {
      rule.value = valInput.value;
    });

    opSel.addEventListener('change', () => {
      rule.operator = opSel.value as RowFilterOperator;
      valInput.disabled = rule.operator === 'IsEmpty' || rule.operator === 'IsNotEmpty';
    });

    const csLabel = document.createElement('label');
    csLabel.className = 'check-item';
    csLabel.title = 'Case sensitive';
    const csCb = document.createElement('input');
    csCb.type = 'checkbox';
    csCb.checked = rule.case_sensitive;
    csCb.addEventListener('change', () => {
      rule.case_sensitive = csCb.checked;
    });
    const csSpan = document.createElement('span');
    csSpan.textContent = 'Aa';
    csLabel.append(csCb, csSpan);

    const rmBtn = document.createElement('button');
    rmBtn.type = 'button';
    rmBtn.className = 'icon-btn';
    rmBtn.innerHTML = icons.close;
    rmBtn.addEventListener('click', () => {
      draftFilters.splice(idx, 1);
      renderFiltersDraft();
    });

    row.append(colInput, opSel, valInput, csLabel, rmBtn);
    container.appendChild(row);
  });
}

function openFiltersModal(scope: 'combine' | 'split'): void {
  activeRulesScope = scope;
  const cfg = scope === 'combine' ? combineConfig : splitterConfig;
  draftFilters = structuredClone(cfg.row_filters ?? []);
  byId('filters-dialog-scope').textContent = scope === 'combine' ? 'Combiner' : 'Splitter';
  document.querySelectorAll<HTMLInputElement>('input[name="modal-filter-logic"]').forEach((r) => {
    r.checked = r.value === (cfg.row_filter_logic ?? 'And');
  });
  renderFiltersDraft();
  showPreviewDialog(byId<HTMLDialogElement>('filters-dialog'));
}

function openColumnsModal(scope: 'combine' | 'split'): void {
  activeRulesScope = scope;
  const cfg = scope === 'combine' ? combineConfig : splitterConfig;
  byId('columns-dialog-scope').textContent = scope === 'combine' ? 'Combiner' : 'Splitter';
  const existing = new Map(
    (cfg.column_rules ?? []).map((r) => [r.source_name.toLowerCase(), r]),
  );
  const headers = discoveredHeadersForScope(scope);
  draftColumnRules = headers.map((h) => {
    const prev = existing.get(h.toLowerCase());
    return prev ? structuredClone(prev) : { source_name: h, rename_to: '', drop: false };
  });
  const container = byId('columns-rules-list');
  container.innerHTML = '';
  if (draftColumnRules.length === 0) {
    container.innerHTML = '<div class="field-hint">Load files with headers first to rename or drop columns.</div>';
  } else {
    draftColumnRules.forEach((rule) => {
      const row = document.createElement('div');
      row.className = 'col-rule-row';
      const keepCb = document.createElement('input');
      keepCb.type = 'checkbox';
      keepCb.checked = !rule.drop;
      keepCb.title = 'Keep column';
      const nameSpan = document.createElement('span');
      nameSpan.className = 'meta-mono';
      nameSpan.textContent = rule.source_name;
      const renameInput = document.createElement('input');
      renameInput.type = 'text';
      renameInput.className = 'text-input select-sm';
      renameInput.placeholder = 'Rename to (optional)';
      renameInput.value = rule.rename_to;
      renameInput.disabled = rule.drop;
      keepCb.addEventListener('change', () => {
        rule.drop = !keepCb.checked;
        renameInput.disabled = rule.drop;
      });
      renameInput.addEventListener('input', () => {
        rule.rename_to = renameInput.value;
      });
      row.append(keepCb, nameSpan, renameInput);
      container.appendChild(row);
    });
  }
  showPreviewDialog(byId<HTMLDialogElement>('columns-dialog'));
}

// --- Saved Presets (E5) ---
function loadPresets<T>(key: string): ConfigPreset<T>[] {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function savePresets<T>(key: string, list: ConfigPreset<T>[]): void {
  try {
    localStorage.setItem(key, JSON.stringify(list));
  } catch {
    // ignore quota errors
  }
}

function renderPresetSelect(
  selectId: string,
  deleteBtnId: string,
  key: string,
): void {
  const sel = byId<HTMLSelectElement>(selectId);
  const current = sel.value;
  const presets = loadPresets(key);
  sel.innerHTML = '<option value="">Presets…</option>';
  for (const p of presets) {
    const opt = document.createElement('option');
    opt.value = p.name;
    opt.textContent = p.name;
    if (p.name === current) opt.selected = true;
    sel.appendChild(opt);
  }
  byId<HTMLButtonElement>(deleteBtnId).disabled = !sel.value;
}

function wireEvents(): void {
  // Navigation tabs
  document.querySelectorAll<HTMLButtonElement>('.nav-tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      const tab = btn.dataset.tab as TabId | undefined;
      if (tab) switchTab(tab);
    });
  });

  window.addEventListener('hashchange', () => {
    switchTab(readTabFromHash(), false);
  });

  // Combiner file & folder inputs
  const combineFileInput = byId<HTMLInputElement>('input-combine-files');
  const combineFolderInput = byId<HTMLInputElement>('input-combine-folder');
  const combineDropzone = byId('combine-dropzone');

  byId('btn-add-files').addEventListener('click', (e) => {
    e.stopPropagation();
    if (!isCombining) combineFileInput.click();
  });

  byId('btn-add-folder').addEventListener('click', (e) => {
    e.stopPropagation();
    if (!isCombining) combineFolderInput.click();
  });

  combineDropzone.addEventListener('click', () => {
    if (!isCombining) combineFileInput.click();
  });

  combineDropzone.addEventListener('keydown', (e) => {
    if ((e.key === 'Enter' || e.key === ' ') && !isCombining) {
      e.preventDefault();
      combineFileInput.click();
    }
  });

  combineFileInput.addEventListener('change', () => {
    if (combineFileInput.files) {
      void addCombineFiles(Array.from(combineFileInput.files));
      combineFileInput.value = '';
    }
  });

  combineFolderInput.addEventListener('change', () => {
    if (combineFolderInput.files) {
      void addCombineFiles(Array.from(combineFolderInput.files));
      combineFolderInput.value = '';
    }
  });

  combineDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    if (!isCombining) combineDropzone.classList.add('is-dragover');
  });

  combineDropzone.addEventListener('dragleave', () => {
    combineDropzone.classList.remove('is-dragover');
  });

  combineDropzone.addEventListener('drop', async (e) => {
    e.preventDefault();
    combineDropzone.classList.remove('is-dragover');
    if (isCombining || !e.dataTransfer) return;
    const files = await collectDroppedFiles(e.dataTransfer);
    void addCombineFiles(files);
  });

  // Queue clear (ordering is manual mouse drag-to-reorder only — E4)
  byId('btn-clear-files').addEventListener('click', () => {
    if (isCombining) return;
    queuedFiles.length = 0;
    queuedKeys.clear();
    previewCache.clear();
    selectedFileIdx = null;
    allUniqueSheets = [];
    revokeCombineOutput();
    setCombineError(null);
    refreshSheetInventory();
    renderCombineQueue();
    void refreshSuggestedCombineFilename();
    scheduleCombineOutputPreview();
  });

  // Fixed Top-Right Output Preview Cards (#2 & S3)
  byId('combine-output-preview-card').addEventListener('click', (e) => {
    if ((e.target as HTMLElement).closest('input, button')) return;
    openCombineOutputPreviewModal(byId('combine-output-preview-card'));
  });
  byId('btn-expand-combine-preview').addEventListener('click', (e) => {
    e.stopPropagation();
    openCombineOutputPreviewModal(byId('btn-expand-combine-preview'));
  });
  byId<HTMLInputElement>('cfg-preview-rows-per-file').addEventListener('change', (e) => {
    const inp = e.target as HTMLInputElement;
    combineConfig.preview_rows_per_file = clampInt(inp.value, 1, 50, 5);
    inp.value = String(combineConfig.preview_rows_per_file);
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  byId('split-output-preview-card').addEventListener('click', (e) => {
    if ((e.target as HTMLElement).closest('input, button')) return;
    openSplitOutputPreviewModal(byId('split-output-preview-card'));
  });
  byId('btn-expand-split-preview').addEventListener('click', (e) => {
    e.stopPropagation();
    openSplitOutputPreviewModal(byId('btn-expand-split-preview'));
  });
  byId<HTMLInputElement>('cfg-split-preview-rows').addEventListener('change', (e) => {
    const inp = e.target as HTMLInputElement;
    splitterConfig.preview_rows_per_group = clampInt(inp.value, 1, 25, 5);
    inp.value = String(splitterConfig.preview_rows_per_group);
    saveSplitterConfig();
    scheduleSplitOutputPreview();
  });

  // Combiner settings
  byId<HTMLInputElement>('cfg-output-filename').addEventListener('input', (e) => {
    const val = (e.target as HTMLInputElement).value;
    combineConfig.output_filename = val;
    outputFilenameIsCustom = val.trim().length > 0;
    saveCombineConfig();
  });
  byId('btn-reset-filename-auto').addEventListener('click', () => {
    outputFilenameIsCustom = false;
    void refreshSuggestedCombineFilename();
    saveCombineConfig();
  });

  byId<HTMLInputElement>('cfg-combined-sheet-name').addEventListener('input', (e) => {
    combineConfig.combined_sheet_name = (e.target as HTMLInputElement).value;
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  byId<HTMLInputElement>('cfg-sheet-selector').addEventListener('input', (e) => {
    combineConfig.sheet_selector = (e.target as HTMLInputElement).value;
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  byId<HTMLInputElement>('cfg-exclude-top-rows').addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement;
    combineConfig.exclude_top_rows = clampInt(input.value, 0, 1000, 0);
    input.value = String(combineConfig.exclude_top_rows);
    saveCombineConfig();
    void reinspectAllCombineHeaders();
    scheduleCombineOutputPreview();
  });

  byId<HTMLInputElement>('cfg-exclude-bottom-rows').addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement;
    combineConfig.exclude_bottom_rows = clampInt(input.value, 0, 1000, 0);
    input.value = String(combineConfig.exclude_bottom_rows);
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  byId<HTMLInputElement>('cfg-header-row-no').addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement;
    combineConfig.header_row_no = clampInt(input.value, 1, 1000, 1);
    input.value = String(combineConfig.header_row_no);
    saveCombineConfig();
    void reinspectAllCombineHeaders();
    scheduleCombineOutputPreview();
  });

  document.querySelectorAll<HTMLInputElement>('input[name="combine-format"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.output_format = r.value as OutputFormat;
        updateCombineConditionalFields();
        saveCombineConfig();
        void refreshSuggestedCombineFilename();
        scheduleCombineOutputPreview();
      }
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="output-layout"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.output_layout = r.value as CombineOutputLayout;
        updateCombineConditionalFields();
        saveCombineConfig();
        scheduleCombineOutputPreview();
      }
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="sep-tabs-grouping"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.separate_tabs_grouping = r.value as SeparateTabsGrouping;
        saveCombineConfig();
        scheduleCombineOutputPreview();
      }
    });
  });

  byId<HTMLSelectElement>('cfg-uid-mode').addEventListener('change', (e) => {
    combineConfig.unique_id_mode = (e.target as HTMLSelectElement).value as UniqueIdMode;
    updateCombineConditionalFields();
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });
  byId<HTMLInputElement>('cfg-uid-column-name').addEventListener('input', (e) => {
    combineConfig.unique_id_column_name = (e.target as HTMLInputElement).value;
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });
  byId<HTMLInputElement>('cfg-uid-token-index').addEventListener('change', (e) => {
    const inp = e.target as HTMLInputElement;
    combineConfig.unique_id_token_index = clampInt(inp.value, -50, 50, 1);
    inp.value = String(combineConfig.unique_id_token_index);
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });
  byId<HTMLInputElement>('cfg-uid-regex').addEventListener('input', (e) => {
    combineConfig.unique_id_regex = (e.target as HTMLInputElement).value;
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });
  byId('btn-preview-unique-ids').addEventListener('click', () => void openUniqueIdPreviewModal());

  byId('btn-open-combine-filters').addEventListener('click', () => openFiltersModal('combine'));
  byId('btn-open-combine-columns').addEventListener('click', () => openColumnsModal('combine'));

  document.querySelectorAll<HTMLInputElement>('input[name="sheet-mode"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (!r.checked) return;
      if (r.value === 'FirstOnly') combineConfig.sheet_mode = 'FirstOnly';
      else if (r.value === 'AllSheets') combineConfig.sheet_mode = 'AllSheets';
      else combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
      updateCombineConditionalFields();
      saveCombineConfig();
      scheduleCombineOutputPreview();
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="alignment"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.alignment_strategy = r.value as AlignmentStrategy;
        saveCombineConfig();
        scheduleCombineOutputPreview();
      }
    });
  });

  byId('btn-combine-check-all').addEventListener('click', () => {
    for (const s of allUniqueSheets) selectedSheetsSet.add(s);
    combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
    renderCombineSheetCheckboxes();
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  byId('btn-combine-uncheck-all').addEventListener('click', () => {
    selectedSheetsSet.clear();
    combineConfig.sheet_mode = { SelectedSubset: [] };
    renderCombineSheetCheckboxes();
    saveCombineConfig();
    scheduleCombineOutputPreview();
  });

  const combineCheckMap: [string, keyof AppConfig][] = [
    ['cfg-add-source-file', 'add_source_column'],
    ['cfg-add-source-sheet', 'add_source_sheet_column'],
    ['cfg-add-unique-id', 'add_unique_id_column'],
    ['cfg-use-uid-tabs', 'use_unique_id_for_tab_names'],
    ['cfg-combine-index-sheet', 'add_index_sheet'],
    ['cfg-trim-whitespace', 'trim_whitespace'],
    ['cfg-skip-empty-rows', 'skip_empty_rows'],
    ['cfg-deduplicate-rows', 'deduplicate_rows'],
    ['cfg-style-headers', 'style_headers'],
    ['cfg-warn-mismatch', 'warn_on_mismatched_columns'],
    ['cfg-auto-download-combine', 'auto_open_output'],
    ['cfg-parse-csv-types', 'parse_csv_types'],
    ['cfg-only-no-leading-zeros', 'only_convert_columns_without_leading_zeros'],
  ];

  for (const [elId, prop] of combineCheckMap) {
    byId<HTMLInputElement>(elId).addEventListener('change', (e) => {
      (combineConfig[prop] as boolean) = (e.target as HTMLInputElement).checked;
      updateCombineConditionalFields();
      saveCombineConfig();
      scheduleCombineOutputPreview();
    });
  }

  // Presets (E5) — Combiner
  byId('btn-save-combine-preset').addEventListener('click', () => {
    const name = window.prompt('Preset name:');
    if (!name || !name.trim()) return;
    const clean = name.trim();
    const list = loadPresets<AppConfig>(STORAGE_COMBINE_PRESETS_KEY).filter(
      (p) => p.name.toLowerCase() !== clean.toLowerCase(),
    );
    const savedCfg = { ...structuredClone(combineConfig) };
    if (!outputFilenameIsCustom) savedCfg.output_filename = defaultCombineConfig.output_filename;
    list.push({ name: clean, version: 1, config: savedCfg });
    savePresets(STORAGE_COMBINE_PRESETS_KEY, list);
    renderPresetSelect('combine-preset-select', 'btn-delete-combine-preset', STORAGE_COMBINE_PRESETS_KEY);
    byId<HTMLSelectElement>('combine-preset-select').value = clean;
    byId<HTMLButtonElement>('btn-delete-combine-preset').disabled = false;
  });
  byId<HTMLSelectElement>('combine-preset-select').addEventListener('change', (e) => {
    const name = (e.target as HTMLSelectElement).value;
    byId<HTMLButtonElement>('btn-delete-combine-preset').disabled = !name;
    if (!name) return;
    const found = loadPresets<AppConfig>(STORAGE_COMBINE_PRESETS_KEY).find((p) => p.name === name);
    if (found) {
      combineConfig = { ...structuredClone(defaultCombineConfig), ...structuredClone(found.config) };
      outputFilenameIsCustom = !isDefaultCombineFilename(combineConfig.output_filename);
      syncCombineFormFromConfig();
      saveCombineConfig();
      scheduleCombineOutputPreview();
    }
  });
  byId('btn-delete-combine-preset').addEventListener('click', () => {
    const sel = byId<HTMLSelectElement>('combine-preset-select');
    if (!sel.value) return;
    const list = loadPresets<AppConfig>(STORAGE_COMBINE_PRESETS_KEY).filter((p) => p.name !== sel.value);
    savePresets(STORAGE_COMBINE_PRESETS_KEY, list);
    sel.value = '';
    renderPresetSelect('combine-preset-select', 'btn-delete-combine-preset', STORAGE_COMBINE_PRESETS_KEY);
  });

  byId('btn-reset-combine-cfg').addEventListener('click', () => {
    if (isCombining) return;
    combineConfig = structuredClone(defaultCombineConfig);
    selectedSheetsSet.clear();
    syncCombineFormFromConfig();
    renderCombineSheetCheckboxes();
    saveCombineConfig();
  });

  byId('btn-run-combine').addEventListener('click', () => void startCombine());
  byId('btn-run-combine-save').addEventListener('click', async () => {
    if (queuedFiles.length === 0 || isCombining) return;
    const isCsv = combineConfig.output_format === 'Csv';
    const handle = await pickSaveHandle(
      resolveSuggestedCombineName(),
      isCsv ? 'CSV Spreadsheet' : 'Excel Workbook',
      isCsv
        ? 'text/csv'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      isCsv ? '.csv' : '.xlsx',
    );
    if (handle) void startCombine(handle);
  });
  byId('btn-stop-combine').addEventListener('click', () => {
    if (isCombining) {
      byId('combine-status').textContent = 'Stopping combination…';
      workerClient.cancelAllAndReset();
    }
  });
  byId('btn-download-combined').addEventListener('click', () => {
    if (combineOutputBlob && combineOutputFilename) {
      triggerBlobDownload(combineOutputBlob, combineOutputFilename);
    }
  });
  byId('btn-clear-combine-log').addEventListener('click', () => {
    combineLogs = [];
    renderCombineLogs();
  });

  // Splitter file input & dropzone
  const splitInput = byId<HTMLInputElement>('input-split-file');
  const splitDropzone = byId('split-dropzone');

  byId('btn-browse-split').addEventListener('click', (e) => {
    e.stopPropagation();
    if (!isSplitting) splitInput.click();
  });

  byId('btn-clear-split').addEventListener('click', (e) => {
    e.stopPropagation();
    if (isSplitting) return;
    splitSourceFile = null;
    splitDetectedSheets = [];
    splitSelectedSheets.clear();
    splitPreview = null;
    byId<HTMLSelectElement>('cfg-split-target-sheet').innerHTML = '';
    revokeSplitOutputs();
    setSplitError(null);
    byId('split-source-meta').textContent = 'No file selected';
    byId('split-status').textContent = 'Select an Excel or CSV file to split.';
    renderSplitSheets();
    renderSplitPreviewAndColumns();
    updateSplitModeUI();
  });

  splitDropzone.addEventListener('click', () => {
    if (!isSplitting) splitInput.click();
  });

  splitDropzone.addEventListener('keydown', (e) => {
    if ((e.key === 'Enter' || e.key === ' ') && !isSplitting) {
      e.preventDefault();
      splitInput.click();
    }
  });

  splitInput.addEventListener('change', () => {
    const file = splitInput.files?.[0];
    if (file) {
      void setSplitSource(file);
      splitInput.value = '';
    }
  });

  splitDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    if (!isSplitting) splitDropzone.classList.add('is-dragover');
  });

  splitDropzone.addEventListener('dragleave', () => {
    splitDropzone.classList.remove('is-dragover');
  });

  splitDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    splitDropzone.classList.remove('is-dragover');
    if (isSplitting) return;
    const file = e.dataTransfer?.files?.[0];
    if (file) void setSplitSource(file);
  });

  byId('btn-split-select-all').addEventListener('click', () => {
    for (const s of splitDetectedSheets) splitSelectedSheets.add(s.name);
    renderSplitSheets();
  });

  byId('btn-split-deselect-all').addEventListener('click', () => {
    splitSelectedSheets.clear();
    renderSplitSheets();
  });

  // Theme switcher
  document.querySelectorAll<HTMLButtonElement>('[data-theme-choice]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const choice = btn.dataset.themeChoice as ThemeChoice;
      if (choice === 'auto' || choice === 'light' || choice === 'dark') {
        applyThemeChoice(choice, true);
      }
    });
  });

  // Splitter settings
  document.querySelectorAll<HTMLInputElement>('input[name="split-mode"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        splitterConfig.split_mode = r.value as SplitMode;
        saveSplitterConfig();
        updateSplitModeUI();
      }
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="col-split-output"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        splitterConfig.column_split_output = r.value as ColumnSplitOutput;
        saveSplitterConfig();
        updateSplitModeUI();
      }
    });
  });

  byId<HTMLSelectElement>('cfg-split-target-sheet').addEventListener('change', (e) => {
    splitterConfig.target_sheet = (e.target as HTMLSelectElement).value;
    saveSplitterConfig();
    void refreshSplitPreview();
  });

  byId<HTMLSelectElement>('cfg-split-column-select').addEventListener('change', (e) => {
    const val = (e.target as HTMLSelectElement).value;
    splitterConfig.split_column = val;
    byId<HTMLInputElement>('cfg-split-column').value = val;
    saveSplitterConfig();
  });

  byId<HTMLInputElement>('cfg-split-column').addEventListener('input', (e) => {
    splitterConfig.split_column = (e.target as HTMLInputElement).value;
    saveSplitterConfig();
    renderSplitPreviewAndColumns();
  });

  byId<HTMLInputElement>('cfg-split-exclude-top-rows').addEventListener('input', (e) => {
    const n = parseInt((e.target as HTMLInputElement).value, 10);
    splitterConfig.exclude_top_rows = Number.isFinite(n) && n >= 0 ? n : 0;
    saveSplitterConfig();
    renderSplitPreviewAndColumns();
  });

  byId<HTMLInputElement>('cfg-split-header-row-no').addEventListener('input', (e) => {
    const n = parseInt((e.target as HTMLInputElement).value, 10);
    splitterConfig.header_row_no = Number.isFinite(n) && n >= 1 ? n : 1;
    saveSplitterConfig();
    renderSplitPreviewAndColumns();
  });

  document.querySelectorAll<HTMLInputElement>('input[name="split-format"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        splitterConfig.output_format = r.value as OutputFormat;
        saveSplitterConfig();
      }
    });
  });

  byId<HTMLInputElement>('cfg-split-template').addEventListener('input', (e) => {
    splitterConfig.filename_template = (e.target as HTMLInputElement).value;
    saveSplitterConfig();
  });

  const splitCheckMap: [string, keyof SplitterConfig][] = [
    ['cfg-split-index-sheet', 'add_index_sheet'],
    ['cfg-split-style-headers', 'style_headers'],
    ['cfg-split-skip-empty', 'skip_empty_rows'],
    ['cfg-split-trim', 'trim_whitespace'],
    ['cfg-split-auto-download', 'auto_open_output'],
    ['cfg-split-parse-csv-types', 'parse_csv_types'],
    ['cfg-split-only-no-leading-zeros', 'only_convert_columns_without_leading_zeros'],
  ];

  for (const [elId, prop] of splitCheckMap) {
    byId<HTMLInputElement>(elId).addEventListener('change', (e) => {
      (splitterConfig[prop] as boolean) = (e.target as HTMLInputElement).checked;
      updateSplitModeUI();
      saveSplitterConfig();
      scheduleSplitOutputPreview();
    });
  }

  byId('btn-preview-split-source').addEventListener('click', (e) => {
    e.stopPropagation();
    void openSplitSourcePreviewModal(byId('btn-preview-split-source'));
  });
  byId('btn-preview-split-groups').addEventListener('click', () => void openSplitGroupsPreviewModal());
  byId<HTMLInputElement>('cfg-split-key-sep').addEventListener('input', (e) => {
    splitterConfig.split_key_separator = (e.target as HTMLInputElement).value;
    saveSplitterConfig();
    scheduleSplitOutputPreview();
  });
  byId<HTMLSelectElement>('cfg-split-blank-mode').addEventListener('change', (e) => {
    splitterConfig.blank_key_mode = (e.target as HTMLSelectElement).value as BlankKeyMode;
    splitterConfig.skip_blank_split_keys = splitterConfig.blank_key_mode !== 'GroupAsBlank';
    saveSplitterConfig();
    scheduleSplitOutputPreview();
  });
  byId<HTMLInputElement>('cfg-split-exclude-bottom-rows').addEventListener('change', (e) => {
    const inp = e.target as HTMLInputElement;
    splitterConfig.exclude_bottom_rows = clampInt(inp.value, 0, 1000, 0);
    inp.value = String(splitterConfig.exclude_bottom_rows);
    saveSplitterConfig();
    scheduleSplitOutputPreview();
  });
  byId<HTMLSelectElement>('cfg-split-template-preset').addEventListener('change', (e) => {
    const sel = e.target as HTMLSelectElement;
    if (!sel.value) return;
    splitterConfig.filename_template = sel.value;
    byId<HTMLInputElement>('cfg-split-template').value = sel.value;
    sel.value = '';
    saveSplitterConfig();
    scheduleSplitOutputPreview();
  });
  byId('btn-open-split-filters').addEventListener('click', () => openFiltersModal('split'));
  byId('btn-open-split-columns').addEventListener('click', () => openColumnsModal('split'));

  // Presets (E5) — Splitter
  byId('btn-save-split-preset').addEventListener('click', () => {
    const name = window.prompt('Preset name:');
    if (!name || !name.trim()) return;
    const clean = name.trim();
    const list = loadPresets<SplitterConfig>(STORAGE_SPLIT_PRESETS_KEY).filter(
      (p) => p.name.toLowerCase() !== clean.toLowerCase(),
    );
    list.push({ name: clean, version: 1, config: structuredClone(splitterConfig) });
    savePresets(STORAGE_SPLIT_PRESETS_KEY, list);
    renderPresetSelect('split-preset-select', 'btn-delete-split-preset', STORAGE_SPLIT_PRESETS_KEY);
    byId<HTMLSelectElement>('split-preset-select').value = clean;
    byId<HTMLButtonElement>('btn-delete-split-preset').disabled = false;
  });
  byId<HTMLSelectElement>('split-preset-select').addEventListener('change', (e) => {
    const name = (e.target as HTMLSelectElement).value;
    byId<HTMLButtonElement>('btn-delete-split-preset').disabled = !name;
    if (!name) return;
    const found = loadPresets<SplitterConfig>(STORAGE_SPLIT_PRESETS_KEY).find((p) => p.name === name);
    if (found) {
      splitterConfig = { ...structuredClone(defaultSplitterConfig), ...structuredClone(found.config) };
      syncSplitFormFromConfig();
      saveSplitterConfig();
      scheduleSplitOutputPreview();
    }
  });
  byId('btn-delete-split-preset').addEventListener('click', () => {
    const sel = byId<HTMLSelectElement>('split-preset-select');
    if (!sel.value) return;
    const list = loadPresets<SplitterConfig>(STORAGE_SPLIT_PRESETS_KEY).filter((p) => p.name !== sel.value);
    savePresets(STORAGE_SPLIT_PRESETS_KEY, list);
    sel.value = '';
    renderPresetSelect('split-preset-select', 'btn-delete-split-preset', STORAGE_SPLIT_PRESETS_KEY);
  });

  // Preview Dialog controls & keyboard cycling (ArrowUp/ArrowDown files, ArrowLeft/ArrowRight tabs)
  const previewDialog = byId<HTMLDialogElement>('preview-dialog');
  const closePreviewDialog = () => {
    const restore = activeModal?.lastFocus;
    activeModal = null;
    if (previewDialog.open) previewDialog.close();
    restore?.focus();
  };
  byId('btn-close-preview-dialog').addEventListener('click', closePreviewDialog);
  previewDialog.addEventListener('click', (e) => {
    if (e.target === previewDialog) closePreviewDialog();
  });
  previewDialog.addEventListener('close', () => {
    const restore = activeModal?.lastFocus;
    activeModal = null;
    restore?.focus();
  });
  byId<HTMLInputElement>('preview-dialog-search').addEventListener('input', () => renderActiveModal());
  byId('btn-preview-prev-file').addEventListener('click', () => {
    if (activeModal?.kind === 'combine-file' && activeModal.fileIdx > 0) {
      const nextIdx = activeModal.fileIdx - 1;
      void loadCombineFileModalSheet(nextIdx, queuedFiles[nextIdx]?.sheetNames[0] ?? '', 50);
    }
  });
  byId('btn-preview-next-file').addEventListener('click', () => {
    if (activeModal?.kind === 'combine-file' && activeModal.fileIdx + 1 < queuedFiles.length) {
      const nextIdx = activeModal.fileIdx + 1;
      void loadCombineFileModalSheet(nextIdx, queuedFiles[nextIdx]?.sheetNames[0] ?? '', 50);
    }
  });
  byId('btn-preview-load-more').addEventListener('click', () => {
    if (!activeModal) return;
    if (activeModal.kind === 'combine-file') {
      void loadCombineFileModalSheet(activeModal.fileIdx, activeModal.sheetName, 200);
    } else if (activeModal.kind === 'split-source') {
      void loadSplitSourceModalSheet(activeModal.sheetName, 200);
    } else if (activeModal.kind === 'split-generated') {
      void loadSplitGeneratedModalSheet(activeModal.sheetName, 200);
    }
  });

  // Sub-dialog close/save buttons
  const uidDlg = byId<HTMLDialogElement>('uid-preview-dialog');
  byId('btn-close-uid-dialog').addEventListener('click', () => uidDlg.close());
  byId('btn-done-uid-dialog').addEventListener('click', () => uidDlg.close());
  uidDlg.addEventListener('click', (e) => { if (e.target === uidDlg) uidDlg.close(); });

  const grpDlg = byId<HTMLDialogElement>('split-groups-dialog');
  byId('btn-close-split-groups-dialog').addEventListener('click', () => grpDlg.close());
  byId('btn-done-split-groups-dialog').addEventListener('click', () => grpDlg.close());
  grpDlg.addEventListener('click', (e) => { if (e.target === grpDlg) grpDlg.close(); });

  const fltDlg = byId<HTMLDialogElement>('filters-dialog');
  byId('btn-close-filters-dialog').addEventListener('click', () => fltDlg.close());
  fltDlg.addEventListener('click', (e) => { if (e.target === fltDlg) fltDlg.close(); });
  byId('btn-add-filter-rule').addEventListener('click', () => {
    draftFilters.push({ column: '', operator: 'Equals', value: '', case_sensitive: false });
    renderFiltersDraft();
  });
  byId('btn-save-filters-dialog').addEventListener('click', () => {
    const logic = (document.querySelector<HTMLInputElement>('input[name="modal-filter-logic"]:checked')?.value ?? 'And') as RowFilterLogic;
    if (activeRulesScope === 'combine') {
      combineConfig.row_filters = draftFilters.filter((r) => r.column.trim());
      combineConfig.row_filter_logic = logic;
      saveCombineConfig();
      scheduleCombineOutputPreview();
    } else {
      splitterConfig.row_filters = draftFilters.filter((r) => r.column.trim());
      splitterConfig.row_filter_logic = logic;
      saveSplitterConfig();
      scheduleSplitOutputPreview();
    }
    updateRuleButtonLabels();
    fltDlg.close();
  });

  const colDlg = byId<HTMLDialogElement>('columns-dialog');
  byId('btn-close-columns-dialog').addEventListener('click', () => colDlg.close());
  colDlg.addEventListener('click', (e) => { if (e.target === colDlg) colDlg.close(); });
  byId('btn-clear-column-rules').addEventListener('click', () => {
    draftColumnRules = draftColumnRules.map((r) => ({ ...r, rename_to: '', drop: false }));
    openColumnsModal(activeRulesScope);
  });
  byId('btn-save-columns-dialog').addEventListener('click', () => {
    const cleaned = draftColumnRules.filter((r) => r.drop || r.rename_to.trim());
    if (activeRulesScope === 'combine') {
      combineConfig.column_rules = cleaned;
      saveCombineConfig();
      scheduleCombineOutputPreview();
    } else {
      splitterConfig.column_rules = cleaned;
      saveSplitterConfig();
      scheduleSplitOutputPreview();
    }
    updateRuleButtonLabels();
    colDlg.close();
  });

  // Global keyboard shortcuts (E6 — NO keyboard Move Up/Down for queue rows!)
  window.addEventListener('keydown', (e) => {
    if (previewDialog.open && activeModal) {
      if (e.key === 'ArrowUp' && activeModal.kind === 'combine-file') {
        e.preventDefault();
        if (activeModal.fileIdx > 0) {
          const nextIdx = activeModal.fileIdx - 1;
          void loadCombineFileModalSheet(nextIdx, queuedFiles[nextIdx]?.sheetNames[0] ?? '', 50);
        }
        return;
      }
      if (e.key === 'ArrowDown' && activeModal.kind === 'combine-file') {
        e.preventDefault();
        if (activeModal.fileIdx + 1 < queuedFiles.length) {
          const nextIdx = activeModal.fileIdx + 1;
          void loadCombineFileModalSheet(nextIdx, queuedFiles[nextIdx]?.sheetNames[0] ?? '', 50);
        }
        return;
      }
      if ((e.key === 'ArrowLeft' || e.key === 'ArrowRight') && !(e.target instanceof HTMLInputElement)) {
        const delta = e.key === 'ArrowRight' ? 1 : -1;
        if (activeModal.kind === 'combine-output' && combineOutputPreview && combineOutputPreview.tabs.length > 1) {
          e.preventDefault();
          const len = combineOutputPreview.tabs.length;
          activeModal.tabIdx = (activeModal.tabIdx + delta + len) % len;
          renderActiveModal();
        } else if (activeModal.kind === 'split-output' && splitOutputPreview && splitOutputPreview.groups.length > 1) {
          e.preventDefault();
          const len = splitOutputPreview.groups.length;
          activeModal.tabIdx = (activeModal.tabIdx + delta + len) % len;
          renderActiveModal();
        } else if (activeModal.kind === 'combine-file') {
          const sheets = queuedFiles[activeModal.fileIdx]?.sheetNames ?? [];
          if (sheets.length > 1) {
            e.preventDefault();
            const cur = Math.max(0, sheets.indexOf(activeModal.sheetName));
            const next = sheets[(cur + delta + sheets.length) % sheets.length];
            void loadCombineFileModalSheet(activeModal.fileIdx, next, activeModal.maxRows);
          }
        } else if (activeModal.kind === 'split-source' && splitDetectedSheets.length > 1) {
          e.preventDefault();
          const currentSheet = activeModal.sheetName;
          const cur = Math.max(0, splitDetectedSheets.findIndex((s) => s.name === currentSheet));
          const next = splitDetectedSheets[(cur + delta + splitDetectedSheets.length) % splitDetectedSheets.length].name;
          void loadSplitSourceModalSheet(next, activeModal.maxRows);
        }
      }
      return;
    }

    // Ctrl+Enter runs Combine / Split on the active tab
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      if (!byId('panel-combiner').hidden && queuedFiles.length > 0 && !isCombining) {
        e.preventDefault();
        void startCombine();
      } else if (!byId('panel-splitter').hidden && canRunSplitNow()) {
        e.preventDefault();
        void startSplit();
      }
    }
  });

  byId('btn-reset-split-cfg').addEventListener('click', () => {
    if (isSplitting) return;
    splitterConfig = structuredClone(defaultSplitterConfig);
    syncSplitFormFromConfig();
    saveSplitterConfig();
  });

  byId('btn-run-split').addEventListener('click', () => void startSplit());
  byId('btn-run-split-save').addEventListener('click', async () => {
    if (!canRunSplitNow()) return;
    const handle = await pickSaveHandle(
      resolveSuggestedSplitZipName(),
      'ZIP Archive',
      'application/zip',
      '.zip',
    );
    if (handle) void startSplit(handle);
  });
  byId('btn-stop-split').addEventListener('click', () => {
    if (isSplitting) {
      byId('split-status').textContent = 'Stopping split operation…';
      workerClient.cancelAllAndReset();
    }
  });
  byId('btn-download-split-zip').addEventListener('click', () => {
    if (splitZipBlob && splitZipFilename) {
      triggerBlobDownload(splitZipBlob, splitZipFilename);
    }
  });
  byId('btn-clear-split-log').addEventListener('click', () => {
    splitLogs = [];
    renderSplitLogs();
  });

  window.addEventListener('beforeunload', () => {
    revokeCombineOutput();
    revokeSplitOutputs();
    workerClient.cancelAllAndReset();
  });
}

async function bootstrap(): Promise<void> {
  applyThemeChoice(loadThemeChoice(), false);
  injectIcons();
  switchTab(readTabFromHash(), false);
  outputFilenameIsCustom = !isDefaultCombineFilename(combineConfig.output_filename);
  syncCombineFormFromConfig();
  syncSplitFormFromConfig();
  renderCombineQueue();
  renderSplitSheets();
  renderPresetSelect('combine-preset-select', 'btn-delete-combine-preset', STORAGE_COMBINE_PRESETS_KEY);
  renderPresetSelect('split-preset-select', 'btn-delete-split-preset', STORAGE_SPLIT_PRESETS_KEY);
  wireEvents();
  void loadDesktopDownloadInfo();

  try {
    const res = await workerClient.request({ action: 'init' });
    if (res.ok && res.action === 'init') {
      byId('app-version').textContent = `v${res.version}`;
      defaultCombineConfig = res.defaultCombine;
      defaultSplitterConfig = res.defaultSplit;
      combineConfig = loadSavedConfig(STORAGE_COMBINE_KEY, defaultCombineConfig);
      splitterConfig = loadSavedConfig(STORAGE_SPLIT_KEY, defaultSplitterConfig);
      outputFilenameIsCustom = !isDefaultCombineFilename(combineConfig.output_filename);
      syncCombineFormFromConfig();
      syncSplitFormFromConfig();
      if (queuedFiles.length > 0 && !outputFilenameIsCustom) {
        void refreshSuggestedCombineFilename();
      }
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setCombineError(`Failed to initialize WebAssembly engine: ${msg}`);
  }
}

void bootstrap();

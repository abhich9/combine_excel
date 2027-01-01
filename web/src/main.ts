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
  ColumnSplitOutput,
  CombineEvent,
  CombineOutputResult,
  OutputFormat,
  SheetInfo,
  SheetPreview,
  SplitEvent,
  SplitMode,
  SplitOutputResult,
  SplitterConfig,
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
};

const fallbackSplitterConfig: SplitterConfig = {
  source_file: '',
  output_folder: '',
  output_format: 'Xlsx',
  split_mode: 'BySheet',
  column_split_output: 'SeparateFiles',
  target_sheet: '',
  split_column: 'A',
  exclude_top_rows: 0,
  header_row_no: 1,
  skip_blank_split_keys: false,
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
  const moveUpBtn = byId<HTMLButtonElement>('btn-move-up');
  const moveDownBtn = byId<HTMLButtonElement>('btn-move-down');
  const clearBtn = byId<HTMLButtonElement>('btn-clear-files');
  const runBtn = byId<HTMLButtonElement>('btn-run-combine');

  countEl.textContent = `${queuedFiles.length} selected`;
  byId('combine-scan-status').hidden = scanningCount === 0;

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
      if (selectedFileIdx === idx) {
        li.classList.add('is-selected');
      }
      li.tabIndex = 0;
      li.addEventListener('click', () => {
        selectedFileIdx = idx;
        renderCombineQueue();
      });
      li.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          selectedFileIdx = idx;
          renderCombineQueue();
        }
      });

      const main = document.createElement('div');
      main.className = 'queue-item-main';

      const idxSpan = document.createElement('span');
      idxSpan.className = 'queue-index';
      idxSpan.textContent = `${idx + 1}.`;

      const nameSpan = document.createElement('span');
      nameSpan.className = 'queue-name';
      nameSpan.textContent = entry.displayName;
      nameSpan.title = entry.displayName;

      main.append(idxSpan, nameSpan);

      const meta = document.createElement('div');
      meta.className = 'queue-meta';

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
        if (removed) queuedKeys.delete(removed.key);
        if (selectedFileIdx === idx) {
          selectedFileIdx = null;
        } else if (selectedFileIdx !== null && selectedFileIdx > idx) {
          selectedFileIdx -= 1;
        }
        refreshSheetInventory();
        renderCombineQueue();
        void refreshSuggestedCombineFilename();
      });

      meta.append(sheetsSpan, sizeSpan, removeBtn);
      li.append(main, meta);
      listEl.appendChild(li);
    });
  }

  const hasSel = selectedFileIdx !== null && selectedFileIdx >= 0 && selectedFileIdx < queuedFiles.length;
  moveUpBtn.disabled = isCombining || !hasSel || selectedFileIdx === 0;
  moveDownBtn.disabled = isCombining || !hasSel || selectedFileIdx === queuedFiles.length - 1;
  clearBtn.disabled = isCombining || queuedFiles.length === 0;
  runBtn.disabled = isCombining || queuedFiles.length === 0;
  const saveBtn = byId<HTMLButtonElement>('btn-run-combine-save');
  saveBtn.hidden = !hasSavePicker;
  saveBtn.disabled = isCombining || queuedFiles.length === 0;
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
    } catch {
      entry.sheetNames = [];
    } finally {
      entry.inspected = true;
      scanningCount = Math.max(0, scanningCount - 1);
      refreshSheetInventory();
      renderCombineQueue();
    }
  }
}

function syncCombineFormFromConfig(): void {
  byId<HTMLInputElement>('cfg-output-filename').value = combineConfig.output_filename;
  byId<HTMLInputElement>('cfg-combined-sheet-name').value = combineConfig.combined_sheet_name;
  byId<HTMLInputElement>('cfg-sheet-selector').value = combineConfig.sheet_selector;
  byId<HTMLInputElement>('cfg-exclude-top-rows').value = String(combineConfig.exclude_top_rows);
  byId<HTMLInputElement>('cfg-header-row-no').value = String(combineConfig.header_row_no);

  document.querySelectorAll<HTMLInputElement>('input[name="combine-format"]').forEach((r) => {
    r.checked = r.value === combineConfig.output_format;
  });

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

  updateCombineConditionalFields();
}

function updateCombineConditionalFields(): void {
  byId('field-combined-sheet-name').hidden = combineConfig.output_format !== 'Xlsx';
  const isSubset =
    typeof combineConfig.sheet_mode === 'object' && 'SelectedSubset' in combineConfig.sheet_mode;
  const isFirst = combineConfig.sheet_mode === 'FirstOnly';
  byId('combine-sheet-subset-well').hidden = !isSubset;
  byId('field-sheet-selector').hidden = !isFirst;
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
    return;
  }

  well.hidden = false;
  byId('split-preview-heading').textContent = `Preview: ${splitPreview.sheet_name} (first ${splitPreview.rows.length} rows)`;
  byId('split-preview-meta').textContent = `${splitPreview.total_rows.toLocaleString()} total rows`;

  const maxCols = Math.min(
    14,
    Math.max(1, ...splitPreview.rows.map((r) => r.length)),
  );

  // Populate column dropdown from active header row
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
    return;
  }
  const sheetName =
    splitterConfig.target_sheet || splitDetectedSheets[0]?.name || '';
  try {
    const res = await workerClient.request({
      action: 'preview-sheet',
      file: splitSourceFile,
      sheetName,
      maxRows: 10,
    });
    if (res.ok && res.action === 'preview-sheet') {
      splitPreview = res.preview;
      renderSplitPreviewAndColumns();
    }
  } catch {
    splitPreview = null;
    renderSplitPreviewAndColumns();
  }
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
  byId<HTMLInputElement>('cfg-split-skip-blank-keys').checked = splitterConfig.skip_blank_split_keys;
  byId<HTMLInputElement>('cfg-split-exclude-top-rows').value = String(splitterConfig.exclude_top_rows);
  byId<HTMLInputElement>('cfg-split-header-row-no').value = String(splitterConfig.header_row_no);
  byId<HTMLInputElement>('cfg-split-template').value = splitterConfig.filename_template;
  byId<HTMLInputElement>('cfg-split-style-headers').checked = splitterConfig.style_headers;
  byId<HTMLInputElement>('cfg-split-skip-empty').checked = splitterConfig.skip_empty_rows;
  byId<HTMLInputElement>('cfg-split-trim').checked = splitterConfig.trim_whitespace;
  byId<HTMLInputElement>('cfg-split-auto-download').checked = splitterConfig.auto_open_output;
  updateSplitModeUI();
  renderSplitPreviewAndColumns();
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

        const left = document.createElement('span');
        left.className = 'queue-name';
        left.textContent = file.filename;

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

  // Queue ordering & clear
  byId('btn-move-up').addEventListener('click', () => {
    if (isCombining || selectedFileIdx === null || selectedFileIdx <= 0) return;
    const i = selectedFileIdx;
    [queuedFiles[i - 1], queuedFiles[i]] = [queuedFiles[i], queuedFiles[i - 1]];
    selectedFileIdx = i - 1;
    renderCombineQueue();
  });

  byId('btn-move-down').addEventListener('click', () => {
    if (isCombining || selectedFileIdx === null || selectedFileIdx >= queuedFiles.length - 1) return;
    const i = selectedFileIdx;
    [queuedFiles[i], queuedFiles[i + 1]] = [queuedFiles[i + 1], queuedFiles[i]];
    selectedFileIdx = i + 1;
    renderCombineQueue();
  });

  byId('btn-clear-files').addEventListener('click', () => {
    if (isCombining) return;
    queuedFiles.length = 0;
    queuedKeys.clear();
    selectedFileIdx = null;
    allUniqueSheets = [];
    revokeCombineOutput();
    setCombineError(null);
    refreshSheetInventory();
    renderCombineQueue();
    void refreshSuggestedCombineFilename();
  });

  // Combiner settings
  byId<HTMLInputElement>('cfg-output-filename').addEventListener('input', (e) => {
    const val = (e.target as HTMLInputElement).value;
    combineConfig.output_filename = val;
    outputFilenameIsCustom = val.trim().length > 0;
    saveCombineConfig();
  });

  byId<HTMLInputElement>('cfg-combined-sheet-name').addEventListener('input', (e) => {
    combineConfig.combined_sheet_name = (e.target as HTMLInputElement).value;
    saveCombineConfig();
  });

  byId<HTMLInputElement>('cfg-sheet-selector').addEventListener('input', (e) => {
    combineConfig.sheet_selector = (e.target as HTMLInputElement).value;
    saveCombineConfig();
  });

  byId<HTMLInputElement>('cfg-exclude-top-rows').addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement;
    combineConfig.exclude_top_rows = clampInt(input.value, 0, 1000, 0);
    input.value = String(combineConfig.exclude_top_rows);
    saveCombineConfig();
  });

  byId<HTMLInputElement>('cfg-header-row-no').addEventListener('change', (e) => {
    const input = e.target as HTMLInputElement;
    combineConfig.header_row_no = clampInt(input.value, 1, 1000, 1);
    input.value = String(combineConfig.header_row_no);
    saveCombineConfig();
  });

  document.querySelectorAll<HTMLInputElement>('input[name="combine-format"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.output_format = r.value as OutputFormat;
        updateCombineConditionalFields();
        saveCombineConfig();
        void refreshSuggestedCombineFilename();
      }
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="sheet-mode"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (!r.checked) return;
      if (r.value === 'FirstOnly') combineConfig.sheet_mode = 'FirstOnly';
      else if (r.value === 'AllSheets') combineConfig.sheet_mode = 'AllSheets';
      else combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
      updateCombineConditionalFields();
      saveCombineConfig();
    });
  });

  document.querySelectorAll<HTMLInputElement>('input[name="alignment"]').forEach((r) => {
    r.addEventListener('change', () => {
      if (r.checked) {
        combineConfig.alignment_strategy = r.value as AlignmentStrategy;
        saveCombineConfig();
      }
    });
  });

  byId('btn-combine-check-all').addEventListener('click', () => {
    for (const s of allUniqueSheets) selectedSheetsSet.add(s);
    combineConfig.sheet_mode = { SelectedSubset: Array.from(selectedSheetsSet) };
    renderCombineSheetCheckboxes();
    saveCombineConfig();
  });

  byId('btn-combine-uncheck-all').addEventListener('click', () => {
    selectedSheetsSet.clear();
    combineConfig.sheet_mode = { SelectedSubset: [] };
    renderCombineSheetCheckboxes();
    saveCombineConfig();
  });

  const combineCheckMap: [string, keyof AppConfig][] = [
    ['cfg-add-source-file', 'add_source_column'],
    ['cfg-add-source-sheet', 'add_source_sheet_column'],
    ['cfg-trim-whitespace', 'trim_whitespace'],
    ['cfg-skip-empty-rows', 'skip_empty_rows'],
    ['cfg-deduplicate-rows', 'deduplicate_rows'],
    ['cfg-style-headers', 'style_headers'],
    ['cfg-warn-mismatch', 'warn_on_mismatched_columns'],
    ['cfg-auto-download-combine', 'auto_open_output'],
  ];

  for (const [elId, prop] of combineCheckMap) {
    byId<HTMLInputElement>(elId).addEventListener('change', (e) => {
      (combineConfig[prop] as boolean) = (e.target as HTMLInputElement).checked;
      saveCombineConfig();
    });
  }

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
    ['cfg-split-skip-blank-keys', 'skip_blank_split_keys'],
    ['cfg-split-style-headers', 'style_headers'],
    ['cfg-split-skip-empty', 'skip_empty_rows'],
    ['cfg-split-trim', 'trim_whitespace'],
    ['cfg-split-auto-download', 'auto_open_output'],
  ];

  for (const [elId, prop] of splitCheckMap) {
    byId<HTMLInputElement>(elId).addEventListener('change', (e) => {
      (splitterConfig[prop] as boolean) = (e.target as HTMLInputElement).checked;
      saveSplitterConfig();
    });
  }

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

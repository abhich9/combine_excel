import initWasm, {
  app_version,
  combine_workbooks,
  default_combine_config_json,
  default_splitter_config_json,
  extract_split_file,
  inspect_file_header_row,
  inspect_sheet_names,
  inspect_workbook,
  preview_combine_output_wasm,
  preview_split_output_wasm,
  preview_unique_ids,
  preview_workbook_sheet,
  split_workbook,
  suggest_combine_output_filename,
} from './wasm/excel_combine_wasm';
import type {
  AppConfig,
  CombineEvent,
  CombineOutputPreview,
  SheetPreview,
  SplitEvent,
  SplitOutputPreview,
  SplitSheetSummary,
  SplitterConfig,
  UniqueIdExtractionResult,
  WorkbookInspection,
  WorkerRequest,
  WorkerResponse,
} from './types';

let wasmReadyPromise: Promise<void> | null = null;

function ensureWasmReady(): Promise<void> {
  if (!wasmReadyPromise) {
    wasmReadyPromise = initWasm().then(() => undefined);
  }
  return wasmReadyPromise;
}

function post(msg: WorkerResponse, transfer: Transferable[] = []): void {
  self.postMessage(msg, { transfer });
}

declare const FileReaderSync:
  | {
      new (): {
        readAsArrayBuffer(blob: Blob): ArrayBuffer;
      };
    }
  | undefined;

self.onmessage = async (ev: MessageEvent<WorkerRequest>) => {
  const req = ev.data;
  try {
    await ensureWasmReady();

    if (req.action === 'init') {
      const version = app_version();
      const defaultCombine = JSON.parse(default_combine_config_json()) as AppConfig;
      const defaultSplit = JSON.parse(default_splitter_config_json()) as SplitterConfig;
      post({ id: req.id, ok: true, action: 'init', version, defaultCombine, defaultSplit });
      return;
    }

    if (req.action === 'suggest-combine-filename') {
      const filename = suggest_combine_output_filename(req.names, req.outputFormat);
      post({ id: req.id, ok: true, action: 'suggest-combine-filename', filename });
      return;
    }

    if (req.action === 'preview-unique-ids') {
      const json = preview_unique_ids(req.names, req.mode, req.tokenIndex, req.regexPattern);
      const result = JSON.parse(json) as UniqueIdExtractionResult;
      post({ id: req.id, ok: true, action: 'preview-unique-ids', result });
      return;
    }

    if (req.action === 'inspect-header-row') {
      const buf = await req.file.arrayBuffer();
      const u8 = new Uint8Array(buf);
      const json = inspect_file_header_row(
        req.file.name,
        u8,
        req.sheetName,
        req.headerAbsIdx,
        req.trim,
      );
      const headers = JSON.parse(json) as string[];
      post({ id: req.id, ok: true, action: 'inspect-header-row', headers });
      return;
    }

    if (req.action === 'inspect-sheets') {
      const buf = await req.file.arrayBuffer();
      const u8 = new Uint8Array(buf);
      const json = inspect_sheet_names(req.file.name, u8);
      const sheetNames = JSON.parse(json) as string[];
      post({ id: req.id, ok: true, action: 'inspect-sheets', sheetNames });
      return;
    }

    if (req.action === 'inspect-workbook') {
      const buf = await req.file.arrayBuffer();
      const u8 = new Uint8Array(buf);
      const json = inspect_workbook(req.file.name, u8);
      const inspection = JSON.parse(json) as WorkbookInspection;
      post({ id: req.id, ok: true, action: 'inspect-workbook', inspection });
      return;
    }

    if (req.action === 'preview-sheet') {
      const buf = await req.file.arrayBuffer();
      const u8 = new Uint8Array(buf);
      const json = preview_workbook_sheet(
        req.file.name,
        u8,
        req.sheetName,
        req.maxRows ?? 50,
        req.maxCols ?? 50,
        req.fastMode ?? true,
      );
      const preview = JSON.parse(json) as SheetPreview;
      post({ id: req.id, ok: true, action: 'preview-sheet', preview });
      return;
    }

    if (req.action === 'preview-sheet-bytes') {
      const json = preview_workbook_sheet(
        req.filename,
        req.bytes,
        req.sheetName,
        req.maxRows ?? 50,
        req.maxCols ?? 50,
        req.fastMode ?? true,
      );
      const preview = JSON.parse(json) as SheetPreview;
      post({ id: req.id, ok: true, action: 'preview-sheet', preview });
      return;
    }

    if (req.action === 'preview-combine-output') {
      const names = req.files.map((f) => f.name);
      const syncReader = typeof FileReaderSync !== 'undefined' ? new FileReaderSync() : null;
      let fallbackBuffers: Uint8Array[] | null = null;
      if (!syncReader) {
        fallbackBuffers = [];
        for (const f of req.files) {
          fallbackBuffers.push(new Uint8Array(await f.arrayBuffer()));
        }
      }
      const readFileCb = (idx: number): Uint8Array => {
        if (syncReader) {
          return new Uint8Array(syncReader.readAsArrayBuffer(req.files[idx]));
        }
        const buf = fallbackBuffers![idx];
        fallbackBuffers![idx] = new Uint8Array(0);
        return buf;
      };
      const json = preview_combine_output_wasm(
        names,
        readFileCb,
        JSON.stringify(req.config),
        req.rowsPerFile,
        req.maxCols,
      );
      const preview = JSON.parse(json) as CombineOutputPreview;
      post({ id: req.id, ok: true, action: 'preview-combine-output', preview });
      return;
    }

    if (req.action === 'preview-split-output') {
      const buf = await req.file.arrayBuffer();
      const u8 = new Uint8Array(buf);
      const json = preview_split_output_wasm(
        req.file.name,
        u8,
        JSON.stringify(req.config),
        req.maxGroups,
      );
      const preview = JSON.parse(json) as SplitOutputPreview;
      post({ id: req.id, ok: true, action: 'preview-split-output', preview });
      return;
    }

    if (req.action === 'combine') {
      const names = req.files.map((f) => f.name);
      const syncReader = typeof FileReaderSync !== 'undefined' ? new FileReaderSync() : null;
      let fallbackBuffers: Uint8Array[] | null = null;

      if (!syncReader) {
        fallbackBuffers = [];
        for (const f of req.files) {
          fallbackBuffers.push(new Uint8Array(await f.arrayBuffer()));
        }
      }

      const readFileCb = (idx: number): Uint8Array => {
        if (syncReader) {
          return new Uint8Array(syncReader.readAsArrayBuffer(req.files[idx]));
        }
        const buf = fallbackBuffers![idx];
        fallbackBuffers![idx] = new Uint8Array(0);
        return buf;
      };

      const writable = req.saveHandle ? await req.saveHandle.createWritable() : null;
      let writeChain: Promise<void> = Promise.resolve();
      const isStreamingCsv = writable !== null && req.config.output_format === 'Csv';

      const onCsvChunk = isStreamingCsv
        ? (chunk: Uint8Array) => {
            const copy = new Uint8Array(chunk);
            writeChain = writeChain.then(() => writable!.write(copy));
          }
        : undefined;

      try {
        const raw = combine_workbooks(
          names,
          readFileCb,
          JSON.stringify(req.config),
          (evJson: string) => {
            try {
              const event = JSON.parse(evJson) as CombineEvent;
              post({ id: req.id, ok: true, action: 'progress', event });
            } catch {
              // Ignore malformed progress event
            }
          },
          onCsvChunk,
        ) as {
          filename: string;
          bytes: Uint8Array;
          total_rows: number;
          failed_files_json: string;
          warnings_json: string;
        };

        const failedFiles = JSON.parse(raw.failed_files_json) as [string, string][];
        const warnings = JSON.parse(raw.warnings_json) as string[];
        let outBytes = raw.bytes;

        if (writable) {
          if (isStreamingCsv) {
            await writeChain;
          } else {
            await writable.write(outBytes as BlobPart);
          }
          await writable.close();
          outBytes = new Uint8Array(0);
        }

        post(
          {
            id: req.id,
            ok: true,
            action: 'combine',
            result: {
              filename: raw.filename,
              bytes: outBytes,
              totalRows: raw.total_rows,
              failedFiles,
              warnings,
              savedToDisk: writable !== null,
            },
          },
          outBytes.byteLength > 0 ? [outBytes.buffer] : [],
        );
      } catch (innerErr) {
        if (writable) {
          await writable.abort().catch(() => undefined);
        }
        throw innerErr;
      }
      return;
    }

    if (req.action === 'split') {
      const ab = await req.file.arrayBuffer();
      const u8 = new Uint8Array(ab);
      const writable = req.saveHandle ? await req.saveHandle.createWritable() : null;

      try {
        const raw = split_workbook(
          req.file.name,
          u8,
          JSON.stringify(req.config),
          (evJson: string) => {
            try {
              const event = JSON.parse(evJson) as SplitEvent;
              post({ id: req.id, ok: true, action: 'progress', event });
            } catch {
              // Ignore malformed progress event
            }
          },
        ) as {
          zip_filename: string;
          zip_bytes: Uint8Array;
          files: SplitSheetSummary[];
          failed_sheets_json: string;
        };

        const failedSheets = JSON.parse(raw.failed_sheets_json) as [string, string][];
        let zipBytes = raw.zip_bytes;

        if (writable) {
          await writable.write(zipBytes as BlobPart);
          await writable.close();
          zipBytes = new Uint8Array(0);
        }

        post(
          {
            id: req.id,
            ok: true,
            action: 'split',
            result: {
              zipFilename: raw.zip_filename,
              zipBytes,
              files: raw.files,
              failedSheets,
              savedToDisk: writable !== null,
            },
          },
          zipBytes.byteLength > 0 ? [zipBytes.buffer] : [],
        );
      } catch (innerErr) {
        if (writable) {
          await writable.abort().catch(() => undefined);
        }
        throw innerErr;
      }
      return;
    }

    if (req.action === 'extract-zip-entry') {
      const extracted = extract_split_file(req.zipBytes, req.filename);
      post(
        {
          id: req.id,
          ok: true,
          action: 'extract-zip-entry',
          filename: req.filename,
          bytes: extracted,
        },
        [extracted.buffer],
      );
      return;
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    post({ id: req.id, ok: false, error: message });
  }
};

use excel_combine::combiner::{run_combine_with_reader, suggest_combine_filename};
use excel_combine::common::{
    inspect_sheet_names_bytes, inspect_workbook_bytes, is_supported_filename, preview_sheet_bytes,
};
use excel_combine::config::{AppConfig, OutputFormat, SplitterConfig};
use excel_combine::splitter::{extract_zip_entry, run_split_in_memory};
use js_sys::{Array, Function, Object, Reflect, Uint8Array};
use wasm_bindgen::prelude::*;

fn js_err(msg: impl Into<String>) -> JsValue {
    JsValue::from_str(&msg.into())
}

fn set_prop(obj: &Object, key: &str, val: &JsValue) -> Result<(), JsValue> {
    Reflect::set(obj, &JsValue::from_str(key), val).map(|_| ())
}

#[wasm_bindgen]
pub fn app_version() -> String {
    env!("CARGO_PKG_VERSION").to_string()
}

#[wasm_bindgen]
pub fn is_supported_file(filename: &str) -> bool {
    is_supported_filename(filename)
}

#[wasm_bindgen]
pub fn default_combine_config_json() -> String {
    serde_json::to_string(&AppConfig::default()).unwrap_or_else(|_| "{}".to_string())
}

#[wasm_bindgen]
pub fn suggest_combine_output_filename(names: Array, output_format: &str) -> String {
    let mut file_names = Vec::with_capacity(names.length() as usize);
    for idx in 0..names.length() {
        if let Some(name) = names.get(idx).as_string() {
            file_names.push(name);
        }
    }
    let fmt = if output_format.eq_ignore_ascii_case("csv") {
        OutputFormat::Csv
    } else {
        OutputFormat::Xlsx
    };
    suggest_combine_filename(&file_names, fmt)
}

#[wasm_bindgen]
pub fn default_splitter_config_json() -> String {
    serde_json::to_string(&SplitterConfig::default()).unwrap_or_else(|_| "{}".to_string())
}

#[wasm_bindgen]
pub fn inspect_sheet_names(filename: &str, bytes: &[u8]) -> Result<String, JsValue> {
    let names = inspect_sheet_names_bytes(filename, bytes).map_err(js_err)?;
    serde_json::to_string(&names).map_err(|e| js_err(e.to_string()))
}

#[wasm_bindgen]
pub fn inspect_workbook(filename: &str, bytes: &[u8]) -> Result<String, JsValue> {
    let info = inspect_workbook_bytes(filename, bytes).map_err(js_err)?;
    serde_json::to_string(&info).map_err(|e| js_err(e.to_string()))
}

#[wasm_bindgen]
pub fn preview_workbook_sheet(
    filename: &str,
    bytes: &[u8],
    sheet_name: &str,
    max_rows: usize,
) -> Result<String, JsValue> {
    let preview = preview_sheet_bytes(filename, bytes, sheet_name, max_rows).map_err(js_err)?;
    serde_json::to_string(&preview).map_err(|e| js_err(e.to_string()))
}

#[wasm_bindgen]
pub fn combine_workbooks(
    names: Array,
    read_file_cb: &Function,
    config_json: &str,
    on_progress: &Function,
    on_csv_chunk: Option<Function>,
) -> Result<JsValue, JsValue> {
    let config: AppConfig =
        serde_json::from_str(config_json).map_err(|e| js_err(format!("Invalid config: {}", e)))?;

    let count = names.length();
    let mut file_names = Vec::with_capacity(count as usize);
    for idx in 0..count {
        let name = names
            .get(idx)
            .as_string()
            .unwrap_or_else(|| format!("file_{}.xlsx", idx + 1));
        file_names.push(name);
    }

    let read_file = |idx: usize| -> Result<Vec<u8>, String> {
        let val = read_file_cb
            .call1(&JsValue::NULL, &JsValue::from_f64(idx as f64))
            .map_err(|e| format!("Failed to read file {}: {:?}", idx + 1, e))?;
        Ok(Uint8Array::new(&val).to_vec())
    };

    let mut chunk_cb_storage = on_csv_chunk.map(|cb| {
        move |chunk: &[u8]| -> Result<(), String> {
            let u8arr = Uint8Array::from(chunk);
            cb.call1(&JsValue::NULL, &u8arr)
                .map(|_| ())
                .map_err(|e| format!("Failed to write CSV chunk: {:?}", e))
        }
    });

    let chunk_trait_opt: Option<&mut dyn FnMut(&[u8]) -> Result<(), String>> =
        chunk_cb_storage
            .as_mut()
            .map(|f| f as &mut dyn FnMut(&[u8]) -> Result<(), String>);

    let result = run_combine_with_reader(
        &file_names,
        &config,
        read_file,
        || false,
        |ev| {
            if let Ok(json) = serde_json::to_string(&ev) {
                let _ = on_progress.call1(&JsValue::NULL, &JsValue::from_str(&json));
            }
        },
        chunk_trait_opt,
    )
    .map_err(js_err)?;

    match result {
        None => Err(js_err("Operation cancelled.")),
        Some(out) => {
            let obj = Object::new();
            set_prop(&obj, "filename", &JsValue::from_str(&out.filename))?;
            set_prop(&obj, "bytes", &Uint8Array::from(out.bytes.as_slice()))?;
            set_prop(&obj, "total_rows", &JsValue::from_f64(out.total_rows as f64))?;
            let failed_json =
                serde_json::to_string(&out.failed_files).unwrap_or_else(|_| "[]".to_string());
            let warnings_json =
                serde_json::to_string(&out.warnings).unwrap_or_else(|_| "[]".to_string());
            set_prop(&obj, "failed_files_json", &JsValue::from_str(&failed_json))?;
            set_prop(&obj, "warnings_json", &JsValue::from_str(&warnings_json))?;
            Ok(obj.into())
        }
    }
}

#[wasm_bindgen]
pub fn split_workbook(
    source_name: &str,
    bytes: &[u8],
    config_json: &str,
    on_progress: &Function,
) -> Result<JsValue, JsValue> {
    let config: SplitterConfig =
        serde_json::from_str(config_json).map_err(|e| js_err(format!("Invalid config: {}", e)))?;

    let result = run_split_in_memory(
        source_name,
        bytes.to_vec(),
        &config,
        || false,
        |ev| {
            if let Ok(json) = serde_json::to_string(&ev) {
                let _ = on_progress.call1(&JsValue::NULL, &JsValue::from_str(&json));
            }
        },
    )
    .map_err(js_err)?;

    match result {
        None => Err(js_err("Operation cancelled.")),
        Some(out) => {
            let obj = Object::new();
            set_prop(&obj, "zip_filename", &JsValue::from_str(&out.zip_filename))?;
            set_prop(&obj, "zip_bytes", &Uint8Array::from(out.zip_bytes.as_slice()))?;

            let files_arr = Array::new();
            for f in out.files {
                let entry = Object::new();
                set_prop(&entry, "filename", &JsValue::from_str(&f.filename))?;
                set_prop(&entry, "sheet_name", &JsValue::from_str(&f.sheet_name))?;
                set_prop(
                    &entry,
                    "rows_written",
                    &JsValue::from_f64(f.rows_written as f64),
                )?;
                set_prop(&entry, "byte_len", &JsValue::from_f64(f.byte_len as f64))?;
                files_arr.push(&entry);
            }
            set_prop(&obj, "files", &files_arr)?;

            let failed_json =
                serde_json::to_string(&out.failed_sheets).unwrap_or_else(|_| "[]".to_string());
            set_prop(&obj, "failed_sheets_json", &JsValue::from_str(&failed_json))?;
            Ok(obj.into())
        }
    }
}

#[wasm_bindgen]
pub fn extract_split_file(zip_bytes: &[u8], filename: &str) -> Result<Uint8Array, JsValue> {
    let bytes = extract_zip_entry(zip_bytes, filename).map_err(js_err)?;
    Ok(Uint8Array::from(bytes.as_slice()))
}

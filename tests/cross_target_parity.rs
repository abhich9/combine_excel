#![cfg(feature = "desktop")]

use calamine::{open_workbook_auto, open_workbook_auto_from_rs, Data, Reader};
use crossbeam_channel::unbounded;
use excel_combine::combiner::{
    run_combine, run_combine_in_memory, run_combine_with_reader, CombineProgress, MemoryFileInput,
};
use excel_combine::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode, SplitterConfig};
use excel_combine::splitter::{extract_zip_entry, run_split, run_split_in_memory, SplitProgress};
use rust_xlsxwriter::Workbook;
use std::fs;
use std::io::Cursor;
use std::path::PathBuf;
use std::sync::atomic::AtomicBool;
use std::sync::Arc;

fn make_xlsx_bytes(sheets: &[(&str, &[&[&str]])]) -> Vec<u8> {
    let mut wb = Workbook::new();
    for (name, rows) in sheets {
        let ws = wb.add_worksheet().set_name(*name).unwrap();
        for (r_idx, row) in rows.iter().enumerate() {
            for (c_idx, val) in row.iter().enumerate() {
                ws.write_string(r_idx as u32, c_idx as u16, *val).unwrap();
            }
        }
    }
    wb.save_to_buffer().unwrap()
}

fn read_xlsx_cells_from_disk(path: &PathBuf, sheet: &str) -> Vec<Vec<String>> {
    let mut reader = open_workbook_auto(path).unwrap();
    let range = reader.worksheet_range(sheet).unwrap();
    range
        .rows()
        .map(|r| r.iter().map(data_to_string).collect())
        .collect()
}

fn read_xlsx_cells_from_bytes(bytes: &[u8], sheet: &str) -> Vec<Vec<String>> {
    let mut reader = open_workbook_auto_from_rs(Cursor::new(bytes)).unwrap();
    let range = reader.worksheet_range(sheet).unwrap();
    range
        .rows()
        .map(|r| r.iter().map(data_to_string).collect())
        .collect()
}

fn data_to_string(d: &Data) -> String {
    match d {
        Data::Empty => String::new(),
        other => other.to_string(),
    }
}

#[test]
fn parity_combine_header_union_and_dedup() {
    let temp_dir = std::env::temp_dir().join("excel_combine_parity_union");
    let _ = fs::remove_dir_all(&temp_dir);
    fs::create_dir_all(&temp_dir).unwrap();

    let f1_bytes = make_xlsx_bytes(&[(
        "Q1",
        &[
            &["Banner", "Ignore"],
            &["ID", "Name", "Score"],
            &["1", "Alice", "90"],
            &["1", "Alice", "90"], // duplicate row
        ],
    )]);
    let f2_bytes = b"Name,Region,ID\nBob,East,2\n".to_vec();

    let f1_path = temp_dir.join("q1.xlsx");
    let f2_path = temp_dir.join("q2.csv");
    fs::write(&f1_path, &f1_bytes).unwrap();
    fs::write(&f2_path, &f2_bytes).unwrap();

    let mut cfg = AppConfig::default();
    cfg.output_folder = temp_dir.to_string_lossy().to_string();
    cfg.output_filename = "parity.xlsx".to_string();
    cfg.exclude_top_rows = 1;
    cfg.header_row_no = 1;
    cfg.alignment_strategy = AlignmentStrategy::ByHeaderName;
    cfg.sheet_mode = SheetMode::AllSheets;
    cfg.add_source_column = true;
    cfg.add_source_sheet_column = true;
    cfg.deduplicate_rows = true;
    cfg.auto_open_output = false;

    // 1. Desktop disk execution
    let (tx, rx) = unbounded();
    run_combine(
        vec![f1_path, f2_path],
        cfg.clone(),
        tx,
        Arc::new(AtomicBool::new(false)),
    );

    let mut desktop_rows = 0usize;
    let mut desktop_path = PathBuf::new();
    while let Ok(ev) = rx.try_recv() {
        if let CombineProgress::Finished {
            total_rows,
            output_path,
            ..
        } = ev
        {
            desktop_rows = total_rows;
            desktop_path = output_path;
        }
    }

    // 2. In-memory execution (WASM path)
    let mem_out = run_combine_in_memory(
        vec![
            MemoryFileInput {
                name: "q1.xlsx".to_string(),
                bytes: f1_bytes.clone(),
            },
            MemoryFileInput {
                name: "q2.csv".to_string(),
                bytes: f2_bytes.clone(),
            },
        ],
        &cfg,
        || false,
        |_| {},
    )
    .unwrap()
    .unwrap();

    // 3. Pull-reader execution (FileReaderSync WASM path)
    let names = vec!["q1.xlsx".to_string(), "q2.csv".to_string()];
    let pull_out = run_combine_with_reader(
        &names,
        &cfg,
        |idx| {
            Ok(if idx == 0 {
                f1_bytes.clone()
            } else {
                f2_bytes.clone()
            })
        },
        || false,
        |_| {},
        None,
    )
    .unwrap()
    .unwrap();

    assert_eq!(desktop_rows, mem_out.total_rows);
    assert_eq!(desktop_rows, pull_out.total_rows);

    let disk_cells = read_xlsx_cells_from_disk(&desktop_path, "Combined");
    let mem_cells = read_xlsx_cells_from_bytes(&mem_out.bytes, "Combined");
    let pull_cells = read_xlsx_cells_from_bytes(&pull_out.bytes, "Combined");
    assert_eq!(disk_cells, mem_cells);
    assert_eq!(disk_cells, pull_cells);

    let _ = fs::remove_dir_all(&temp_dir);
}

#[test]
fn parity_combine_csv_stream() {
    let temp_dir = std::env::temp_dir().join("excel_combine_parity_csv");
    let _ = fs::remove_dir_all(&temp_dir);
    fs::create_dir_all(&temp_dir).unwrap();

    let f1_bytes = make_xlsx_bytes(&[("Data", &[&["A", "B"], &["1", "2"]])]);
    let f1_path = temp_dir.join("data.xlsx");
    fs::write(&f1_path, &f1_bytes).unwrap();

    let mut cfg = AppConfig::default();
    cfg.output_folder = temp_dir.to_string_lossy().to_string();
    cfg.output_filename = "out.csv".to_string();
    cfg.output_format = OutputFormat::Csv;
    cfg.auto_open_output = false;

    let (tx, _rx) = unbounded();
    run_combine(
        vec![f1_path],
        cfg.clone(),
        tx,
        Arc::new(AtomicBool::new(false)),
    );
    let disk_csv = fs::read(temp_dir.join("out.csv")).unwrap();

    let mut streamed_csv = Vec::new();
    let names = vec!["data.xlsx".to_string()];
    let mut push_chunk = |chunk: &[u8]| -> Result<(), String> {
        streamed_csv.extend_from_slice(chunk);
        Ok(())
    };
    run_combine_with_reader(
        &names,
        &cfg,
        |_| Ok(f1_bytes.clone()),
        || false,
        |_| {},
        Some(&mut push_chunk),
    )
    .unwrap()
    .unwrap();

    assert_eq!(disk_csv, streamed_csv);

    let _ = fs::remove_dir_all(&temp_dir);
}

#[test]
fn parity_split_xlsx_and_zip_extraction() {
    let temp_dir = std::env::temp_dir().join("excel_combine_parity_split");
    let _ = fs::remove_dir_all(&temp_dir);
    fs::create_dir_all(&temp_dir).unwrap();

    let wb_bytes = make_xlsx_bytes(&[
        ("Jan", &[&["Col1", "Col2"], &["10", "20"]]),
        ("Feb", &[&["Col1", "Col2"], &["30", "40"], &["50", "60"]]),
    ]);
    let wb_path = temp_dir.join("annual.xlsx");
    fs::write(&wb_path, &wb_bytes).unwrap();

    let cfg = SplitterConfig {
        source_file: wb_path.to_string_lossy().to_string(),
        output_folder: temp_dir.to_string_lossy().to_string(),
        output_format: OutputFormat::Xlsx,
        sheets_to_split: vec!["Jan".to_string(), "Feb".to_string()],
        skip_empty_rows: true,
        trim_whitespace: true,
        style_headers: true,
        filename_template: "{source_name}_{sheet_name}".to_string(),
        auto_open_output: false,
        ..SplitterConfig::default()
    };

    let (tx, rx) = unbounded();
    run_split(wb_path, cfg.clone(), tx, Arc::new(AtomicBool::new(false)));

    let mut disk_files = Vec::new();
    while let Ok(ev) = rx.try_recv() {
        if let SplitProgress::Finished { output_files, .. } = ev {
            disk_files = output_files;
        }
    }
    assert_eq!(disk_files.len(), 2);

    let mem_split = run_split_in_memory("annual.xlsx", wb_bytes, &cfg, || false, |_| {})
        .unwrap()
        .unwrap();
    assert_eq!(mem_split.files.len(), 2);

    for (sheet_name, out_name) in [("Jan", "annual_Jan.xlsx"), ("Feb", "annual_Feb.xlsx")] {
        let disk_cells = read_xlsx_cells_from_disk(&temp_dir.join(out_name), sheet_name);
        let extracted = extract_zip_entry(&mem_split.zip_bytes, out_name).unwrap();
        let mem_cells = read_xlsx_cells_from_bytes(&extracted, sheet_name);
        assert_eq!(disk_cells, mem_cells);
    }

    let _ = fs::remove_dir_all(&temp_dir);
}

#[test]
fn parity_split_by_column_desktop_vs_memory() {
    use excel_combine::config::{ColumnSplitOutput, SplitMode};

    let temp_dir = std::env::temp_dir().join("excel_combine_parity_split_col");
    let _ = fs::remove_dir_all(&temp_dir);
    fs::create_dir_all(&temp_dir).unwrap();

    let wb_bytes = make_xlsx_bytes(&[(
        "Ledger",
        &[
            &["Dept", "Item"],
            &["Ops", "Laptop"],
            &["HR", "Desk"],
            &["Ops", "Monitor"],
        ],
    )]);
    let wb_path = temp_dir.join("ledger.xlsx");
    fs::write(&wb_path, &wb_bytes).unwrap();

    let cfg = SplitterConfig {
        source_file: wb_path.to_string_lossy().to_string(),
        output_folder: temp_dir.to_string_lossy().to_string(),
        output_format: OutputFormat::Xlsx,
        split_mode: SplitMode::ByColumn,
        column_split_output: ColumnSplitOutput::SeparateFiles,
        target_sheet: "Ledger".to_string(),
        split_column: "A".to_string(),
        auto_open_output: false,
        ..SplitterConfig::default()
    };

    let (tx, rx) = unbounded();
    run_split(wb_path, cfg.clone(), tx, Arc::new(AtomicBool::new(false)));

    let mut disk_files = Vec::new();
    while let Ok(ev) = rx.try_recv() {
        if let SplitProgress::Finished { output_files, .. } = ev {
            disk_files = output_files;
        }
    }
    assert_eq!(disk_files.len(), 2);

    let mem_split = run_split_in_memory("ledger.xlsx", wb_bytes, &cfg, || false, |_| {})
        .unwrap()
        .unwrap();
    assert_eq!(mem_split.files.len(), 2);

    for (val, out_name) in [("Ops", "Ops.xlsx"), ("HR", "HR.xlsx")] {
        let disk_cells = read_xlsx_cells_from_disk(&temp_dir.join(out_name), val);
        let extracted = extract_zip_entry(&mem_split.zip_bytes, out_name).unwrap();
        let mem_cells = read_xlsx_cells_from_bytes(&extracted, val);
        assert_eq!(disk_cells, mem_cells);
    }

    let _ = fs::remove_dir_all(&temp_dir);
}

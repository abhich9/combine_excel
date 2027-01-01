#[cfg(test)]
mod tests {
    use crate::combiner::{run_combine, CombineProgress};
    use crate::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode};
    use calamine::{open_workbook_auto, DataType, Reader};
    use crossbeam_channel::unbounded;
    use rust_xlsxwriter::Workbook;
    use std::fs;
    use std::path::PathBuf;
    use std::sync::atomic::AtomicBool;
    use std::sync::Arc;

    fn create_sample_file(path: &PathBuf, sheet_name: &str, rows: &[Vec<&str>]) {
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet().set_name(sheet_name).unwrap();
        for (r_idx, row) in rows.iter().enumerate() {
            for (c_idx, val) in row.iter().enumerate() {
                ws.write_string(r_idx as u32, c_idx as u16, *val).unwrap();
            }
        }
        wb.save(path).unwrap();
    }

    #[test]
    fn test_combine_positional() {
        let temp_dir = std::env::temp_dir().join("excel_combine_test_pos");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        let file2 = temp_dir.join("f2.xlsx");

        create_sample_file(
            &file1,
            "Sheet1",
            &[
                vec!["Title Header", "Ignored"],
                vec!["ID", "Name", "Score"],
                vec!["1", "Alice", "90"],
                vec!["2", "Bob", "85"],
            ],
        );

        create_sample_file(
            &file2,
            "Sheet1",
            &[
                vec!["Some Banner Row", ""],
                vec!["ID", "Name", "Score"],
                vec!["3", "Charlie", "92"],
            ],
        );

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "result.xlsx".to_string();
        config.exclude_top_rows = 1;
        config.header_row_no = 1;
        config.add_source_column = true;
        config.auto_open_output = false;
        config.alignment_strategy = AlignmentStrategy::ByPosition;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![file1, file2], config, tx, cancel);

        let mut finished = false;
        let mut total_rows = 0;
        let mut out_path = PathBuf::new();

        while let Ok(msg) = rx.try_recv() {
            if let CombineProgress::Finished {
                total_rows: r,
                output_path: p,
                ..
            } = msg
            {
                finished = true;
                total_rows = r;
                out_path = p;
            }
        }

        assert!(finished);
        assert_eq!(total_rows, 3);
        assert!(out_path.exists());

        let mut reader = open_workbook_auto(&out_path).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        assert_eq!(range.height(), 4); // 1 header + 3 data

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_combine_by_header_name() {
        let temp_dir = std::env::temp_dir().join("excel_combine_test_hdr");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        let file2 = temp_dir.join("f2.xlsx");

        create_sample_file(&file1, "Data", &[vec!["ID", "Name"], vec!["1", "Alice"]]);
        create_sample_file(&file2, "Data", &[vec!["Name", "ID"], vec!["Bob", "2"]]);

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "result_hdr.xlsx".to_string();
        config.exclude_top_rows = 0;
        config.header_row_no = 1;
        config.add_source_column = false;
        config.auto_open_output = false;
        config.alignment_strategy = AlignmentStrategy::ByHeaderName;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![file1, file2], config, tx, cancel);

        let mut finished = false;
        let mut out_path = PathBuf::new();
        while let Ok(msg) = rx.try_recv() {
            if let CombineProgress::Finished { output_path: p, .. } = msg {
                finished = true;
                out_path = p;
            }
        }

        assert!(finished);
        let mut reader = open_workbook_auto(&out_path).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        assert_eq!(range.get_value((2, 0)).unwrap().as_string().unwrap(), "2");
        assert_eq!(range.get_value((2, 1)).unwrap().as_string().unwrap(), "Bob");

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_header_union_disjoint_columns() {
        let temp_dir = std::env::temp_dir().join("excel_combine_union");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        let file2 = temp_dir.join("f2.xlsx");

        // File 1 has [ID, Name]
        create_sample_file(&file1, "Data", &[vec!["ID", "Name"], vec!["101", "Alice"]]);
        // File 2 has [Name, Score] - disjoint/new column 'Score'
        create_sample_file(&file2, "Data", &[vec!["Name", "Score"], vec!["Bob", "95"]]);

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "union.xlsx".to_string();
        config.add_source_column = false;
        config.auto_open_output = false;
        config.alignment_strategy = AlignmentStrategy::ByHeaderName;
        config.warn_on_mismatched_columns = true;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![file1, file2], config, tx, cancel);

        let mut finished = false;
        let mut out_path = PathBuf::new();
        let mut got_warning = false;

        while let Ok(msg) = rx.try_recv() {
            match msg {
                CombineProgress::Warning { .. } => got_warning = true,
                CombineProgress::Finished { output_path: p, .. } => {
                    finished = true;
                    out_path = p;
                }
                _ => {}
            }
        }

        assert!(finished);
        assert!(got_warning, "Should trigger a column mismatch warning");

        let mut reader = open_workbook_auto(&out_path).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        // Row 0 headers: ID, Name, Score
        assert_eq!(range.get_value((0, 0)).unwrap().as_string().unwrap(), "ID");
        assert_eq!(range.get_value((0, 1)).unwrap().as_string().unwrap(), "Name");
        assert_eq!(range.get_value((0, 2)).unwrap().as_string().unwrap(), "Score");

        // Row 1 (from file 1): ID=101, Name=Alice, Score=Empty
        assert_eq!(range.get_value((1, 0)).unwrap().as_string().unwrap(), "101");
        assert_eq!(range.get_value((1, 1)).unwrap().as_string().unwrap(), "Alice");
        assert_eq!(range.get_value((1, 2)).unwrap(), &calamine::Data::Empty);

        // Row 2 (from file 2): ID=Empty, Name=Bob, Score=95
        assert_eq!(range.get_value((2, 0)).unwrap(), &calamine::Data::Empty);
        assert_eq!(range.get_value((2, 1)).unwrap().as_string().unwrap(), "Bob");
        assert_eq!(range.get_value((2, 2)).unwrap().as_string().unwrap(), "95");

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_all_sheets_mode() {
        let temp_dir = std::env::temp_dir().join("excel_combine_all_sheets");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        let mut wb = Workbook::new();
        let ws1 = wb.add_worksheet().set_name("Jan").unwrap();
        ws1.write_string(0, 0, "ID").unwrap();
        ws1.write_string(0, 1, "Val").unwrap();
        ws1.write_string(1, 0, "1").unwrap();
        ws1.write_string(1, 1, "100").unwrap();

        let ws2 = wb.add_worksheet().set_name("Feb").unwrap();
        ws2.write_string(0, 0, "ID").unwrap();
        ws2.write_string(0, 1, "Val").unwrap();
        ws2.write_string(1, 0, "2").unwrap();
        ws2.write_string(1, 1, "200").unwrap();
        wb.save(&file1).unwrap();

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "all_sheets.xlsx".to_string();
        config.sheet_mode = SheetMode::AllSheets;
        config.add_source_column = true;
        config.add_source_sheet_column = true;
        config.auto_open_output = false;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![file1], config, tx, cancel);

        let mut finished = false;
        let mut total_rows = 0;
        let mut out_path = PathBuf::new();
        while let Ok(msg) = rx.try_recv() {
            if let CombineProgress::Finished {
                total_rows: r,
                output_path: p,
                ..
            } = msg
            {
                finished = true;
                total_rows = r;
                out_path = p;
            }
        }

        assert!(finished);
        assert_eq!(total_rows, 2);

        let mut reader = open_workbook_auto(&out_path).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        // Row 0: Source_File, Source_Sheet, ID, Val
        assert_eq!(range.get_value((0, 0)).unwrap().as_string().unwrap(), "Source_File");
        assert_eq!(range.get_value((0, 1)).unwrap().as_string().unwrap(), "Source_Sheet");
        // Row 1: f1.xlsx, Jan, 1, 100
        assert_eq!(range.get_value((1, 1)).unwrap().as_string().unwrap(), "Jan");
        // Row 2: f1.xlsx, Feb, 2, 200
        assert_eq!(range.get_value((2, 1)).unwrap().as_string().unwrap(), "Feb");

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_csv_output_format() {
        let temp_dir = std::env::temp_dir().join("excel_combine_csv");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        create_sample_file(&file1, "Sheet1", &[vec!["A", "B"], vec!["X", "Y"]]);

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "merged".to_string();
        config.output_format = OutputFormat::Csv;
        config.add_source_column = false;
        config.auto_open_output = false;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![file1], config, tx, cancel);

        let csv_path = temp_dir.join("merged.csv");
        assert!(csv_path.exists());

        let content = fs::read_to_string(&csv_path).unwrap();
        assert!(content.contains("A,B"));
        assert!(content.contains("X,Y"));

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_cancel_mid_run() {
        let temp_dir = std::env::temp_dir().join("excel_combine_cancel");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let file1 = temp_dir.join("f1.xlsx");
        create_sample_file(&file1, "Sheet1", &[vec!["A"], vec!["1"]]);

        let config = AppConfig::default();
        let cancel = Arc::new(AtomicBool::new(true)); // Pre-cancelled
        let (tx, mut rx) = unbounded();
        run_combine(vec![file1], config, tx, cancel);

        let mut cancelled = false;
        while let Ok(msg) = rx.try_recv() {
            if let CombineProgress::Cancelled = msg {
                cancelled = true;
            }
        }
        assert!(cancelled);

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_combine_csv_and_tsv_inputs() {
        let temp_dir = std::env::temp_dir().join("excel_combine_csv_tsv_in");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let csv_file = temp_dir.join("a.csv");
        fs::write(&csv_file, "ID,Name\n1,Alice\n2,Bob\n").unwrap();

        let tsv_file = temp_dir.join("b.tsv");
        fs::write(&tsv_file, "Name\tScore\nCharlie\t95\n").unwrap();

        let mut config = AppConfig::default();
        config.output_folder = temp_dir.to_string_lossy().to_string();
        config.output_filename = "merged_from_text.xlsx".to_string();
        config.alignment_strategy = AlignmentStrategy::ByHeaderName;
        config.add_source_column = true;
        config.auto_open_output = false;

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_combine(vec![csv_file, tsv_file], config, tx, cancel);

        let mut total_rows = 0;
        let mut out_path = PathBuf::new();
        let mut failed_count = 0;
        while let Ok(msg) = rx.try_recv() {
            if let CombineProgress::Finished {
                total_rows: r,
                output_path: p,
                failed_files,
                ..
            } = msg
            {
                total_rows = r;
                out_path = p;
                failed_count = failed_files.len();
            }
        }

        assert_eq!(failed_count, 0);
        assert_eq!(total_rows, 3);
        assert!(out_path.exists());

        let mut reader = open_workbook_auto(&out_path).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        assert_eq!(range.height(), 4); // 1 header + 3 data rows
        assert_eq!(range.width(), 4); // Source_File, ID, Name, Score

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_cell_display_len() {
        use crate::common::CellValue;

        let samples = [
            CellValue::Empty,
            CellValue::String("hello".to_string()),
            CellValue::Int(0),
            CellValue::Int(42),
            CellValue::Int(-12345),
            CellValue::Float(3.14_f64.to_bits()),
            CellValue::Bool(true),
            CellValue::Bool(false),
            CellValue::DateTime("2026-12-10".to_string()),
        ];

        for c in &samples {
            assert_eq!(c.display_len(), c.to_display_string().len(), "mismatch for {:?}", c);
        }
    }

    #[test]
    fn test_default_config_matches_screenshot_and_skips_pre_header_rows() {
        let cfg = AppConfig::default();
        assert!(!cfg.add_source_column);
        assert!(!cfg.add_source_sheet_column);
        assert!(cfg.trim_whitespace);
        assert!(cfg.skip_empty_rows);
        assert!(!cfg.deduplicate_rows);
        assert!(cfg.style_headers);
        assert!(cfg.warn_on_mismatched_columns);
        assert!(cfg.auto_open_output);

        let csv_bytes = b"Banner\nPreHeader\nColA,ColB\n1,2\n".to_vec();
        let mut run_cfg = AppConfig::default();
        run_cfg.exclude_top_rows = 1;
        run_cfg.header_row_no = 2; // row index 2 ("ColA,ColB")
        run_cfg.output_format = OutputFormat::Csv;

        let out = crate::combiner::run_combine_in_memory(
            vec![crate::combiner::MemoryFileInput {
                name: "test.csv".to_string(),
                bytes: csv_bytes,
            }],
            &run_cfg,
            || false,
            |_| {},
        )
        .unwrap()
        .unwrap();

        let text = String::from_utf8(out.bytes).unwrap();
        assert_eq!(text, "ColA,ColB\n1,2\n");
    }

    #[test]
    fn test_suggest_combine_filename_common_tokens_and_edge_cases() {
        use crate::combiner::suggest_combine_filename;

        let s = |names: &[&str], fmt: OutputFormat| -> String {
            let owned: Vec<String> = names.iter().map(|v| v.to_string()).collect();
            suggest_combine_filename(&owned, fmt)
        };

        // Empty list falls back
        assert_eq!(s(&[], OutputFormat::Xlsx), "Combined_Output.xlsx");
        assert_eq!(s(&[], OutputFormat::Csv), "Combined_Output.csv");

        // All common tokens in order (1B) + space separator & stripped delimiters (2)
        assert_eq!(
            s(
                &["Sales_Jan_2026.xlsx", "Sales_Feb_2026.xlsx", "Sales_Mar_2026.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales 2026.xlsx"
        );
        assert_eq!(
            s(&["Report_Q1.xlsx", "Report_Q2.xlsx", "Report_Q3.xlsx"], OutputFormat::Xlsx),
            "Combined Report.xlsx"
        );
        assert_eq!(
            s(
                &["North_Attendance.xlsx", "South_Attendance.xlsx", "East_Attendance.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Attendance.xlsx"
        );
        assert_eq!(
            s(&["ZoneA - Payroll.xlsx", "ZoneB - Payroll.xlsx"], OutputFormat::Xlsx),
            "Combined Payroll.xlsx"
        );
        assert_eq!(
            s(&["Roster_2026_01.xlsx", "Roster_2026_02.xlsx"], OutputFormat::Csv),
            "Combined Roster 2026.csv"
        );

        // No common text falls back
        assert_eq!(
            s(&["Alpha.xlsx", "Beta.xlsx", "Gamma.xlsx"], OutputFormat::Xlsx),
            "Combined_Output.xlsx"
        );

        // Case-insensitive matching preserving first file's casing + ignoring short accidental matches (3)
        assert_eq!(
            s(&["Sales_Jan_2026.xlsx", "sales_feb_2026.xlsx"], OutputFormat::Xlsx),
            "Combined Sales 2026.xlsx"
        );
        assert_eq!(
            s(&["Alpha_a.xlsx", "Beta_a.xlsx"], OutputFormat::Xlsx),
            "Combined_Output.xlsx"
        );

        // Respects duplicate token counts
        assert_eq!(
            s(&["Report_Sales_Report_Jan.xlsx", "Report_Sales_Feb.xlsx"], OutputFormat::Xlsx),
            "Combined Report Sales.xlsx"
        );

        // Leading/trailing underscores, dashes, spaces stripped
        assert_eq!(
            s(&["  __Sales--Jan__  .xlsx", "  _Sales_Feb_  .xlsx"], OutputFormat::Xlsx),
            "Combined Sales.xlsx"
        );

        // Single file uses cleaned stem tokens
        assert_eq!(
            s(&["Monthly_Sales_2026.xlsx"], OutputFormat::Xlsx),
            "Combined Monthly Sales 2026.xlsx"
        );

        // Full paths work
        assert_eq!(
            s(
                &[r"C:\data\Sales_Jan_2026.xlsx", r"C:\data\Sales_Feb_2026.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales 2026.xlsx"
        );

        // Existing Combined* files do not skew common text (5)
        assert_eq!(
            s(
                &["Combined Sales.xlsx", "Sales_Jan.xlsx", "Sales_Feb.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales.xlsx"
        );
        assert_eq!(
            s(
                &["Combined_Output.xlsx", "Sales_Jan.xlsx", "Sales_Feb.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales.xlsx"
        );
        assert_eq!(
            s(
                &["Combined Q1.xlsx", "Sales_Jan.xlsx", "Sales_Feb.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales.xlsx"
        );
        assert_eq!(
            s(
                &["Combined_Output.xlsx", "Sales_Jan.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales Jan.xlsx"
        );
        assert_eq!(
            s(
                &["Combined_Report_Jan.xlsx", "Report_Feb.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Report.xlsx"
        );
        assert_eq!(
            s(
                &["Combined_Sales_Jan.xlsx", "Combined_Sales_Feb.xlsx"],
                OutputFormat::Xlsx
            ),
            "Combined Sales.xlsx"
        );
        assert_eq!(
            s(&["Combined Sales.xlsx"], OutputFormat::Xlsx),
            "Combined Sales.xlsx"
        );
    }
}

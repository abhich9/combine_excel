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

    #[test]
    fn test_extract_unique_ids_all_five_modes() {
        use crate::combiner::extract_unique_ids;
        use crate::config::UniqueIdMode;

        let names: Vec<String> = vec![
            "Sales_Jan_2026.xlsx".into(),
            "Sales_Feb_2026.xlsx".into(),
            "Sales_Mar_2026.xlsx".into(),
        ];

        let auto = extract_unique_ids(&names, UniqueIdMode::AutoDistinctTokens, 1, "");
        assert!(auto.regex_error.is_none());
        let ids: Vec<&str> = auto.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["Jan", "Feb", "Mar"]);

        let first = extract_unique_ids(&names, UniqueIdMode::FirstToken, 1, "");
        let ids: Vec<&str> = first.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["Sales", "Sales (2)", "Sales (3)"]);
        assert!(first.mappings[1].was_disambiguated);

        let last = extract_unique_ids(&names, UniqueIdMode::LastToken, 1, "");
        let ids: Vec<&str> = last.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["2026", "2026 (2)", "2026 (3)"]);

        let idx2 = extract_unique_ids(&names, UniqueIdMode::TokenIndex, 2, "");
        let ids: Vec<&str> = idx2.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["Jan", "Feb", "Mar"]);

        let neg = extract_unique_ids(
            &[
                "INV-2026-041_North.xlsx".into(),
                "INV-2026-052_South.xlsx".into(),
            ],
            UniqueIdMode::TokenIndex,
            -1,
            "",
        );
        let ids: Vec<&str> = neg.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["North", "South"]);

        let re = extract_unique_ids(
            &[
                "DIV-ER_Salary_2026-01.xlsx".into(),
                "DIV-WR_Salary_2026-02.xlsx".into(),
                "Misc.xlsx".into(),
            ],
            UniqueIdMode::Regex,
            1,
            r"DIV-([A-Z]+)",
        );
        assert!(re.regex_error.is_none());
        let ids: Vec<&str> = re.mappings.iter().map(|m| m.unique_id.as_str()).collect();
        assert_eq!(ids, vec!["ER", "WR", "Misc"]);
        assert!(re.mappings[0].regex_matched);
        assert!(!re.mappings[2].regex_matched);

        let bad_re = extract_unique_ids(&names, UniqueIdMode::Regex, 1, "[unclosed");
        assert!(bad_re.regex_error.is_some());
        assert_eq!(bad_re.mappings.len(), 3);

        // Combined* file handling
        let with_combined = extract_unique_ids(
            &[
                "Combined Sales.xlsx".into(),
                "Sales_Jan.xlsx".into(),
                "Sales_Feb.xlsx".into(),
            ],
            UniqueIdMode::AutoDistinctTokens,
            1,
            "",
        );
        let ids: Vec<&str> = with_combined
            .mappings
            .iter()
            .map(|m| m.unique_id.as_str())
            .collect();
        assert_eq!(ids, vec!["Combined", "Jan", "Feb"]);
    }

    #[test]
    fn test_separate_tabs_unique_id_index_and_csv_guard() {
        use crate::combiner::{run_combine_in_memory, MemoryFileInput};
        use crate::config::{CombineOutputLayout, SeparateTabsGrouping};
        use calamine::open_workbook_auto_from_rs;
        use std::io::Cursor;

        let f1 = b"ID,Name\n1,Alice\n2,Bob\n".to_vec();
        let f2 = b"ID,Name\n3,Carol\n".to_vec();

        // CSV + SeparateTabs must fail cleanly
        let mut csv_cfg = AppConfig::default();
        csv_cfg.output_format = OutputFormat::Csv;
        csv_cfg.output_layout = CombineOutputLayout::SeparateTabs;
        assert!(run_combine_in_memory(
            vec![MemoryFileInput {
                name: "Sales_Jan.csv".into(),
                bytes: f1.clone(),
            }],
            &csv_cfg,
            || false,
            |_| {},
        )
        .is_err());

        // XLSX SeparateTabs + Unique ID tab names + Unique ID column + Index tab
        let mut cfg = AppConfig::default();
        cfg.output_format = OutputFormat::Xlsx;
        cfg.output_layout = CombineOutputLayout::SeparateTabs;
        cfg.separate_tabs_grouping = SeparateTabsGrouping::PerFileAndSheet;
        cfg.use_unique_id_for_tab_names = true;
        cfg.add_index_sheet = true;
        cfg.add_unique_id_column = true;
        cfg.unique_id_column_name = "Month".into();

        let out = run_combine_in_memory(
            vec![
                MemoryFileInput {
                    name: "Sales_Jan_2026.csv".into(),
                    bytes: f1,
                },
                MemoryFileInput {
                    name: "Sales_Feb_2026.csv".into(),
                    bytes: f2,
                },
            ],
            &cfg,
            || false,
            |_| {},
        )
        .unwrap()
        .unwrap();

        let mut reader = open_workbook_auto_from_rs(Cursor::new(out.bytes)).unwrap();
        assert_eq!(reader.sheet_names(), vec!["Index", "Jan", "Feb"]);

        let jan = reader.worksheet_range("Jan").unwrap();
        assert_eq!(jan.get_value((0, 0)).unwrap().as_string().unwrap(), "Month");
        assert_eq!(jan.get_value((1, 0)).unwrap().as_string().unwrap(), "Jan");
        assert_eq!(jan.height(), 3);

        let idx = reader.worksheet_range("Index").unwrap();
        assert_eq!(idx.get_value((0, 0)).unwrap().as_string().unwrap(), "Tab Name");
        assert_eq!(idx.get_value((1, 0)).unwrap().as_string().unwrap(), "Jan");
        assert_eq!(idx.get_value((2, 0)).unwrap().as_string().unwrap(), "Feb");
        assert_eq!(idx.get_value((3, 0)).unwrap().as_string().unwrap(), "Total");
    }

    #[test]
    fn test_filters_column_rules_footer_skip_and_csv_typing() {
        use crate::combiner::{run_combine_in_memory, MemoryFileInput};
        use crate::config::{ColumnRule, RowFilterLogic, RowFilterOperator, RowFilterRule};
        use calamine::{open_workbook_auto_from_rs, Data};
        use std::io::Cursor;

        let csv_bytes = concat!(
            "Code,Status,Amount,Date\n",
            "00741,Active,100,2026-01-15\n",
            "00882,Cancelled,200,2026-01-16\n",
            "00999,Active,350,2026-01-17\n",
            "TOTAL,,650,\n",
        )
        .as_bytes()
        .to_vec();

        let mut cfg = AppConfig::default();
        cfg.output_format = OutputFormat::Xlsx;
        cfg.exclude_bottom_rows = 1; // drops TOTAL row
        cfg.parse_csv_types = true;
        cfg.only_convert_columns_without_leading_zeros = true;
        cfg.row_filter_logic = RowFilterLogic::And;
        // Filter on Status even though we drop Status right after!
        cfg.row_filters = vec![RowFilterRule {
            column: "Status".into(),
            operator: RowFilterOperator::Equals,
            value: "Active".into(),
            case_sensitive: false,
        }];
        cfg.column_rules = vec![
            ColumnRule {
                source_name: "Status".into(),
                rename_to: String::new(),
                drop: true,
            },
            ColumnRule {
                source_name: "Amount".into(),
                rename_to: "Total_Amt".into(),
                drop: false,
            },
        ];

        let out = run_combine_in_memory(
            vec![MemoryFileInput {
                name: "ledger.csv".into(),
                bytes: csv_bytes,
            }],
            &cfg,
            || false,
            |_| {},
        )
        .unwrap()
        .unwrap();

        // Warning emitted for leading-zero Code column!
        assert!(out.warnings.iter().any(|w| w.contains("Code")));
        assert_eq!(out.total_rows, 2);

        let mut reader = open_workbook_auto_from_rs(Cursor::new(out.bytes)).unwrap();
        let range = reader.worksheet_range("Combined").unwrap();
        // Headers: Code, Total_Amt, Date (Status dropped!)
        assert_eq!(range.width(), 3);
        assert_eq!(range.get_value((0, 1)).unwrap().as_string().unwrap(), "Total_Amt");
        // Code preserved as text "00741" (leading zero protected)
        assert_eq!(
            range.get_value((1, 0)).unwrap(),
            &Data::String("00741".to_string())
        );
        // Amount converted to real numeric 100
        assert!(matches!(
            range.get_value((1, 1)).unwrap(),
            Data::Float(v) if (*v - 100.0).abs() < 0.001
        ));
        // ISO date converted to DD-MM-YYYY
        assert_eq!(
            range.get_value((1, 2)).unwrap().as_string().unwrap(),
            "15-01-2026"
        );
    }

    #[test]
    fn test_preview_combine_output_bounded_and_fast() {
        use crate::combiner::preview_combine_output_with_reader;
        use crate::config::CombineOutputLayout;

        let f1 = b"ID,Name\n1,A\n2,B\n3,C\n4,D\n".to_vec();
        let f2 = b"ID,Name\n5,E\n6,F\n".to_vec();
        let names = vec!["Sales_Jan.csv".to_string(), "Sales_Feb.csv".to_string()];

        let mut cfg = AppConfig::default();
        cfg.output_layout = CombineOutputLayout::SeparateTabs;
        cfg.use_unique_id_for_tab_names = true;
        cfg.add_index_sheet = true;
        cfg.preview_rows_per_file = 2;

        let preview = preview_combine_output_with_reader(
            &names,
            &cfg,
            |i| Ok(if i == 0 { f1.clone() } else { f2.clone() }),
            cfg.preview_rows_per_file,
            20,
        )
        .unwrap();

        assert_eq!(preview.total_tabs, 3); // Index, Jan, Feb
        assert_eq!(preview.tabs[0].tab_name, "Index");
        assert_eq!(preview.tabs[1].tab_name, "Jan");
        assert_eq!(preview.tabs[1].rows.len(), 2);
        assert!(preview.tabs[1].has_more);
        assert_eq!(preview.tabs[2].tab_name, "Feb");
        assert_eq!(preview.tabs[2].rows.len(), 2);
        assert!(!preview.tabs[2].has_more);
    }
}

#[cfg(test)]
mod tests {
    use crate::config::{OutputFormat, SplitterConfig};
    use crate::splitter::{run_split, SplitProgress};
    use calamine::{open_workbook_auto, Reader};
    use crossbeam_channel::unbounded;
    use rust_xlsxwriter::Workbook;
    use std::fs;
    use std::path::PathBuf;
    use std::sync::atomic::AtomicBool;
    use std::sync::Arc;

    fn create_test_workbook(path: &PathBuf, sheets: &[(&str, &[Vec<&str>])]) {
        let mut wb = Workbook::new();
        for (idx, (sheet_name, rows)) in sheets.iter().enumerate() {
            let ws = if idx == 0 {
                wb.add_worksheet().set_name(*sheet_name).unwrap()
            } else {
                wb.add_worksheet().set_name(*sheet_name).unwrap()
            };
            for (r_idx, row) in rows.iter().enumerate() {
                for (c_idx, val) in row.iter().enumerate() {
                    ws.write_string(r_idx as u32, c_idx as u16, *val).unwrap();
                }
            }
        }
        wb.save(path).unwrap();
    }

    #[test]
    fn test_split_all_sheets_xlsx() {
        let temp_dir = std::env::temp_dir().join("test_split_all_xlsx");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("multi.xlsx");
        create_test_workbook(
            &source,
            &[
                ("Sheet1", &[vec!["ID", "Name"], vec!["1", "Alice"]]),
                ("Sheet2", &[vec!["Code", "City"], vec!["10", "Paris"], vec!["20", "Tokyo"]]),
            ],
        );

        let config = SplitterConfig {
            source_file: source.to_string_lossy().to_string(),
            output_folder: temp_dir.to_string_lossy().to_string(),
            output_format: OutputFormat::Xlsx,
            sheets_to_split: Vec::new(),
            skip_empty_rows: true,
            trim_whitespace: true,
            style_headers: true,
            filename_template: "{sheet_name}".to_string(),
            auto_open_output: false,
            ..SplitterConfig::default()
        };

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_split(source, config, tx, cancel);

        let mut finished = false;
        let mut out_files = Vec::new();

        while let Ok(msg) = rx.try_recv() {
            if let SplitProgress::Finished { output_files, .. } = msg {
                finished = true;
                out_files = output_files;
            }
        }

        assert!(finished);
        assert_eq!(out_files.len(), 2);

        let s1 = temp_dir.join("Sheet1.xlsx");
        let s2 = temp_dir.join("Sheet2.xlsx");
        assert!(s1.exists());
        assert!(s2.exists());

        let mut r1 = open_workbook_auto(&s1).unwrap();
        let range1 = r1.worksheet_range("Sheet1").unwrap();
        assert_eq!(range1.height(), 2);

        let mut r2 = open_workbook_auto(&s2).unwrap();
        let range2 = r2.worksheet_range("Sheet2").unwrap();
        assert_eq!(range2.height(), 3);

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_selected_subset() {
        let temp_dir = std::env::temp_dir().join("test_split_subset");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("three_sheets.xlsx");
        create_test_workbook(
            &source,
            &[
                ("Alpha", &[vec!["A", "1"]]),
                ("Beta", &[vec!["B", "2"]]),
                ("Gamma", &[vec!["C", "3"]]),
            ],
        );

        let config = SplitterConfig {
            source_file: source.to_string_lossy().to_string(),
            output_folder: temp_dir.to_string_lossy().to_string(),
            output_format: OutputFormat::Xlsx,
            sheets_to_split: vec!["Beta".to_string()],
            skip_empty_rows: true,
            trim_whitespace: true,
            style_headers: false,
            filename_template: "Part_{sheet_name}".to_string(),
            auto_open_output: false,
            ..SplitterConfig::default()
        };

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_split(source, config, tx, cancel);

        let mut finished = false;
        let mut out_files = Vec::new();
        while let Ok(msg) = rx.try_recv() {
            if let SplitProgress::Finished { output_files, .. } = msg {
                finished = true;
                out_files = output_files;
            }
        }

        assert!(finished);
        assert_eq!(out_files.len(), 1);
        assert!(temp_dir.join("Part_Beta.xlsx").exists());
        assert!(!temp_dir.join("Part_Alpha.xlsx").exists());

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_csv_output() {
        let temp_dir = std::env::temp_dir().join("test_split_csv");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("data.xlsx");
        create_test_workbook(
            &source,
            &[("Main", &[vec!["Col1", "Col2"], vec!["Hello", "World"]])],
        );

        let config = SplitterConfig {
            source_file: source.to_string_lossy().to_string(),
            output_folder: temp_dir.to_string_lossy().to_string(),
            output_format: OutputFormat::Csv,
            sheets_to_split: Vec::new(),
            skip_empty_rows: true,
            trim_whitespace: true,
            style_headers: false,
            filename_template: "{sheet_name}".to_string(),
            auto_open_output: false,
            ..SplitterConfig::default()
        };

        let (tx, _rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_split(source, config, tx, cancel);

        let csv_path = temp_dir.join("Main.csv");
        assert!(csv_path.exists());

        let content = fs::read_to_string(&csv_path).unwrap();
        assert!(content.contains("Col1,Col2"));
        assert!(content.contains("Hello,World"));

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_utf8_long_sheet_name() {
        let temp_dir = std::env::temp_dir().join("test_split_utf8_long");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("utf8.xlsx");
        // 30 chars, 33 bytes: valid in Excel (<=31 chars), byte-31 slicing would panic
        let long_name = "Sales_Report_Q4_2026_Summary_📊";
        create_test_workbook(&source, &[(long_name, &[vec!["A"], vec!["1"]])]);

        let config = SplitterConfig {
            source_file: source.to_string_lossy().to_string(),
            output_folder: temp_dir.to_string_lossy().to_string(),
            output_format: OutputFormat::Xlsx,
            sheets_to_split: Vec::new(),
            skip_empty_rows: true,
            trim_whitespace: true,
            style_headers: true,
            filename_template: "{sheet_name}".to_string(),
            auto_open_output: false,
            ..SplitterConfig::default()
        };

        let (tx, rx) = unbounded();
        let cancel = Arc::new(AtomicBool::new(false));
        run_split(source, config, tx, cancel);

        let mut finished_count = 0;
        while let Ok(msg) = rx.try_recv() {
            if let SplitProgress::Finished { total_sheets, .. } = msg {
                finished_count = total_sheets;
            }
        }
        assert_eq!(finished_count, 1);

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_by_column_separate_files_with_skip_and_header() {
        use crate::common::{col_index_to_letters, parse_column_ref};
        use crate::config::{ColumnSplitOutput, SplitMode};

        assert_eq!(parse_column_ref("A").unwrap(), 0);
        assert_eq!(parse_column_ref("b").unwrap(), 1);
        assert_eq!(parse_column_ref("AA").unwrap(), 26);
        assert_eq!(parse_column_ref("3").unwrap(), 2);
        assert_eq!(col_index_to_letters(0), "A");
        assert_eq!(col_index_to_letters(26), "AA");

        let temp_dir = std::env::temp_dir().join("test_split_by_col_files");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("sales.xlsx");
        create_test_workbook(
            &source,
            &[(
                "Data",
                &[
                    vec!["Report Title", "2026"],
                    vec!["Ignored Subheader", "x"],
                    vec!["Region", "Amount"],
                    vec!["North", "100"],
                    vec!["South", "200"],
                    vec!["North", "150"],
                    vec!["", "50"],
                ],
            )],
        );

        let config = SplitterConfig {
            source_file: source.to_string_lossy().to_string(),
            output_folder: temp_dir.to_string_lossy().to_string(),
            output_format: OutputFormat::Csv,
            split_mode: SplitMode::ByColumn,
            column_split_output: ColumnSplitOutput::SeparateFiles,
            target_sheet: "Data".to_string(),
            split_column: "A".to_string(),
            exclude_top_rows: 1,
            header_row_no: 2,
            skip_blank_split_keys: false,
            auto_open_output: false,
            ..SplitterConfig::default()
        };

        let (tx, rx) = unbounded();
        run_split(source, config, tx, Arc::new(AtomicBool::new(false)));

        let mut out_files = Vec::new();
        while let Ok(msg) = rx.try_recv() {
            if let SplitProgress::Finished { output_files, .. } = msg {
                out_files = output_files;
            }
        }
        assert_eq!(out_files.len(), 3); // North, South, (Blank)

        let north_csv = fs::read_to_string(temp_dir.join("North.csv")).unwrap();
        assert_eq!(north_csv, "Region,Amount\nNorth,100\nNorth,150\n");

        let blank_csv = fs::read_to_string(temp_dir.join("(Blank).csv")).unwrap();
        assert_eq!(blank_csv, "Region,Amount\n,50\n");

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_by_column_single_workbook_tabs_and_skip_blanks() {
        use crate::config::{ColumnSplitOutput, SplitMode};
        use crate::splitter::run_split_in_memory;
        use std::io::Cursor;

        let temp_dir = std::env::temp_dir().join("test_split_by_col_tabs");
        let _ = fs::remove_dir_all(&temp_dir);
        fs::create_dir_all(&temp_dir).unwrap();

        let source = temp_dir.join("orders.xlsx");
        create_test_workbook(
            &source,
            &[(
                "Orders",
                &[
                    vec!["ID", "Dept"],
                    vec!["1", "Eng"],
                    vec!["2", "Sales"],
                    vec!["3", "Eng"],
                    vec!["4", ""],
                ],
            )],
        );
        let bytes = fs::read(&source).unwrap();

        let config = SplitterConfig {
            split_mode: SplitMode::ByColumn,
            column_split_output: ColumnSplitOutput::SingleWorkbookSheets,
            target_sheet: "Orders".to_string(),
            split_column: "B".to_string(),
            skip_blank_split_keys: true,
            ..SplitterConfig::default()
        };

        let mem_out = run_split_in_memory("orders.xlsx", bytes, &config, || false, |_| {})
            .unwrap()
            .unwrap();
        assert_eq!(mem_out.files.len(), 1);
        assert_eq!(mem_out.files[0].filename, "orders_split.xlsx");

        let wb_bytes = crate::splitter::extract_zip_entry(&mem_out.zip_bytes, "orders_split.xlsx").unwrap();
        let mut reader = calamine::open_workbook_auto_from_rs(Cursor::new(wb_bytes)).unwrap();
        let names = reader.sheet_names().to_vec();
        assert_eq!(names, vec!["Eng".to_string(), "Sales".to_string()]);
        assert_eq!(reader.worksheet_range("Eng").unwrap().height(), 3); // header + 2 rows
        assert_eq!(reader.worksheet_range("Sales").unwrap().height(), 2); // header + 1 row

        let _ = fs::remove_dir_all(&temp_dir);
    }

    #[test]
    fn test_split_multi_column_key_index_and_preview() {
        use crate::config::{BlankKeyMode, ColumnSplitOutput, SplitMode};
        use crate::splitter::{extract_zip_entry, preview_split_output, run_split_in_memory};
        use calamine::DataType;
        use std::io::Cursor;

        let csv_bytes = concat!(
            "Region,Year,Sales\n",
            "North,2025,100\n",
            "North,2026,200\n",
            "South,2026,150\n",
            ",2026,50\n",
        )
        .as_bytes()
        .to_vec();

        let config = SplitterConfig {
            split_mode: SplitMode::ByColumn,
            column_split_output: ColumnSplitOutput::SingleWorkbookSheets,
            target_sheet: "CSV".to_string(),
            split_columns: vec!["A".to_string(), "B".to_string()],
            split_key_separator: " - ".to_string(),
            blank_key_mode: BlankKeyMode::SkipIfAnyBlank,
            add_index_sheet: true,
            preview_rows_per_group: 2,
            ..SplitterConfig::default()
        };

        let preview = preview_split_output("regional.csv", &csv_bytes, &config, 20).unwrap();
        assert_eq!(preview.total_groups, 3);
        assert_eq!(preview.blank_row_count, 1);
        let group_keys: Vec<&str> = preview.groups.iter().map(|g| g.group_key.as_str()).collect();
        assert_eq!(group_keys, vec!["North - 2025", "North - 2026", "South - 2026"]);

        let mem_out = run_split_in_memory("regional.csv", csv_bytes, &config, || false, |_| {})
            .unwrap()
            .unwrap();
        let wb_bytes = extract_zip_entry(&mem_out.zip_bytes, "regional_split.xlsx").unwrap();
        let mut reader = calamine::open_workbook_auto_from_rs(Cursor::new(wb_bytes)).unwrap();
        assert_eq!(
            reader.sheet_names(),
            vec!["Index", "North - 2025", "North - 2026", "South - 2026"]
        );
        let idx = reader.worksheet_range("Index").unwrap();
        assert_eq!(idx.get_value((1, 0)).unwrap().as_string().unwrap(), "North - 2025");
        assert_eq!(idx.get_value((4, 0)).unwrap().as_string().unwrap(), "Total");
    }
}

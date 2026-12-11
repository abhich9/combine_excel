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
}

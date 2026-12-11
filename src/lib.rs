pub mod combiner;
pub mod common;
pub mod config;
pub mod splitter;

#[cfg(feature = "desktop")]
pub mod gui;

#[cfg(all(test, feature = "desktop"))]
mod combiner_tests;
#[cfg(all(test, feature = "desktop"))]
mod splitter_tests;

#[cfg(test)]
mod core_parity_tests {
    use crate::combiner::{run_combine_in_memory, CombineEvent, MemoryFileInput};
    use crate::common::{
        inspect_sheet_names_bytes, inspect_workbook_bytes, WorkbookSource,
    };
    use crate::config::{AlignmentStrategy, AppConfig, OutputFormat, SheetMode, SplitterConfig};
    use crate::splitter::{run_split_in_memory, SplitEvent};
    use rust_xlsxwriter::Workbook;
    use std::io::{Cursor, Read};
    use std::sync::Arc;
    use zip::ZipArchive;

    fn build_xlsx_bytes(sheets: &[(&str, &[&[&str]])]) -> Vec<u8> {
        let mut wb = Workbook::new();
        for (sheet_name, rows) in sheets {
            let ws = wb.add_worksheet().set_name(*sheet_name).unwrap();
            for (r_idx, row) in rows.iter().enumerate() {
                for (c_idx, val) in row.iter().enumerate() {
                    ws.write_string(r_idx as u32, c_idx as u16, *val).unwrap();
                }
            }
        }
        wb.save_to_buffer().unwrap()
    }

    #[test]
    fn test_in_memory_combine_header_union_and_inspect() {
        let xlsx1 = build_xlsx_bytes(&[(
            "Sales",
            &[&["ID", "Name"], &["1", "Alice"], &["2", "Bob"]],
        )]);
        let csv2 = b"Name,Region\nCharlie,West\n".to_vec();

        let sheets1 = inspect_sheet_names_bytes("q1.xlsx", &xlsx1).unwrap();
        assert_eq!(sheets1, vec!["Sales"]);
        let sheets2 = inspect_sheet_names_bytes("q2.csv", &csv2).unwrap();
        assert_eq!(sheets2, vec!["(CSV)"]);

        let mut config = AppConfig::default();
        config.alignment_strategy = AlignmentStrategy::ByHeaderName;
        config.sheet_mode = SheetMode::AllSheets;
        config.add_source_column = true;
        config.add_source_sheet_column = true;
        config.output_filename = "merged_{date}".to_string();

        let mut events = Vec::new();
        let res = run_combine_in_memory(
            vec![
                MemoryFileInput {
                    name: "q1.xlsx".to_string(),
                    bytes: xlsx1,
                },
                MemoryFileInput {
                    name: "q2.csv".to_string(),
                    bytes: csv2,
                },
            ],
            &config,
            || false,
            |ev| events.push(ev),
        )
        .unwrap()
        .expect("should not cancel");

        assert!(res.filename.ends_with(".xlsx"));
        assert!(!res.filename.contains("{date}"));
        assert_eq!(res.total_rows, 3);
        assert!(res.failed_files.is_empty());
        assert!(!res.warnings.is_empty(), "disjoint columns should warn");
        assert!(events
            .iter()
            .any(|e| matches!(e, CombineEvent::FileCompleted { rows_added: 2, .. })));

        // Verify output workbook contents in memory
        let mut src = WorkbookSource::open_bytes(&res.filename, Arc::from(res.bytes)).unwrap();
        let mut collected = Vec::new();
        src.for_each_row("Combined", false, |_r, row| {
            collected.push(
                row.iter()
                    .map(|c| c.to_display_string())
                    .collect::<Vec<_>>(),
            );
            true
        })
        .unwrap();

        assert_eq!(
            collected[0],
            vec!["Source_File", "Source_Sheet", "ID", "Name", "Region"]
        );
        assert_eq!(collected[1], vec!["q1.xlsx", "Sales", "1", "Alice", ""]);
        assert_eq!(collected[3], vec!["q2.csv", "CSV", "", "Charlie", "West"]);
    }

    #[test]
    fn test_in_memory_split_and_zip_bundle() {
        let multi = build_xlsx_bytes(&[
            ("Alpha", &[&["Col1", "Col2"], &["A", "1"]]),
            ("Beta", &[&["Col1", "Col2"], &["B", "2"], &["C", "3"]]),
        ]);

        let info = inspect_workbook_bytes("report.xlsx", &multi).unwrap();
        assert_eq!(info.sheets.len(), 2);
        assert_eq!(info.sheets[0].name, "Alpha");
        assert_eq!(info.sheets[0].row_count, 2);
        assert_eq!(info.sheets[1].name, "Beta");
        assert_eq!(info.sheets[1].row_count, 3);

        let config = SplitterConfig {
            output_format: OutputFormat::Csv,
            sheets_to_split: vec!["Alpha".to_string(), "Beta".to_string()],
            filename_template: "{source_name}_{sheet_name}".to_string(),
            ..SplitterConfig::default()
        };

        let mut split_events = Vec::new();
        let out = run_split_in_memory(
            "report.xlsx",
            multi,
            &config,
            || false,
            |ev| split_events.push(ev),
        )
        .unwrap()
        .expect("should finish");

        assert_eq!(out.files.len(), 2);
        assert_eq!(out.zip_filename, "report_split.zip");
        assert!(out.failed_sheets.is_empty());
        assert!(split_events
            .iter()
            .any(|e| matches!(e, SplitEvent::Started { total_sheets: 2 })));

        // Validate ZIP archive integrity in memory
        let mut archive = ZipArchive::new(Cursor::new(out.zip_bytes)).unwrap();
        assert_eq!(archive.len(), 2);
        let mut beta_csv = String::new();
        archive
            .by_name("report_Beta.csv")
            .unwrap()
            .read_to_string(&mut beta_csv)
            .unwrap();
        assert!(beta_csv.contains("Col1,Col2"));
        assert!(beta_csv.contains("C,3"));
    }
}

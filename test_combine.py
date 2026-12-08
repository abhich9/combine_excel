import os
import shutil
import tempfile
import unittest
import openpyxl
from combine_excel import execute_combine


class TestCombineExcel(unittest.TestCase):
    def setUp(self):
        self.test_dir = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.test_dir, ignore_errors=True)

    def test_combine_positional_and_exclusion(self):
        # File 1: has 1 title row, 1 header row, 2 data rows
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        ws1.title = "Sheet1"
        ws1.append(["REPORT TITLE BANNER", ""])
        ws1.append(["ID", "Name", "Score"])
        ws1.append(["1", "Alice", 90])
        ws1.append(["2", "Bob", 85])
        f1 = os.path.join(self.test_dir, "f1.xlsx")
        wb1.save(f1)

        # File 2: has 1 title row, 1 header row, 1 data row
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "Sheet1"
        ws2.append(["SOME OTHER BANNER", ""])
        ws2.append(["ID", "Name", "Score"])
        ws2.append(["3", "Charlie", 95])
        f2 = os.path.join(self.test_dir, "f2.xlsx")
        wb2.save(f2)

        out_file = "test_out.xlsx"
        settings = {
            "output_folder": self.test_dir,
            "output_filename": out_file,
            "combined_sheet_name": "Combined_Result",
            "exclude_top_rows": 1,   # exclude top banner row
            "header_row_no": 1,      # row 1 of remaining is header
            "alignment_strategy": "position",
            "add_source_column": True,
            "trim_whitespace": True,
            "skip_empty_rows": True,
            "deduplicate_rows": False,
            "style_headers": True,
            "auto_open_output": False,
        }

        res = []
        def on_complete(success, msg, total_rows, out_path, failed):
            res.append((success, total_rows, out_path, failed))

        execute_combine([f1, f2], settings, completion_cb=on_complete)

        self.assertTrue(res[0][0])
        self.assertEqual(res[0][1], 3) # Alice, Bob, Charlie

        out_path = res[0][2]
        wb_res = openpyxl.load_workbook(out_path)
        self.assertIn("Combined_Result", wb_res.sheetnames)
        ws_res = wb_res["Combined_Result"]

        # Check header
        rows = list(ws_res.iter_rows(values_only=True))
        self.assertEqual(len(rows), 4) # 1 header + 3 data
        self.assertEqual(rows[0], ("Source_File", "ID", "Name", "Score"))
        self.assertEqual(rows[1][0], "f1.xlsx")
        self.assertEqual(rows[1][1], "1")
        self.assertEqual(rows[1][2], "Alice")
        self.assertEqual(rows[3][0], "f2.xlsx")
        self.assertEqual(rows[3][1], "3")
        self.assertEqual(rows[3][2], "Charlie")

    def test_combine_header_name_alignment(self):
        # File 1: ID, Name
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        ws1.append(["ID", "Name"])
        ws1.append(["1", "Alice"])
        f1 = os.path.join(self.test_dir, "f1.xlsx")
        wb1.save(f1)

        # File 2: Name, ID (reversed columns)
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.append(["Name", "ID"])
        ws2.append(["Bob", "2"])
        f2 = os.path.join(self.test_dir, "f2.xlsx")
        wb2.save(f2)

        settings = {
            "output_folder": self.test_dir,
            "output_filename": "header_align.xlsx",
            "exclude_top_rows": 0,
            "header_row_no": 1,
            "alignment_strategy": "header",
            "add_source_column": False,
            "trim_whitespace": True,
            "skip_empty_rows": True,
            "deduplicate_rows": False,
            "style_headers": False,
            "auto_open_output": False,
        }

        res = []
        def on_complete(success, msg, total_rows, out_path, failed):
            res.append((success, total_rows, out_path, failed))

        execute_combine([f1, f2], settings, completion_cb=on_complete)

        self.assertTrue(res[0][0])
        self.assertEqual(res[0][1], 2)

        wb_res = openpyxl.load_workbook(res[0][2])
        ws = wb_res.active
        rows = list(ws.iter_rows(values_only=True))

        self.assertEqual(rows[0], ("ID", "Name"))
        self.assertEqual(rows[1], ("1", "Alice"))
        # Bob in row 2 must be aligned under Name, and "2" under ID
        self.assertEqual(rows[2], ("2", "Bob"))

    def test_combine_csv_and_deduplication(self):
        csv1 = os.path.join(self.test_dir, "data1.csv")
        csv2 = os.path.join(self.test_dir, "data2.csv")

        with open(csv1, "w", encoding="utf-8") as f:
            f.write("Code,City\n101,New York\n102,London\n")

        with open(csv2, "w", encoding="utf-8") as f:
            f.write("Code,City\n102,London\n103,Tokyo\n\n") # 102 London is duplicate, has blank row

        settings = {
            "output_folder": self.test_dir,
            "output_filename": "csv_dedup.xlsx",
            "exclude_top_rows": 0,
            "header_row_no": 1,
            "alignment_strategy": "position",
            "add_source_column": False,
            "trim_whitespace": True,
            "skip_empty_rows": True,
            "deduplicate_rows": True,
            "style_headers": True,
            "auto_open_output": False,
        }

        res = []
        def on_complete(success, msg, total_rows, out_path, failed):
            res.append((success, total_rows, out_path, failed))

        execute_combine([csv1, csv2], settings, completion_cb=on_complete)

        self.assertTrue(res[0][0])
        self.assertEqual(res[0][1], 3) # 101 NY, 102 London, 103 Tokyo (duplicate filtered)

        wb_res = openpyxl.load_workbook(res[0][2])
        ws = wb_res.active
        rows = list(ws.iter_rows(values_only=True))
        self.assertEqual(len(rows), 4) # 1 header + 3 unique rows


if __name__ == "__main__":
    unittest.main()

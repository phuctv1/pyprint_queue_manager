import os
import tempfile
import unittest
from unittest.mock import patch

import openpyxl

from excel_merger import merge_excel_files


class MergeExcelFilesTests(unittest.TestCase):
    def test_merge_default_sheet_names_and_xlsx_output_extension(self):
        with tempfile.TemporaryDirectory() as directory:
            source_paths = []
            for index, value in enumerate(("first", "second"), start=1):
                source_path = os.path.join(directory, f"source{index}.xlsx")
                workbook = openpyxl.Workbook()
                workbook.active["A1"] = value
                workbook.save(source_path)
                workbook.close()
                source_paths.append(source_path)

            requested_output = os.path.join(directory, "merged.xlsm")
            success, result, message = merge_excel_files(source_paths, requested_output)

            self.assertTrue(success, message)
            self.assertEqual(result["filepath"], os.path.join(directory, "merged.xlsx"))

            workbook = openpyxl.load_workbook(result["filepath"], data_only=True)
            try:
                self.assertEqual(workbook.sheetnames, ["Sheet", "Sheet (2)"])
                self.assertEqual(
                    [workbook[name]["A1"].value for name in workbook.sheetnames],
                    ["first", "second"],
                )
            finally:
                workbook.close()

    def test_rebuilds_output_when_excel_com_writes_only_first_sheet(self):
        with tempfile.TemporaryDirectory() as directory:
            source_paths = []
            for index in range(17):
                source_path = os.path.join(directory, f"source{index + 1}.xlsx")
                workbook = openpyxl.Workbook()
                workbook.active["A1"] = f"value-{index + 1}"
                workbook.save(source_path)
                workbook.close()
                source_paths.append(source_path)

            def merge_only_first_sheet(normalized_sources, output_path):
                workbook = openpyxl.Workbook()
                workbook.save(output_path)
                workbook.close()
                planned_names = [
                    sheet_name
                    for source in normalized_sources
                    for sheet_name in source["target_sheet_names"]
                ]
                return True, planned_names, "Simulated Excel COM merge"

            with patch("excel_merger._merge_via_excel_com", side_effect=merge_only_first_sheet):
                success, result, message = merge_excel_files(
                    source_paths,
                    os.path.join(directory, "merged.xlsx"),
                )

            self.assertTrue(success, message)
            self.assertEqual(result["sheet_count"], 17)
            workbook = openpyxl.load_workbook(result["filepath"], data_only=True)
            try:
                self.assertEqual(len(workbook.sheetnames), 17)
                self.assertEqual(
                    [workbook[name]["A1"].value for name in workbook.sheetnames],
                    [f"value-{index}" for index in range(1, 18)],
                )
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()

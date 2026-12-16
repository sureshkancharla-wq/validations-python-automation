import io
import unittest

from openpyxl import Workbook

from app.services.eda_service import profile_file


class SapPrimaryKeyProfilingTests(unittest.TestCase):
    @staticmethod
    def _workbook_bytes(sheet_name, headers, rows):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = sheet_name
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        content = io.BytesIO()
        workbook.save(content)
        return content.getvalue()

    def test_composite_sap_key_reports_only_duplicate_combinations(self):
        content = self._workbook_bytes(
            "MARC",
            ["MATNR", "WERKS"],
            [["M-1", "1000"], ["M-1", "2000"], ["M-1", "1000"], ["M-2", "1000"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        findings = [f for f in profile["quality"]["findings"] if f["category"] == "Duplicate key"]
        self.assertEqual(sheet["primary_key_columns"], ["MATNR", "WERKS"])
        self.assertEqual(sheet["duplicate_key_rows"], 2)
        self.assertEqual(sheet["duplicate_keys"], [{
            "fields": ["MATNR", "WERKS"],
            "key": "MATNR=M-1 | WERKS=1000",
            "count": 2,
            "rows": [2, 4],
            "rows_truncated": False,
        }])
        self.assertEqual(len(findings), 1)
        self.assertEqual(findings[0]["count"], 2)
        self.assertEqual(findings[0]["rows"], [2, 4])
        self.assertIn("MATNR=M-1", findings[0]["examples"][0]["value"])
        self.assertIn("1 duplicate key", findings[0]["issue"])

    def test_sap_identifier_field_is_flagged_on_unrecognized_sheet(self):
        content = self._workbook_bytes(
            "Data",
            ["MATNR", "Description"],
            [["M-1", "First"], ["M-1", "Second"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        findings = [f for f in profile["quality"]["findings"] if f["category"] == "Duplicate key"]
        self.assertEqual(sheet["primary_key_source"], "SAP key-field heuristic")
        self.assertEqual(sheet["primary_key_columns"], ["MATNR"])
        self.assertEqual(sheet["duplicate_key_rows"], 2)
        self.assertEqual(findings[0]["rows"], [2, 3])

    def test_missing_known_key_fields_are_reported_as_unchecked(self):
        content = self._workbook_bytes(
            "MARC",
            ["MATNR"],
            [["M-1"], ["M-1"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        self.assertEqual(sheet["primary_key_columns"], [])
        self.assertEqual(sheet["primary_key_missing_fields"], ["WERKS"])
        self.assertEqual(sheet["duplicate_key_rows"], 0)


if __name__ == "__main__":
    unittest.main()

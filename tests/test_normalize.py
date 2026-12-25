"""Normalizing a file: empty, space-only and zero-only values become blanks; everything else stays as it was."""
import io
import unittest
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook

from app.services import normalize as nz
from app.services.eda_service import _read_frames


def frame():
    return pd.DataFrame({
        "MATNR": ["000000000000100001", "M2", "M3", "  ", None],
        "MTART": ["FERT", "0", "000", "", None],
        "BRGEW": [0, 1.5, 0.0, "0,00", None],
        "LABOR": ["-0", ".0", "0A", "10", None],
        "XCHPF": [True, False, None, None, None],
        "DATE": [datetime(2024, 1, 2), None, None, None, None],
    }, dtype=object)


class FlagTests(unittest.TestCase):
    def test_empty_and_zero_values_are_found(self):
        empty, zero = nz._flags(frame()["MTART"])
        self.assertEqual(empty.tolist(), [False, False, False, True, False])
        self.assertEqual(zero.tolist(), [False, True, True, False, False])
        _, zero = nz._flags(frame()["BRGEW"])
        self.assertEqual(zero.tolist(), [True, False, True, True, False])
        _, zero = nz._flags(frame()["LABOR"])
        self.assertEqual(zero.tolist(), [True, True, False, False, False])     # "0A" and "10" are data

    def test_flags_and_numbers_are_not_blanked(self):
        empty, zero = nz._flags(frame()["XCHPF"])
        self.assertFalse(empty.any() or zero.any())                            # False is not a zero
        _, zero = nz._flags(pd.Series([0, 3, 0], dtype="int64"))
        self.assertEqual(zero.tolist(), [True, False, True])


class NormalizeTests(unittest.TestCase):
    def test_values_become_blanks_and_the_rest_is_unchanged(self):
        original = frame()
        out, report = nz.normalize_frames({"MARA": original}, drop_empty_rows=True)
        df = out["MARA"]
        self.assertEqual(len(df), 4)                                           # the last row is now fully empty
        self.assertEqual(df["MATNR"].tolist(), ["000000000000100001", "M2", "M3", None])   # leading zeros kept
        self.assertEqual(df["MTART"].tolist(), ["FERT", "0", "000", None])       # zeros next to FERT stay
        self.assertEqual(df["LABOR"].tolist(), ["-0", ".0", "0A", "10"])          # zeros next to data stay
        self.assertEqual(original["MTART"].tolist(), ["FERT", "0", "000", "", None])    # input untouched
        cols = {c["column"]: c for c in report[0]["columns"]}
        self.assertEqual((cols["MTART"]["empty"], cols["MTART"]["zero"], cols["MTART"]["zero_kept"]), (1, 0, 2))
        self.assertEqual(cols["MTART"]["zeros_reason"], "other_values")
        self.assertEqual((report[0]["rows"], report[0]["rows_after"]), (5, 4))

    def test_zeros_blanked_only_where_the_column_has_nothing_else(self):
        df = pd.DataFrame({"ONLY_ZEROS": ["0", "000", " ", None, 0.0],
                           "QTY": [0, 5, 0, 12, None],
                           "CODE": ["00", "", None, "  ", "0,00"]}, dtype=object)
        out, report = nz.normalize_frames({"S": df}, drop_empty_rows=False)
        self.assertTrue(out["S"]["ONLY_ZEROS"].isna().all())
        self.assertEqual(out["S"]["QTY"].tolist()[:4], [0, 5, 0, 12])
        self.assertTrue(out["S"]["CODE"].isna().all())
        cols = {c["column"]: c for c in report[0]["columns"]}
        self.assertEqual((cols["ONLY_ZEROS"]["empty"], cols["ONLY_ZEROS"]["zero"]), (1, 3))
        self.assertEqual((cols["QTY"]["zero"], cols["QTY"]["zero_kept"], cols["QTY"]["zeros_reason"]), (0, 2, "other_values"))
        _, report = nz.normalize_frames({"S": pd.DataFrame({"N": pd.Series([0, 3, 0], dtype="int64")})})
        self.assertEqual(report[0]["columns"][0]["zero_kept"], 2)                 # numbers too

    def test_zeros_can_be_kept_per_column_or_everywhere(self):
        out, report = nz.normalize_frames({"MARA": frame()}, keep_zero_columns=["brgew"])
        self.assertEqual(out["MARA"]["BRGEW"].tolist()[:4], [0, 1.5, 0.0, "0,00"])
        self.assertTrue({c["column"]: c for c in report[0]["columns"]}["BRGEW"]["zeros_kept"])
        out, _ = nz.normalize_frames({"MARA": frame()}, zeros=False)
        self.assertEqual(out["MARA"]["MTART"].tolist()[:4], ["FERT", "0", "000", None])  # blanks still cleaned
        df = pd.DataFrame({"Z": ["0", "00", ""]}, dtype=object)
        out, report = nz.normalize_frames({"S": df}, zeros=False, drop_empty_rows=False)
        self.assertEqual(out["S"]["Z"].tolist(), ["0", "00", None])                # not even zero-only columns

    def test_empty_columns_can_be_dropped(self):
        df = pd.DataFrame({"A": ["x", "y"], "B": ["0", " "], "C": [None, None]}, dtype=object)
        out, report = nz.normalize_frames({"S": df}, drop_empty_columns=True)
        self.assertEqual(list(out["S"].columns), ["A"])
        self.assertEqual(report[0]["removed_columns"], ["B", "C"])


class FileTests(unittest.TestCase):
    def test_written_file_reads_back_like_the_normalized_frames(self):
        source = pd.DataFrame({"MATNR": ["000123", "M2", "M3"], "MTART": ["0", "000", None],
                               "BRGEW": [1.5, 0, 2], "ERSDA": [datetime(2024, 1, 2), None, datetime(2023, 5, 6)]},
                              dtype=object)
        out, _ = nz.normalize_frames({"MARA": source})
        labels = {"MARA": ["Material", "Material type", "Gross weight", "Created on"]}
        content = nz.to_xlsx(out, labels)
        frames, labelled = _read_frames(content, "x.xlsx")
        self.assertEqual(labelled, {"MARA"})                                  # the description row is kept
        back = frames["MARA"]
        self.assertEqual(back["MATNR"].tolist(), ["000123", "M2", "M3"])
        self.assertTrue(pd.isna(back["MTART"].tolist()[1]))
        self.assertEqual(back.index.tolist(), nz.reindexed(out, {"MARA"})["MARA"].index.tolist())
        book = load_workbook(io.BytesIO(content))
        self.assertEqual([c.value for c in book["MARA"][1]], ["MATNR", "MTART", "BRGEW", "ERSDA"])
        self.assertEqual(book["MARA"]["D3"].value, datetime(2024, 1, 2))

    def test_calamine_and_openpyxl_both_read_the_file(self):
        df = pd.DataFrame({"A": ["x & <y>", "0", "tab\there", "  lead"], "B": [1, 2.5, None, 10**20]}, dtype=object)
        out, _ = nz.normalize_frames({"Sheet & 1": df})
        content = nz.to_xlsx(out)
        fast = pd.read_excel(io.BytesIO(content), sheet_name=None, engine="calamine", dtype=object)["Sheet & 1"]
        slow = pd.read_excel(io.BytesIO(content), sheet_name=None, engine="openpyxl", dtype=object)["Sheet & 1"]
        for back in (fast, slow):
            self.assertEqual(back["A"].tolist()[0], "x & <y>")
            self.assertEqual(back["A"].tolist()[2:], ["tab\there", "  lead"])
            self.assertEqual(str(back["B"].tolist()[3]), "100000000000000000000")   # too big for a number: kept as text

    def test_description_row_is_read_from_the_original(self):
        book = Workbook()
        ws = book.active
        ws.title = "MARA"
        for row in (["MATNR", "MTART"], ["Material", "Material type"], ["M1", "FERT"]):
            ws.append(row)
        data = io.BytesIO()
        book.save(data)
        self.assertEqual(nz.label_rows(data.getvalue(), "f.xlsx", {"MARA"}), {"MARA": ["Material", "Material type"]})
        csv = "MATNR,MTART\nMaterial,Material type\nM1,0\n".encode()
        self.assertEqual(nz.label_rows(csv, "f.csv", {"Sheet1"}), {"Sheet1": ["Material", "Material type"]})

    def test_csv_output(self):
        out, _ = nz.normalize_frames({"Sheet1": pd.DataFrame({"A": [" ", "x"], "B": [np.nan, "000"]}, dtype=object)})
        self.assertEqual(nz.to_csv(out["Sheet1"]).decode("utf-8-sig"), "A,B\nx,\n")   # the first row became empty and was dropped


if __name__ == "__main__":
    unittest.main()

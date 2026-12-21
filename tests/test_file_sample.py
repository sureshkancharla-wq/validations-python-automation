import io
import unittest
from unittest.mock import AsyncMock, patch

import pandas as pd
import xlsxwriter
from fastapi.testclient import TestClient

from app.main import app
from app.utils import file_sample
from app.utils.file_sample import read_sample, workbook_head


def _workbook(rows: int = 3000, labels: bool = True) -> bytes:
    out = io.BytesIO()
    book = xlsxwriter.Workbook(out)
    sheet = book.add_worksheet("MARA")
    sheet.set_tab_color("red")
    data = [["MATNR*", "MAKTX", "NTGEW"]] + ([["Material Number", "Material Description", "Net Weight"]] if labels else [])
    data += [[f"{n:08d}", f"Text <{n}> & more", n + 0.5] for n in range(1, rows + 1)]
    for r, row in enumerate(data):
        sheet.write_row(r, 0, row)
    other = book.add_worksheet("Late")      # its first text comes at the end of the shared text list
    other.write_row(0, 0, ["WERKS", "LGORT"])
    other.write_row(1, 0, ["last-plant", "NULL"])
    book.close()
    return out.getvalue()


class FileSampleTests(unittest.TestCase):
    def test_first_20_data_rows_of_each_sheet(self) -> None:
        mara, late = read_sample(io.BytesIO(_workbook()), "big.xlsx")
        self.assertEqual([r["MATNR*"] for r in mara["rows"]], [f"{n:08d}" for n in range(1, 21)])
        self.assertEqual(mara["rows"][19], {"MATNR*": "00000020", "MAKTX": "Text <20> & more", "NTGEW": 20.5})
        self.assertEqual(late["rows"], [{"WERKS": "last-plant", "LGORT": "NULL"}])

    def test_rest_of_the_sheet_is_left_out(self) -> None:
        frame = pd.read_excel(workbook_head(_workbook(), 21), sheet_name="MARA", engine="openpyxl")
        self.assertEqual(len(frame), 20)

    def test_scattered_texts_with_any_read_size(self) -> None:
        content = _workbook(400)
        full = pd.read_excel(io.BytesIO(content), sheet_name=None, dtype=object, keep_default_na=False)
        for size in (100, 333, 1 << 20):    # tags and texts split across reads
            with patch.object(file_sample, "_CHUNK", size):
                for rows in (1, 5, 22, 5000):
                    head = pd.read_excel(workbook_head(content, rows), sheet_name=None, dtype=object,
                                         keep_default_na=False, engine="openpyxl")
                    for name, frame in full.items():
                        self.assertEqual(head[name].values.tolist(), frame.head(rows - 1).values.tolist())

    def test_csv_short_file_and_blanks(self) -> None:
        text = "LIFNR,NAME1\n" + "".join(f"{n:05d},\n" for n in range(500))
        (sheet,) = read_sample(io.BytesIO(text.encode()), "v.csv")
        self.assertEqual((len(sheet["rows"]), sheet["rows"][1]), (20, {"LIFNR": "00001", "NAME1": ""}))
        self.assertEqual(len(read_sample(io.BytesIO(_workbook(3, labels=False)), "s.xlsx")[0]["rows"]), 3)

    def test_prompt_holds_only_the_sample(self) -> None:
        rule = {"rule_name": "x", "field_name": "MAKTX", "severity": "low"}
        with patch("app.routers.rules._call_llm_for_rules", AsyncMock(return_value=[rule])) as llm:
            response = TestClient(app).post("/rules/analyze-file", data={"domain": "material_master", "prompt": "focus on format"},
                                            files={"file": ("big.xlsx", _workbook())})
        self.assertEqual(response.status_code, 200, response.text)
        prompt = llm.call_args_list[0].args[1]      # a rule that cannot run causes a second call
        self.assertIn("00000020", prompt)
        self.assertNotIn("00000021", prompt)
        self.assertIn("TAB COLOR = RED", prompt)
        self.assertIn("focus on format", prompt)
        self.assertIn("MANDATORY columns", prompt)
        self.assertEqual(response.json()["file_info"]["sample_row_count"], 21)
        self.assertEqual(response.json()["data"][0]["sheet_name"], "MARA")


if __name__ == "__main__":
    unittest.main()

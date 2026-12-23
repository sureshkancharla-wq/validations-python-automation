import random
import time
import unittest

import pandas as pd

from app.services.eda_quality import _key_values, duplicate_key_findings, potential_business_duplicate_findings


class LargeSheetCheckTests(unittest.TestCase):
    def test_fuzzy_names_on_a_large_sheet_finish_quickly(self) -> None:
        rng = random.Random(5)
        letters = "abcdefghijklmnopqrstuvwxyz"
        names = ["".join(rng.choice(letters) for _ in range(rng.randint(8, 24))) for _ in range(80_000)]
        names[1] = "Hydraulic pump assembly"
        names[2] = "Hydraulic pump asembly"
        started = time.perf_counter()
        findings, report = potential_business_duplicate_findings("MAKT", pd.DataFrame({"MAKTX": names}, dtype=object))
        self.assertLess(time.perf_counter() - started, 30)
        fuzzy = [r for r in report if r["match"] == "fuzzy name"]
        self.assertTrue(fuzzy)
        self.assertIn(("Hydraulic pump assembly", "Hydraulic pump asembly"),
                      [(p["left"], p["right"]) for p in fuzzy[0]["pairs"]])

    def test_fuzzy_names_need_the_same_country_and_city(self) -> None:
        df = pd.DataFrame({"NAME1": ["Acme Industries", "Acme Industrie", "Acme Industriez"],
                           "LAND1": ["DE", "de ", "FR"], "ORT01": ["Berlin", "BERLIN", "Paris"]}, dtype=object)
        _, report = potential_business_duplicate_findings("KNA1", df)
        pairs = [(p["left"], p["right"]) for r in report if r["match"] == "fuzzy name" for p in r["pairs"]]
        self.assertEqual(pairs, [("Acme Industries", "Acme Industrie")])

    def test_exact_name_duplicates_skip_blank_parts(self) -> None:
        df = pd.DataFrame({"NAME1": ["Acme", "ACME", "Other", "Other"], "LAND1": ["DE", "DE", " ", None]}, dtype=object)
        findings, report = potential_business_duplicate_findings("KNA1", df)
        by_match = {r["match"]: r for r in report}
        self.assertEqual(by_match["name"]["count"], 4)
        self.assertEqual(by_match["name and country"]["count"], 2)
        self.assertEqual(by_match["name and country"]["rows"], [2, 3])

    def test_duplicate_keys_are_listed_in_order_of_first_row(self) -> None:
        df = pd.DataFrame({"MATNR": ["B", "A", "B", "A", "C", "C"], "WERKS": ["1", "2", "1", "2", "1", "1"]},
                          dtype=object)
        findings, rows, keys = duplicate_key_findings("MARC", df, ["MATNR", "WERKS"])
        self.assertEqual(rows, 6)
        self.assertEqual([k["key"] for k in keys], ["MATNR=B | WERKS=1", "MATNR=A | WERKS=2", "MATNR=C | WERKS=1"])
        self.assertEqual(keys[0]["rows"], [2, 4])
        self.assertEqual(findings[0]["examples"][0]["value"], "MATNR=B, WERKS=1")

    def test_key_values_match_the_shown_text(self) -> None:
        values = pd.Series([" M-1 ", 12.0, None, "x" * 70, 7], dtype=object)
        self.assertEqual(_key_values(values).tolist(), ["M-1", "12", "x" * 57 + "…", "7"])


if __name__ == "__main__":
    unittest.main()

"""Cross-system match: reading text files, comparing values, suggesting the field map, matching, API."""

import io
import tempfile
import time
import json
import unittest
from pathlib import Path
from unittest import mock

import numpy as np
import pandas as pd
from fastapi.testclient import TestClient

from app.main import app
from app.services import cross_match as cm
from app.services import match_checks

NO_RULES = ("p1", [])        # the checks on new records never read the real rules database in tests

KNA1 = """Customer list
------------------------------------------------------------
|KUNNR     |NAME1                     |LAND1|STCEG        |ADRNR     |
------------------------------------------------------------
|0000000001|Sharma Steel Traders Ltd  |IN   |IN123456789  |0005000001|
|0000000002|Verma Steel Traders Ltd   |IN   |             |0005000002|
|0000000003|Müller Maschinenbau GmbH  |DE   |DE999888777  |0005000003|
|0000000004|Blue Ocean Logistics Inc  |US   |             |0005000004|
------------------------------------------------------------
"""
ADRC = ("ADDRNUMBER\tSTREET\tPOST_CODE1\tCITY1\n"
        "0005000001\tMG Road 12\t560001\tBangalore\n"
        "0005000002\tMG Road 40\t560001\tBangalore\n"
        "0005000003\tHauptstrasse 5\t80331\tMunich\n"
        "0005000004\tLake Street 77\t60601\tChicago\n")
IFS = ("CUSTOMER_ID;CUSTOMER_NAME;ADDRESS1;ZIP_CODE;CITY;COUNTRY;VAT_NO\n"
       "C1;SHARMA STEEL TRADERS LIMITED;M.G. Road 12;560001;Bangalore;IN;\n"       # exists
       "C2;Muller Maschinenbau AG;Haupt Str. 5;80331;Munich;DE;DE 999-888-777\n"    # exists by tax number
       "C3;Blue Ocean Logistics LLC;Harbour Road 900;60601;Chicago;US;\n"          # exists, new address
       "C4;Gupta Steel Traders;MG Road 7;560001;Bangalore;IN;\n"                    # new
       "C5;Green Field Farms;Farm Lane 1;10001;New York;US;\n"                      # new
       "C6;Orange Peak Retail Inc;Lake St. 77;60601;Chicago;US;\n")                 # address of Blue Ocean, other name


class ReadTextTests(unittest.TestCase):
    def test_sap_list_export(self):
        df = cm.read_text_table(KNA1.encode())
        self.assertEqual(list(df.columns), ["KUNNR", "NAME1", "LAND1", "STCEG", "ADRNR"])
        self.assertEqual(len(df), 4)
        self.assertEqual(df["KUNNR"].iloc[0], "0000000001")            # leading zeros kept
        self.assertEqual(df["NAME1"].iloc[2], "Müller Maschinenbau GmbH")
        self.assertTrue(pd.isna(df["STCEG"].iloc[1]))

    def test_tab_semicolon_comma_and_windows_encoding(self):
        self.assertEqual(list(cm.read_text_table(ADRC.encode()).columns), ["ADDRNUMBER", "STREET", "POST_CODE1", "CITY1"])
        df = cm.read_text_table(IFS.replace("Muller", "Müller").encode("cp1252"))
        self.assertEqual(df.shape, (6, 7))
        self.assertEqual(df["CUSTOMER_NAME"].iloc[1], "Müller Maschinenbau AG")
        df = cm.read_text_table(b'ID,NAME\n1,"Smith, John"\n2,Jane\n')
        self.assertEqual(df["NAME"].tolist(), ["Smith, John", "Jane"])

    def test_quoted_csv_with_commas_and_line_breaks(self):
        text = ('"CUSTOMER_ID","ADDRESS_ID","NAME","ADDRESS","COUNTRY"\n'
                '"C1","1","Smith, John & Co","12 Main St, Suite 4\nSpringfield","US"\n'
                '"C2","2","Jane Ltd","Park Road 5, London","GB"\n"C3","1","A, B, C","x","DE"\n')
        df = cm.read_text_table(text.encode())
        self.assertEqual(list(df.columns), ["CUSTOMER_ID", "ADDRESS_ID", "NAME", "ADDRESS", "COUNTRY"])
        self.assertEqual(df["NAME"].tolist(), ["Smith, John & Co", "Jane Ltd", "A, B, C"])
        self.assertEqual(df["ADDRESS"].iloc[0], "12 Main St, Suite 4\nSpringfield")

    def test_stray_quote_does_not_swallow_the_file(self):
        long = "x" * 200_000                                             # longer than csv's default field limit
        text = ("KUNNR\tNAME1\tORT01\n"
                "1\t\"Smith, John\"\tBerlin\n"
                "2\t\"24 PIPES LTD\tMumbai\n"                            # opens a quote it never closes
                "3\tSteel 12\" Tubes\tPune\n"
                + "".join(f"{k}\tName {k}\tCity {k}\n" for k in range(4, 60))
                + f"60\t{long}\tDelhi\n")
        df = cm.read_text_table(text.encode())
        self.assertEqual(list(df.columns), ["KUNNR", "NAME1", "ORT01"])
        self.assertEqual(len(df), 60)
        self.assertEqual(df["NAME1"].tolist()[:3], ["Smith, John", "\"24 PIPES LTD", "Steel 12\" Tubes"])
        self.assertEqual(df["ORT01"].tolist()[:3], ["Berlin", "Mumbai", "Pune"])
        self.assertEqual(len(df["NAME1"].iloc[-1]), 200_000)
        quoted = ("ID,TEXT\n1,\"two\nlines\"\n2,plain\n").encode()       # a real quoted line break still works
        self.assertEqual(cm.read_text_table(quoted)["TEXT"].tolist(), ["two\nlines", "plain"])

    def test_header_repeated_on_page_and_duplicate_names(self):
        df = cm.read_text_table(b"A|A|B\n1|2|3\n")
        self.assertEqual(list(df.columns), ["A", "A_2", "B"])


class CompareTests(unittest.TestCase):
    def norm(self, value, method):
        return cm.normalize(pd.Series([value]), method)[0]

    def test_normalize(self):
        self.assertEqual(self.norm("Sharma Steel Traders Pvt. Ltd.", "name"), "SHARMA STEEL TRADING")   # Traders == Trading
        self.assertEqual(self.norm("Müller GmbH & Co. KG", "name"), "MULLER")
        self.assertEqual(self.norm("Hauptstraße 5", "address"), "HAUPT ST 5")
        self.assertEqual(self.norm("M.G. Road 12", "address"), "MG ROAD 12")
        self.assertEqual(self.norm("DE 999-888-777", "code"), "DE999888777")
        self.assertEqual(self.norm("0000012345", "code"), "12345")
        self.assertEqual(self.norm(12345.0, "exact"), "12345")
        self.assertEqual(self.norm("+49 30 1234567", "number"), self.norm("030 1234567", "number")[-9:])

    def test_extra_spaces_do_not_matter(self):
        messy = pd.Series(["  New \t York  ", "NEW\u00a0\u00a0YORK", "new\nyork", "New\u200b York", "   "])
        for method in ("exact", "text", "name", "address"):
            got = cm.normalize(messy, method).tolist()
            self.assertEqual(got[:4], ["NEW YORK"] * 4, method)
            self.assertEqual(got[4], "", method)                         # only spaces: empty
        self.assertEqual(cm.normalize(pd.Series([" DE 123  456 "]), "code").tolist(), ["DE123456"])
        self.assertEqual(cm.normalize(pd.Series([" +49 30  1234567 "]), "number").tolist(), ["301234567"])   # last 9 digits

    def test_similarity(self):
        sim = cm.similarity
        self.assertEqual(sim("SHARMA STEEL TRADERS", "TRADERS SHARMA STEEL", "name"), 1.0)
        self.assertGreater(sim("SHARMA STEEL TRADERS", "SHARMMA STEEL TRADERS", "name"), 0.9)    # typo
        weights = cm._weigher(cm.word_weights([["SHARMA STEEL TRADERS", "VERMA STEEL TRADERS", "GUPTA STEEL TRADERS"]]))
        self.assertLess(sim("SHARMA STEEL TRADERS", "VERMA STEEL TRADERS", "name", weights), 0.6)  # rare word differs
        self.assertLess(sim("MAIN ST 12", "MAIN ST 14", "address"), 0.7)                          # other house number
        self.assertEqual(sim("MAMA KAAN", "MAMAKAAN", "name"), 1.0)
        self.assertEqual(sim("12345", "12346", "code"), 0.0)

    def test_postcode(self):
        """Postal codes: the same main part with the extension missing or different is a partial match (50%);
        leading zeros Excel dropped are equal."""
        def sim(x, y):
            return cm.similarity(self.norm(x, "postcode"), self.norm(y, "postcode"), "postcode")
        self.assertEqual(sim("45869", "45869-1288"), 0.5)              # US ZIP vs ZIP+4
        self.assertEqual(sim("43402-8832", "43402"), 0.5)
        self.assertEqual(sim("45869", "458691288"), 0.5)               # ZIP+4 without the hyphen
        self.assertEqual(sim("SW1A", "SW1A 1AA"), 0.5)                 # outward code only
        self.assertEqual(sim("SW1A 1AA", "sw1a1aa"), 1.0)
        self.assertEqual(sim("04532", "4532"), 1.0)                    # leading zero lost in Excel
        self.assertEqual(sim("45869-1288", "45869-1299"), 0.5)         # same area, another extension
        self.assertEqual(sim("45869", "45870"), 0.0)
        self.assertEqual(sim("1234", "12345"), 0.0)                    # not an extension
        self.assertEqual(cm._postcode_head("45869 1288"), cm._postcode_head("458691288"))   # found by 45869

    def test_suggest_mapping(self):
        a = pd.DataFrame({"KUNNR": ["1"], "NAME1": ["x"], "STRAS": ["y"], "PSTLZ": ["1"], "STCEG": ["DE1"]})
        b = pd.DataFrame({"CUSTOMER_ID": ["C1"], "CUSTOMER_NAME": ["x"], "ADDRESS1": ["y"], "ZIP_CODE": ["1"], "VAT_NO": ["DE1"]})
        pairs = {(m["a"], m["b"]): m for m in cm.suggest_mapping(a, b)}
        self.assertIn(("NAME1", "CUSTOMER_NAME"), pairs)
        self.assertEqual(pairs[("STRAS", "ADDRESS1")]["group"], "Address")
        self.assertEqual(pairs[("PSTLZ", "ZIP_CODE")]["group"], "Address")
        self.assertEqual(pairs[("NAME1", "CUSTOMER_NAME")]["group"], "Name")
        self.assertTrue(pairs[("STCEG", "VAT_NO")]["key"])
        self.assertNotIn(("KUNNR", "CUSTOMER_ID"), pairs)                # different numbering in each system
        only = cm.suggest_mapping(a, b, only_a=["NAME1", "PSTLZ"], only_b=["ZIP_CODE"])
        self.assertEqual([(m["a"], m["b"]) for m in only], [("PSTLZ", "ZIP_CODE")])

    def test_group_combinations(self):
        # street, postcode, city agree; city written differently: matched without it
        score, note = cm.group_score([("STREET", 3, 1.0, False), ("ZIP", 2, 1.0, False), ("CITY", 1, 0.3, False)])
        self.assertGreaterEqual(score, 95)
        self.assertIn("without CITY", note)
        # the street may not be left out: city and postcode alone do not make the same address
        score, note = cm.group_score([("STREET", 3, 0.2, False), ("ZIP", 2, 1.0, False), ("CITY", 1, 1.0, False)])
        self.assertLess(score, 70)
        # a region only one system has is unknown, not different
        score, note = cm.group_score([("STREET", 3, 1.0, False), ("ZIP", 2, 1.0, False), ("REGION", 1, None, False)])
        self.assertEqual(round(score), 100)
        self.assertIn("REGION only in one system", note)
        # little known: the score is held back
        score, _ = cm.group_score([("COUNTRY", 1, 1.0, False), ("STREET", 3, None, False), ("ZIP", 2, None, False)])
        self.assertLess(score, 50)
        self.assertEqual(cm.group_score([])[0], None)


class MatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.patch = mock.patch.object(cm, "MATCH_DIR", Path(self.tmp.name))
        self.patch.start()
        self.rules = mock.patch.object(match_checks, "_rules", return_value=NO_RULES)
        self.rules.start()
        self.addCleanup(self.rules.stop)
        refs = mock.patch.object(match_checks, "_references", return_value={})
        refs.start()
        self.addCleanup(refs.stop)
        self.meta = cm.create("Customers", "ECC", "IFS")
        cid = self.cid = self.meta["id"]
        cm.add_files(cid, "a", [("KNA1.txt", KNA1.encode()), ("ADRC.txt", ADRC.encode())])
        cm.add_files(cid, "b", [("IFS_customers.csv", IFS.encode())])
        meta = cm.get(cid)
        adrc = meta["sides"]["a"]["files"][1]["tables"][0]["id"]
        meta["sides"]["a"]["joins"] = [{"table": adrc, "left": "ADRNR", "right": "ADDRNUMBER"}]
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)
        meta["mapping"] = cm.suggest_mapping(cm.dataset(cid, meta, "a"), cm.dataset(cid, meta, "b"))
        cm.save_meta(meta)

    def tearDown(self):
        cm._forget(self.cid)
        self.patch.stop()
        self.tmp.cleanup()

    def test_tables_are_joined(self):
        a = cm.dataset(self.cid, cm.get(self.cid), "a")
        self.assertEqual(len(a), 4)
        self.assertEqual(a["ADRC.STREET"].iloc[2], "Hauptstrasse 5")

    def test_join_check(self):
        meta = cm.get(self.cid)
        out = cm.join_check(self.cid, meta, "a", 0, fields=["KUNNR", "ADRNR", "ADRC.STREET"])
        st = out["stats"]
        self.assertEqual((st["found"], st["several"], st["not_found"], st["no_key"]), (4, 0, 0, 0))
        self.assertEqual((out["level"], st["linked_pct"], st["rows_after"]), ("ok", 100.0, 4))
        self.assertEqual(out["rows"][2]["values"], ["0000000003", "0005000003", "Hauptstrasse 5"])
        self.assertIn("ADRC.CITY1", out["table_cols"])
        # joined on the wrong column: nothing links, and the column that does is suggested
        meta["sides"]["a"]["joins"][0]["left"] = "KUNNR"
        out = cm.join_check(self.cid, meta, "a", 0)
        self.assertEqual((out["level"], out["stats"]["not_found"]), ("bad", 4))
        self.assertIn("No row links", out["notes"][0])
        self.assertEqual((out["better"]["left"], out["better"]["found"]), ("ADRNR", 4))
        self.assertEqual(out["fields"][:2], ["KUNNR", "ADRC.ADDRNUMBER"])
        # one customer with two addresses: one row becomes two
        cm.add_files(self.cid, "a", [("ADRC2.txt", (ADRC + "0005000001\tStation Road 3\t560002\tBangalore\n"
                                                   "0009999999\tNowhere 1\t1\tX\n").encode())])
        meta = cm.get(self.cid)
        adrc2 = meta["sides"]["a"]["files"][2]["tables"][0]["id"]
        meta["sides"]["a"]["joins"] = [{"table": adrc2, "left": "ADRNR", "right": "ADDRNUMBER"}]
        cm.save_meta(meta)
        prefix = cm._tables(meta["sides"]["a"])[adrc2]["prefix"]
        out = cm.join_check(self.cid, meta, "a", 0, show="several")
        st = out["stats"]
        self.assertEqual((st["found"], st["several"], st["rows_after"], st["table_unused"]), (3, 1, 5, 1))
        self.assertEqual(out["level"], "ok")
        self.assertEqual(out["total"], 1)
        self.assertEqual([r["line"] for r in out["rows"]], [2, 2])
        street = out["fields"].index(f"{prefix}.STREET")
        self.assertEqual({r["values"][street] for r in out["rows"]}, {"MG Road 12", "Station Road 3"})
        # the page asks for it through the API
        r = TestClient(app).post(f"/match/{self.cid}/join-check/a", json={"k": 0, "show": "not_found"})
        self.assertEqual(r.status_code, 200)
        self.assertEqual((r.json()["data"]["total"], r.json()["data"]["all_rows"]), (0, 5))
        self.assertEqual(TestClient(app).post(f"/match/{self.cid}/join-check/a", json={"k": 3}).status_code, 400)

    def test_statuses(self):
        summary = cm.run(self.cid, lambda done, message: None)
        res = cm.result(self.cid).set_index("b_row")
        self.assertEqual(res.loc[0, "final"], "exists")
        self.assertEqual(res.loc[0, "a_row"], 0)
        self.assertEqual(res.loc[1, "final"], "exists")
        self.assertIn("STCEG", res.loc[1, "reason"])                     # found by the tax number
        self.assertEqual(res.loc[2, "final"], "new_detail")
        self.assertEqual(res.loc[2, "a_row"], 3)
        self.assertIn(res.loc[3, "final"], ("new", "review"))
        self.assertNotEqual(res.loc[3, "final"], "exists")              # GUPTA STEEL TRADERS is not SHARMA
        self.assertEqual(res.loc[4, "final"], "new")
        self.assertEqual(res.loc[5, "final"], "other_record")           # same address as Blue Ocean, other name
        self.assertEqual(res.loc[5, "a_row"], 3)
        self.assertEqual(sum(summary["counts"].values()), 6)
        self.assertEqual([g["name"] for g in summary["groups"]], ["Name", "Tax & IDs", "Address"])
        self.assertTrue(any(p["final"] == "other_record" and "Address ✓" in p["pattern"] for p in summary["patterns"]))
        self.assertIn("another record", summary["labels"]["other_record"]["label"])
        self.assertFalse(summary["stale"])

    def test_decisions_pages_search_and_report(self):
        cm.run(self.cid, lambda done, message: None)
        summary = cm.decide(self.cid, [2], "different")
        self.assertEqual(summary["decided"], 1)
        page = cm.rows_page(self.cid, status="new")
        self.assertIn(2, [r["b_row"] for r in page["rows"]])
        row = next(r for r in page["rows"] if r["b_row"] == 2)
        self.assertEqual(row["b_id"], "C3")
        names = {g["name"]: g for g in row["groups"]}
        self.assertTrue(any(f["b"] == "CUSTOMER_NAME" and f["sim"] for f in names["Name"]["fields"]))
        self.assertEqual({f["b"] for f in names["Address"]["fields"]}, {"ADDRESS1", "ZIP_CODE", "CITY", "COUNTRY"})
        found = cm.search(self.cid, "maschinenbau")
        self.assertEqual((found["a"]["total"], found["b"]["total"]), (1, 1))
        load = cm.load_frame(self.cid)
        self.assertIn("C3", load["CUSTOMER_ID"].tolist())

    def test_excel_report_by_outcome_and_group(self):
        import openpyxl
        from app.services import match_excel
        cm.run(self.cid, lambda done, message: None)
        book = openpyxl.load_workbook(io.BytesIO(match_excel.build(self.cid)))
        self.assertEqual(book.sheetnames[0], "Overview")
        self.assertIn("Load file", book.sheetnames)
        self.assertIn("Cross reference", book.sheetnames)
        outcome = [n for n in book.sheetnames if n[0].isdigit()]
        self.assertTrue(any("elsewhere" in n for n in outcome))
        ws = book[outcome[0]]
        bands = [c.value for c in ws[2] if c.value]
        self.assertEqual(bands[0], "Record")
        self.assertTrue(any(str(v).startswith("Name") for v in bands))
        self.assertTrue(any(str(v).startswith("Address") for v in bands))
        heads = [c.value for c in ws[3]]
        self.assertIn("Address – all fields %", heads)                 # several fields: their combined score
        self.assertNotIn("Name – all fields %", heads)                  # one field: its % is the group's score
        self.assertNotIn("Name score", heads)
        flow_heads = [c.value for c in book["Matching flow"][3]]
        self.assertIn("Address – all fields %", flow_heads)
        self.assertFalse(any(str(h).startswith("Name ") and "%" in str(h) for h in flow_heads))
        self.assertIn("IFS: ZIP_CODE", heads)
        overview = " ".join(str(c.value) for r in book["Overview"].iter_rows() for c in r if c.value)
        self.assertIn("What to load", overview)
        self.assertIn("Each group on its own", overview)
        self.assertIn("Duplicate check, level by level", overview)
        self.assertIn("ADDRESS1 + CITY + ZIP_CODE", overview)
        self.assertIn("Same address in ECC", overview)
        self.assertIn("Same Tax & IDs in ECC", overview)
        self.assertIn("Matched on", heads)
        self.assertEqual(book.sheetnames[1:5], ["Matching flow", "Name (group)", "Tax & IDs (group)", "Address (group)"])
        self.assertIn("Matching flow", overview)
        self.assertIn("2. Name + Address", overview)
        flow = book["Matching flow"]
        self.assertEqual([c.value for c in flow[3]][:5], ["IFS record", "Outcome", "Step", "Score", "ECC record"])
        first = [c.value for c in flow[4]]
        self.assertEqual((first[0], first[1], first[2]), ("C2", "Found in ECC", "1. Tax & IDs"))
        ws = book["Address (group)"]
        heads = [c.value for c in ws[2]]
        self.assertEqual(heads[:3], ["IFS record", "Outcome", "Fields that match"])
        self.assertEqual([h for h in heads if h and h.startswith("IFS: ")],
                         ["IFS: ADDRESS1", "IFS: CITY", "IFS: ZIP_CODE", "IFS: COUNTRY"])     # read as an address
        first = [c.value for c in ws[3]]
        self.assertEqual(first[1], "Same address in ECC")
        self.assertEqual(first[2], "ADDRESS1 + CITY + ZIP_CODE")

    def test_run_checks_on_new_records(self):
        import openpyxl
        from app.services import match_checks_excel, match_excel
        rule = lambda rid, table, field, kind: {"rule_id": rid, "rule_name": f"{field} check", "table_name": table,
                                                "field_name": field, "rule_type": kind, "condition": "",
                                                "severity": "high", "error_number": rid.upper(), "domain": "Customer"}
        rules = [rule("c1", "KNA1", "STCEG", "mandatory"), rule("c2", "ADRC", "POST_CODE1", "mandatory"),
                 rule("m1", "MARA", "MATNR", "mandatory")]
        asked = []
        def pick(project_id, domain, sheets, status, notes):
            asked.append((domain, sheets, status))
            notes.append("picked")
            return "p1", rules
        cm.run(self.cid, lambda done, message: None)
        meta, res = cm.get(self.cid), cm.result(self.cid)
        b = cm.dataset(self.cid, meta, "b")
        frames, used = match_checks.new_record_tables(meta, b, np.array([4]), ["C5"])
        self.assertEqual(set(frames), {"KNA1", "ADRC"})                  # fields of A's tables, under A's names
        self.assertEqual(list(frames["KNA1"].columns[:1]), ["IFS record"])
        self.assertEqual(frames["ADRC"]["POST_CODE1"].tolist(), ["10001"])
        self.assertIn({"table": "ADRC", "field": "STREET", "from": "ADDRESS1"}, used)
        ids = dict(zip(res["b_row"], cm._id_text(b, ["CUSTOMER_ID"], res["b_row"].to_numpy())))
        new = sorted(ids[r] for r in res.loc[res["final"] == "new", "b_row"])
        exists = sorted(ids[r] for r in res.loc[res["final"] == "exists", "b_row"])
        with mock.patch.object(match_checks, "_rules", side_effect=pick):
            out = match_checks.run_checks(self.cid, material=True, domain="customer_master", rule_status="all",
                                          rule_sheets=["KNA1"], duplicates=False)
        self.assertEqual(asked, [("customer_master", ["KNA1"], "all")])
        self.assertEqual((out["checked"], out["options"]["outcomes"]), (len(new), ["new"]))
        self.assertEqual({o["id"]: o["count"] for o in out["outcomes"]}["new"], len(new))
        self.assertEqual({r["id"]: r["status"] for r in out["results"]}, {"C1": "failed", "C2": "passed", "M1": "not_run"})
        self.assertEqual([r["id"] for r in out["results"]], ["C1", "C2", "M1"])      # failed first
        self.assertIn("rule=c1", out["results"][0]["rule_ref"])
        self.assertIn("picked", out["notes"])
        self.assertTrue(any("Material pre-checks skipped" in n for n in out["notes"]))
        self.assertEqual((out["missing_fields"], out["absent_tables"]), ({}, {"MARA": 1}))
        stceg = next(f for f in out["fields"] if f["field"] == "STCEG")
        self.assertEqual((stceg["sheet"], stceg["from"], stceg["filled"], stceg["failed"]), ("KNA1", "VAT_NO", 0, 1))
        page = match_checks.records_page(self.cid, "rule:c1")
        self.assertEqual(sorted(r["record"] for r in page["rows"]), new)              # no new record has a VAT number
        self.assertTrue(all(r["source"] == "IFS_customers.csv" and r["table"] == "KNA1" for r in page["rows"]))
        self.assertFalse(match_checks.last(self.cid)["stale"])
        # the extra filter: other records too
        with mock.patch.object(match_checks, "_rules", side_effect=pick):
            both = match_checks.run_checks(self.cid, material=False, outcomes=["new", "exists", "nonsense"])
        self.assertEqual((both["checked"], both["options"]["outcomes"]), (len(new) + len(exists), ["new", "exists"]))
        failing = {r["record"] for r in match_checks.records_page(self.cid, "rule:c1", limit=500)["rows"]}
        vat = dict(zip(range(len(b)), cm._as_text(b["VAT_NO"])))
        self.assertEqual(failing, set(new) | {ids[r] for r in res.loc[res["final"] == "exists", "b_row"] if not vat[r].strip()})
        with self.assertRaises(ValueError):
            match_checks.run_checks(self.cid, outcomes=["nonsense"])
        with self.assertRaises(ValueError):
            match_checks.run_checks(self.cid, material=False, sap_rules=False, duplicates=False)
        # its own Excel report; the match report has no checks
        with mock.patch.object(match_checks, "_rules", side_effect=pick):
            match_checks.run_checks(self.cid, duplicates=False)
        book = openpyxl.load_workbook(io.BytesIO(match_checks_excel.build(self.cid)))
        self.assertEqual(book.sheetnames, ["Summary", "Checks", "Failing records", "Duplicate groups", "Field summary"])
        ws = book["Checks"]
        self.assertEqual([c.value for c in ws[5]][:6], ["Failed", "C1", "SAP rule", "Customer", "KNA1", "STCEG"])
        self.assertEqual(ws.cell(5, 11).hyperlink.location, "'Failing records'!A5")
        self.assertIn("not in this file", ws.cell(7, 13).value)
        self.assertEqual(sorted(book["Failing records"].cell(r, 5).value for r in range(5, 5 + len(new))), new)
        summary = " ".join(str(c.value) for r in book["Summary"].iter_rows() for c in r if c.value)
        self.assertIn("KNA1: ", summary)
        self.assertIn("MARA (1)", summary)
        self.assertNotIn("Checks", " ".join(openpyxl.load_workbook(io.BytesIO(match_excel.build(self.cid))).sheetnames))
        # the match runs again: the checks are of older results
        cm.run(self.cid, lambda done, message: None)
        self.assertTrue(match_checks.last(self.cid)["stale"])
        # through the API, as the page does
        c = TestClient(app)
        with mock.patch.object(match_checks, "_rules", side_effect=pick):
            job = c.post(f"/match/{self.cid}/checks", json={"material": False, "outcomes": ["new"]}).json()["data"]["job"]
            for _ in range(100):
                st = c.get(f"/match/jobs/{job}").json()["data"]
                if st["state"] != "running":
                    break
                time.sleep(0.05)
        self.assertEqual((st["state"], st["checks"]["checked"]), ("done", len(new)))
        self.assertFalse(c.get(f"/match/{self.cid}/checks").json()["data"]["stale"])
        rows = c.get(f"/match/{self.cid}/checks/records", params={"check": "rule:c1"}).json()["data"]
        self.assertEqual(rows["total"], len(new))
        self.assertEqual(c.get(f"/match/{self.cid}/checks/download").status_code, 200)
        self.assertEqual(c.post(f"/match/{self.cid}/checks", json={"material": False, "sap_rules": False, "duplicates": False}).status_code, 400)

    def test_default_combinations(self):
        rules = cm.rules_of(cm.get(self.cid))                            # strongest first; the country is a condition
        self.assertEqual([(r["group"], cm.rule_label(r), r["effect"]) for r in rules],
                         [("Address", "ADDRESS1 + CITY + ZIP_CODE", "same"), ("Address", "ADDRESS1 + ZIP_CODE", "same"),
                          ("Address", "ADDRESS1 + CITY", "check"), ("Address", "ADDRESS1", "info")])
        meta = cm.get(self.cid)                                          # a level never spans two groups
        meta["rules"] = [{"fields": ["ADDRESS1", "CUSTOMER_NAME", "CITY"], "decides": True}]
        self.assertEqual(cm.rules_of(meta), [{"group": "Address", "fields": ["ADDRESS1", "CITY"], "effect": "same", "decides": True}])

    def test_run_checks_finds_duplicates(self):
        import openpyxl
        from app.services import match_checks_excel
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        extra = ("C7;GREEN FIELD FARMS LTD;Farm-Lane 1;10001;new york;US;\n"      # C5 again, written otherwise
                 "C5;Red Hill Mills;Hill Road 2;99999;Boston;US;\n"              # C5's id on another record
                 "C8;Green Field Farms;Farm Lane 1;10001;New York;CA;\n")        # same name and street, other country
        cm.add_files(self.cid, "b", [("IFS_customers.csv", (IFS + extra).encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)
        cm.run(self.cid, lambda done, message: None)
        res = cm.result(self.cid)
        self.assertTrue((res.set_index("b_row").loc[[4, 6, 7, 8], "final"] == "new").all())
        out = match_checks.run_checks(self.cid, material=False, sap_rules=False)
        dups = {r["name"]: r for r in out["results"] if r["source"] == "duplicate"}
        self.assertEqual(dups["Duplicate IFS record id among the checked records"]["error_count"], 2)
        self.assertEqual(dups["Duplicate Name among the checked records"]["error_count"], 3)       # LTD left out of names
        self.assertEqual(dups["Duplicate Address among the checked records"]["error_count"], 2)    # not the one in Canada
        self.assertEqual(dups["Duplicate Name + Address among the checked records"]["error_count"], 2)
        self.assertEqual(dups["Duplicate Name + Address among the checked records"]["field"].split(" + ")[0], "NAME1")
        self.assertEqual(out["results"][0]["status"], "failed")
        groups = {g["check"]: g for g in out["dup_groups"]}
        self.assertEqual(sorted(groups["Name + Address"]["records"]), ["C5", "C7"])
        self.assertEqual(groups["Name"]["count"], 3)
        rows = match_checks.records_page(self.cid, dups["Duplicate Name + Address among the checked records"]["key"])["rows"]
        self.assertEqual(sorted(r["record"] for r in rows), ["C5", "C7"])
        self.assertIn("same Name + Address as C7", next(r["detail"] for r in rows if r["record"] == "C5"))
        book = openpyxl.load_workbook(io.BytesIO(match_checks_excel.build(self.cid)))
        ws = book["Duplicate groups"]
        found = {(ws.cell(r, 2).value, ws.cell(r, 4).value) for r in range(5, ws.max_row + 1)}
        self.assertIn(("Name + Address", 2), found)
        self.assertIn(("Name", 3), found)
        self.assertEqual(book["Checks"].cell(5, 3).value, "Duplicate")
        # nothing failed: the sheet says so
        out = match_checks.run_checks(self.cid, material=False, sap_rules=False, outcomes=["exists"])
        book = openpyxl.load_workbook(io.BytesIO(match_checks_excel.build(self.cid)))
        self.assertEqual(out["summary"]["failed"], 0)
        self.assertEqual(book["Failing records"].cell(5, 1).value, "No check failed: no record to correct.")
        self.assertEqual(book["Duplicate groups"].cell(5, 1).value, "No duplicates among the checked records.")

    def _with_nameless_row(self):
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        cm.add_files(self.cid, "b", [("IFS_customers.csv", (IFS + "C7;;MG Road 40;560001;Bangalore;IN;\n").encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)

    def test_deciding_combination(self):
        self._with_nameless_row()                                        # C7: no name, address of Verma
        summary = cm.run(self.cid, lambda done, message: None)
        res = cm.result(self.cid).set_index("b_row")
        self.assertEqual(res.loc[6, "final"], "exists")                 # same street + city + postcode, no name
        self.assertEqual(res.loc[6, "a_row"], 1)
        self.assertEqual(res.loc[6, "score"], 100)
        self.assertTrue(res.loc[6, "reason"].startswith("same ADDRESS1 + CITY + ZIP_CODE"))
        self.assertEqual(res.loc[5, "final"], "other_record")           # same address but a different name
        self.assertEqual(cm.rows_page(self.cid, rule=0)["total"], 4)     # street + city + postal code
        self.assertTrue(all(r["matched_on"] == "ADDRESS1 + CITY + ZIP_CODE" for r in cm.rows_page(self.cid, rule=0)["rows"]))
        self.assertEqual(cm.rows_page(self.cid, rule=-2)["total"], 3)   # no combination met
        address = next(g for g in summary["by_group"] if g["name"] == "Address")
        self.assertEqual(address["levels"][0]["count"], 4)
        meta = cm.get(self.cid)                                          # without combinations: left for review
        meta["rules"] = []
        cm.save_meta(meta)
        self.assertTrue(cm.summary(self.cid)["stale"])
        cm.run(self.cid, lambda done, message: None)
        self.assertNotEqual(cm.result(self.cid).set_index("b_row").loc[6, "final"], "exists")

    def test_each_group_on_its_own(self):
        self._with_nameless_row()
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        cm.add_files(self.cid, "b", [("IFS_customers.csv", (IFS + "C7;;MG Road 40;560001;Bangalore;IN;\n"
                                                             "C8;Verma Steel;MG Road 40;560001;Bangalore;DE;\n").encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)
        summary = cm.run(self.cid, lambda done, message: None)
        groups = {g["name"]: g for g in summary["by_group"]}
        name, address = groups["Name"], groups["Address"]
        self.assertFalse(name["ladder"])
        self.assertEqual(name["counts"]["no_data"], 1)                  # C7 has no name
        self.assertEqual([f[0] for f in address["fields"]], ["ADDRESS1", "CITY", "ZIP_CODE", "COUNTRY"])
        self.assertEqual(address["country"], ["COUNTRY"])
        self.assertEqual(address["counts"]["found"], 4)                 # C1, C2, C6 (Blue Ocean's address), C7
        self.assertEqual(address["repeated_in_b"], 0)                   # C8's country differs from C7's
        res = cm.result(self.cid).set_index("b_row")
        g = [x["name"] for x in summary["by_group"]].index("Address")
        self.assertEqual(res.loc[5, f"g{g}_st"], "found")                # the address on its own is found ...
        self.assertEqual(res.loc[5, "final"], "other_record")           # ... under a record with another name
        self.assertEqual(res.loc[7, f"g{g}_st"], "not_found")            # same street in another country
        self.assertEqual(res.loc[3, f"g{g}_st"], "not_found")            # MG Road 7 is not MG Road 12
        page = cm.group_rows(self.cid, g, status="found")
        self.assertEqual(page["total"], 4)
        row = next(r for r in page["rows"] if r["b_id"] == "C7")
        self.assertEqual((row["a_id"], row["level_label"], row["effect"]), ("0000000002", "ADDRESS1 + CITY + ZIP_CODE", "same"))
        self.assertEqual([f["b"] for f in row["fields"]], ["ADDRESS1", "CITY", "ZIP_CODE", "COUNTRY"])
        self.assertEqual(cm.group_rows(self.cid, g, level=-2)["total"], 4)
        n = [x["name"] for x in summary["by_group"]].index("Name")
        self.assertEqual({r["b_id"] for r in cm.group_rows(self.cid, n, status="found")["rows"]}, {"C1", "C2", "C3"})
        self.assertEqual([r["b_id"] for r in cm.group_rows(self.cid, n, status="similar")["rows"]], ["C8"])   # "Traders" missing

    def _step_scores(self):
        meta = cm.get(self.cid)
        meta["settings"] = {**meta["settings"], "flow_score": "step"}   # a step scored on its own groups only
        cm.save_meta(meta)

    def test_matching_flow(self):
        self._with_nameless_row()
        self._step_scores()
        self.assertEqual(cm.flow_of(cm.get(self.cid)),
                         [{"groups": ["Tax & IDs"], "mode": "score"}, {"groups": ["Name", "Address"], "mode": "score"},
                          {"groups": ["Name"], "mode": "score"}, {"groups": ["Address"], "mode": "score"}])
        summary = cm.run(self.cid, lambda done, message: None)
        flow = summary["flow"]
        self.assertEqual([(s["label"], s["same"], s["open_after"]) for s in flow["steps"]],
                         [("Tax & IDs", 1, 6), ("Name + Address", 1, 5), ("Name", 1, 4), ("Address", 2, 2)])
        self.assertEqual(flow["counts"], {"same": 5, "check": 0, "none": 2, "empty": 0})
        self.assertEqual((flow["steps"][1]["skipped"], flow["steps"][1]["missing"]), (1, {"Name": 1, "Address": 0}))   # C7
        rows = {r["b_id"]: r for r in cm.flow_rows(self.cid)["rows"]}
        self.assertEqual((rows["C2"]["step_label"], rows["C2"]["a_id"]), ("Tax & IDs", "0000000003"))
        self.assertEqual((rows["C1"]["step_label"], [g["name"] for g in rows["C1"]["groups"] if g["in_step"]]),
                         ("Name + Address", ["Name", "Address"]))
        other = [g for g in rows["C1"]["groups"] if not g["in_step"]]     # shown after, for reference, unscored
        self.assertEqual(([g["name"] for g in other], [g["score"] for g in other]), (["Tax & IDs"], [None]))
        self.assertEqual(rows["C3"]["step_label"], "Name")              # Blue Ocean, new address: found by name
        self.assertEqual((rows["C6"]["step_label"], rows["C6"]["a_id"]), ("Address", "0000000004"))
        self.assertEqual((rows["C7"]["step_label"], rows["C7"]["a_id"]), ("Address", "0000000002"))
        self.assertEqual(rows["C4"]["status"], "none")
        self.assertEqual(cm.flow_rows(self.cid, step=3, status="same")["total"], 2)

        meta = cm.get(self.cid)                                          # only name and address on the same record
        meta["flow"] = [{"groups": ["Name", "Address"]}, {"groups": ["Nope"]}]
        cm.save_meta(meta)
        self.assertEqual(cm.flow_of(meta), [{"groups": ["Name", "Address"], "mode": "score"}])
        self.assertTrue(cm.summary(self.cid)["stale"])
        summary = cm.run(self.cid, lambda done, message: None)
        self.assertEqual(summary["flow"]["counts"]["same"], 2)          # C1 and C2 have both on one record
        self.assertEqual(summary["flow"]["counts"]["empty"], 1)         # C7 has no name

    def test_flow_scores_all_groups_together(self):
        """The default: a step picks the record by its groups, the score is all the flow's groups on that record.
        A name found with another address is not found by the Name step; the same name and address still is."""
        self._with_nameless_row()
        meta = cm.get(self.cid)
        self.assertEqual(meta["settings"]["flow_score"], "all")
        summary = cm.run(self.cid, lambda done, message: None)
        self.assertEqual(summary["last_run"]["settings"]["flow_score"], "all")
        rows = {r["b_id"]: r for r in cm.flow_rows(self.cid)["rows"]}
        self.assertEqual((rows["C1"]["status"], rows["C1"]["step_label"]), ("same", "Name + Address"))
        self.assertEqual(rows["C2"]["step_label"], "Tax & IDs")         # the tax number, name and address agree
        blue = rows["C3"]                                               # Blue Ocean: same name, new address
        self.assertNotEqual(blue["status"], "same")
        self.assertTrue(blue["score"] is None or blue["score"] < 90)
        self.assertEqual(blue["final"], "new_detail")                   # What to load: the address is new
        self.assertNotEqual(rows["C6"]["status"], "same")                # Blue Ocean's address under another name
        self.assertTrue(all(g["in_step"] for g in rows["C1"]["groups"] if g["name"] in ("Name", "Address")))
        steps = {s["label"]: s["same"] for s in summary["flow"]["steps"]}
        self.assertEqual(steps["Name"], 0)

    def test_stacked_tables_leave_no_record_with_name_and_address(self):
        """IFS exported as a customer table and an address table, both ticked as main: stacked, the rows of the
        customer table carry the country but no address. The Name + Address step skips them all."""
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        info = "CUSTOMER_ID;CUSTOMER_NAME;COUNTRY;VAT_NO\nC1;SHARMA STEEL TRADERS LIMITED;IN;\nC4;Gupta Steel Traders;IN;\n"
        addr = "CUSTOMER_ID;ADDRESS1;ZIP_CODE;CITY;COUNTRY\nC1;M.G. Road 12;560001;Bangalore;IN\nC4;MG Road 7;560001;Bangalore;IN\n"
        cm.add_files(self.cid, "b", [("IFS_info.csv", info.encode()), ("IFS_address.csv", addr.encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["main"] = [f["tables"][0]["id"] for f in meta["sides"]["b"]["files"]]
        meta["sides"]["b"]["joins"] = []
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)
        meta["mapping"] = cm.suggest_mapping(cm.dataset(self.cid, meta, "a"), cm.dataset(self.cid, meta, "b"))
        meta["flow"] = None
        cm.save_meta(meta)
        step = next(s for s in cm.run(self.cid, lambda done, message: None)["flow"]["steps"] if s["label"] == "Name + Address")
        self.assertEqual((step["open_before"], step["same"], step["skipped"]), (4, 0, 4))
        self.assertEqual(step["missing"], {"Name": 2, "Address": 2})     # country alone is no address

    def test_combined_fuzzy_score_of_a_step(self):
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        cm.add_files(self.cid, "b", [("IFS_customers.csv", (IFS + "C8;Verma Steel;MG Road 40;560001;Bangalore;IN;\n").encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        meta["flow"] = [{"groups": ["Name", "Address"]}]
        meta["settings"]["flow_score"] = "step"
        cm.save_meta(meta)
        cm.run(self.cid, lambda done, message: None)
        row = next(r for r in cm.flow_rows(self.cid)["rows"] if r["b_id"] == "C8")
        names = {g["name"]: g["score"] for g in row["groups"]}
        self.assertLess(names["Name"], 90)                               # "Traders" missing: similar on its own
        self.assertEqual(names["Address"], 100)
        self.assertEqual((row["status"], row["a_id"]), ("same", "0000000002"))   # together: one fuzzy score
        self.assertGreaterEqual(row["score"], 90)
        orange = next(r for r in cm.flow_rows(self.cid)["rows"] if r["b_id"] == "C6")
        self.assertEqual(orange["status"], "none")                       # same address, other name: not found
        meta = cm.get(self.cid)
        meta["flow"] = [{"groups": ["Name", "Address"], "mode": "each"}]
        cm.save_meta(meta)
        cm.run(self.cid, lambda done, message: None)
        row = next(r for r in cm.flow_rows(self.cid)["rows"] if r["b_id"] == "C8")
        self.assertEqual(row["status"], "check")                         # strict: the name alone is not the same

    def test_repeated_within_the_file_to_load(self):
        meta = cm.get(self.cid)
        cm.remove_file(self.cid, "b", meta["sides"]["b"]["files"][0]["id"])
        cm.add_files(self.cid, "b", [("IFS_customers.csv", (IFS + "C9;Green Field Farms Ltd;Farm Lane 1;10001;New York;US;\n").encode())])
        meta = cm.get(self.cid)
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID"]
        cm.save_meta(meta)
        summary = cm.run(self.cid, lambda done, message: None)
        g = [x["name"] for x in summary["by_group"]].index("Address")
        self.assertEqual(summary["by_group"][g]["repeated_in_b"], 2)     # C5 and C9: same address, both new
        self.assertEqual({r["b_id"] for r in cm.group_rows(self.cid, g, repeated=True)["rows"]}, {"C5", "C9"})

    def test_changed_setup_marks_results_stale(self):
        cm.run(self.cid, lambda done, message: None)
        meta = cm.get(self.cid)
        meta["mapping"] = meta["mapping"][:1]
        cm.save_meta(meta)
        self.assertTrue(cm.summary(self.cid)["stale"])

    def test_files_read_before_the_reader_changed_are_read_again(self):
        meta = cm.get(self.cid)
        f = meta["sides"]["b"]["files"][0]
        f.pop("reader")
        f["tables"][0]["columns"] = ["CUSTOMER_ID;CUSTOMER_NAME;ADDRESS1"]           # as the old reader saw it
        meta["sides"]["b"]["id_cols"] = ["CUSTOMER_ID;CUSTOMER_NAME;ADDRESS1"]
        cm.save_meta(meta)
        meta = cm.reread_old_files(self.cid)
        b = meta["sides"]["b"]
        self.assertEqual(len(b["files"][0]["tables"][0]["columns"]), 7)
        self.assertEqual(b["id_cols"], ["CUSTOMER_ID"])
        self.assertEqual(b["files"][0]["reader"], cm.READER)

    def test_needs_a_mapping(self):
        meta = cm.get(self.cid)
        meta["mapping"] = []
        cm.save_meta(meta)
        with self.assertRaises(ValueError):
            cm.run(self.cid, lambda done, message: None)


class ApiTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.patch = mock.patch.object(cm, "MATCH_DIR", Path(self.tmp.name))
        self.patch.start()
        self.rules = mock.patch.object(match_checks, "_rules", return_value=NO_RULES)
        self.rules.start()
        self.addCleanup(self.rules.stop)
        refs = mock.patch.object(match_checks, "_references", return_value={})
        refs.start()
        self.addCleanup(refs.stop)
        self.saved = []
        self.save = mock.patch("app.services.match_reports.save", side_effect=self._save)
        self.save.start()
        self.client = TestClient(app)

    def _save(self, meta, summary, content, note=""):
        self.saved.append((meta["id"], summary["counts"], len(content), note))
        return {"report_id": "r1", "note": note}

    def tearDown(self):
        self.save.stop()
        self.patch.stop()
        self.tmp.cleanup()

    def test_flow_stores_report_when_done(self):
        c = self.client
        meta = c.post("/match/comparisons", json={"name": "Cust", "label_a": "ECC", "label_b": "IFS"}).json()["data"]
        cid = meta["id"]
        r = c.post(f"/match/{cid}/files/a", files=[("files", ("KNA1.txt", KNA1.encode())), ("files", ("x.pdf", b"%PDF"))])
        self.assertEqual(len(r.json()["errors"]), 1)                    # the pdf is refused alone
        c.post(f"/match/{cid}/files/b", files=[("files", ("IFS.csv", io.BytesIO(IFS.encode())))])
        cols = c.get(f"/match/{cid}/columns").json()["data"]
        self.assertEqual(cols["b"]["rows"], 6)
        mapping = c.post(f"/match/{cid}/suggest").json()["data"]
        self.assertTrue(mapping)
        c.put(f"/match/{cid}/setup", json={"mapping": mapping, "settings": {"match": 90, "review": 70}})
        job = c.post(f"/match/{cid}/run").json()["data"]["job"]
        for _ in range(100):
            state = c.get(f"/match/jobs/{job}").json()["data"]
            if state["state"] in ("done", "failed") and (state.get("report") or {}).get("state") != "saving":
                break
            time.sleep(0.1)
        self.assertEqual(state["state"], "done", state)
        self.assertEqual(state["report"]["state"], "saved")
        self.assertEqual(self.saved[0][0], cid)
        self.assertEqual(self.saved[0][3], "Saved when the run ended")
        self.assertGreater(self.saved[0][2], 1000)                       # an Excel file
        rows = c.get(f"/match/{cid}/results?limit=10").json()["data"]
        self.assertEqual(rows["total"], 6)
        summary = c.get(f"/match/{cid}").json()["summary"]
        g = next(x for x in summary["by_group"] if x["name"] == "Address")
        rows_g = c.get(f"/match/{cid}/groups/{g['index']}/rows", params={"status": "found"}).json()["data"]
        self.assertEqual(rows_g["total"], g["counts"]["found"])
        rows_f = c.get(f"/match/{cid}/flow/rows", params={"status": "same"}).json()["data"]
        self.assertEqual(rows_f["total"], summary["flow"]["counts"]["same"])
        pattern = rows["rows"][0]["pattern"]
        only = c.get(f"/match/{cid}/results", params={"pattern": pattern}).json()["data"]
        self.assertTrue(all(r["pattern"] == pattern for r in only["rows"]))
        r = c.get(f"/match/{cid}/download?what=load")
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.content.startswith(b"PK"))
        self.assertEqual(c.post(f"/match/{cid}/reports", json={"note": "after review"}).status_code, 200)
        self.assertEqual(self.saved[-1][3], "after review")
        self.assertEqual(c.get("/cross-match").status_code, 200)

    def test_field_picked_on_one_side_is_kept(self):
        c = self.client
        cid = c.post("/match/comparisons", json={"name": "x"}).json()["data"]["id"]
        meta = c.put(f"/match/{cid}/setup", json={"mapping": [{"a": "NAME1", "b": ""}, {"a": "", "b": ""}],
                                                  "groups": [{"name": "Name", "role": "record"}]}).json()["data"]
        self.assertEqual(meta["mapping"], [{"a": "NAME1", "b": "", "method": "text", "group": "Name", "weight": 0.0, "key": False}])
        self.assertEqual(c.post(f"/match/{cid}/run").status_code, 400)   # no complete pair yet

    def test_combinations_saved_and_reset(self):
        c = self.client
        cid = c.post("/match/comparisons", json={"name": "x"}).json()["data"]["id"]
        mapping = [{"a": "STRAS", "b": "ADDRESS1", "method": "address", "group": "Address", "weight": 3},
                   {"a": "ORT01", "b": "CITY", "method": "text", "group": "Address", "weight": 1},
                   {"a": "PSTLZ", "b": "ZIP_CODE", "method": "code", "group": "Address", "weight": 2}]
        body = c.put(f"/match/{cid}/setup", json={"mapping": mapping}).json()
        self.assertEqual([r["fields"] for r in body["rules"]],
                         [["ADDRESS1", "CITY", "ZIP_CODE"], ["ADDRESS1", "ZIP_CODE"], ["ADDRESS1", "CITY"], ["ADDRESS1"]])
        body = c.put(f"/match/{cid}/setup", json={"mapping": mapping, "rules": [
            {"group": "Address", "fields": ["ZIP_CODE", "CITY"], "effect": "check"}, {"fields": ["NOT_MAPPED"]}]}).json()
        self.assertEqual(body["rules"], [{"group": "Address", "fields": ["ZIP_CODE", "CITY"], "effect": "check", "decides": False}])
        self.assertEqual(c.get(f"/match/{cid}").json()["rules"], body["rules"])
        body = c.put(f"/match/{cid}/setup", json={"mapping": mapping, "rules": None}).json()
        self.assertEqual(len(body["rules"]), 4)                          # back to the suggested ones
        zip_pair = next(m for m in body["data"]["mapping"] if m["b"] == "ZIP_CODE")
        self.assertEqual(zip_pair["method"], "postcode")                 # sent as code (an old page): a postcode
        meta = cm.get(cid)
        meta["mapping"][2]["method"] = "code"                            # a map saved before the postcode method
        (cm._dir(cid) / "meta.json").write_text(json.dumps(meta), encoding="utf-8")
        self.assertEqual(cm.get(cid)["mapping"][2]["method"], "postcode")
        meta["mapping"][2]["method"] = "exact"                           # a strict compare stays possible
        cm.save_meta(meta)
        self.assertEqual(cm.get(cid)["mapping"][2]["method"], "exact")
        self.assertEqual(body["flow"], [{"groups": ["Address"], "mode": "score"}])
        mapping.append({"a": "NAME1", "b": "CUSTOMER_NAME", "method": "name", "group": "Name", "weight": 5})
        body = c.put(f"/match/{cid}/setup", json={"mapping": mapping, "groups": [{"name": "Name", "role": "record"},
                                                                                {"name": "Address", "role": "detail"}],
                                                  "flow": [{"groups": ["Address", "Name"], "mode": "each"}, {"groups": ["Name"]}]}).json()
        self.assertEqual(body["flow"], [{"groups": ["Address", "Name"], "mode": "each"}, {"groups": ["Name"], "mode": "score"}])
        body = c.put(f"/match/{cid}/setup", json={"flow": None}).json()
        self.assertEqual([st["groups"] for st in body["flow"]], [["Name", "Address"], ["Name"], ["Address"]])

    def test_unknown_comparison(self):
        self.assertEqual(self.client.get("/match/abcdefabcdef").status_code, 404)
        self.assertEqual(self.client.get("/match/../etc").status_code, 404)


if __name__ == "__main__":
    unittest.main()

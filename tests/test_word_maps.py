"""Word mappings: company names and addresses written differently are compared as one form."""

import tempfile
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd

from app.services import cross_match as cm, word_maps


def norm(value, method):
    return cm.normalize(pd.Series([value]), method)[0]


class BuiltInTests(unittest.TestCase):
    def test_company_names(self):
        same = [("Sharma Steel Traders Limited", "Sharma Steel Trading Co. Ltd."),
                ("ACME International Pvt. Ltd.", "Acme Int'l Private Limited"),
                ("Global Technologies Solutions S.A.", "Global Tech Solution SA"),
                ("Bharat Engineering Works", "Bharat Engg. Works"),
                ("Kumar Brothers & Sons", "Kumar Bros"),
                ("Müller Maschinenbau GmbH & Co. KG", "Mueller Maschinenbau AG".replace("ue", "u")),
                ("Saint Gobain Glass", "St. Gobain Glass"),
                ("Delta Manufacturing Corp", "Delta Mfg. Corporation"),
                ("Apex Pharmaceuticals Laboratories", "Apex Pharma Labs")]
        for a, b in same:
            self.assertEqual(norm(a, "name"), norm(b, "name"), (a, b))
        self.assertNotEqual(norm("Sharma Steel", "name"), norm("Verma Steel", "name"))
        self.assertEqual(norm("S A Builders", "name"), "S A BUILDERS")      # initials stay: S.A. only at the end

    def test_addresses(self):
        same = [("12 Mount Road, North Block", "12 Mt Rd N Blk"),
                ("Fort Street 5, Suite 200", "Ft St 5 Ste 200"),
                ("4th Floor, Centre Point Building", "Fourth Flr Center Pt Bldg"),
                ("P.O. Box 77", "PO Box 77"),
                ("221 Mountain View Parkway", "221 Mtn View Pkwy"),
                ("Opposite Mahatma Gandhi Road", "Opp. MG Rd")]
        for a, b in same:
            self.assertEqual(norm(a, "address"), norm(b, "address"), (a, b))
        self.assertNotEqual(norm("Mount Road", "address"), norm("Mountain Road", "address"))   # MT vs MTN

    def test_city_and_free_text_only_place_words(self):
        self.assertEqual(norm("Ft. Lauderdale", "text"), norm("Fort Lauderdale", "text"))
        self.assertEqual(norm("St. Louis", "text"), norm("Saint Louis", "text"))
        self.assertEqual(norm("San Jose", "text"), "SAN JOSE")
        self.assertEqual(norm("Bangalore City", "text"), "BANGALORE CITY")


class CustomTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.patch = mock.patch.object(word_maps, "CUSTOM_FILE", Path(self.tmp.name) / "word_maps.json")
        self.patch.start()
        word_maps._cache["version"] = None

    def tearDown(self):
        self.patch.stop()
        word_maps._cache["version"] = None
        self.tmp.cleanup()

    def test_own_mappings(self):
        before = word_maps.fingerprint()
        self.assertNotEqual(norm("Koramangala", "address"), norm("KML", "address"))
        word_maps.set_custom("address", "kml", "Koramangala")
        self.assertEqual(norm("KML 5th Block", "address"), norm("Koramangala 5th Block", "address"))
        self.assertNotEqual(word_maps.fingerprint(), before)                # results computed before are stale
        listing = word_maps.listing()
        self.assertEqual(listing["address"][0]["custom"], ["KML"])           # yours first
        word_maps.set_custom("company", "Tata Consultancy Services", "TCS")
        self.assertEqual(norm("TCS Ltd", "name"), norm("Tata Consultancy Services Limited", "name"))
        word_maps.remove_custom("address", "KML")
        self.assertNotEqual(norm("KML", "address"), norm("Koramangala", "address"))
        with self.assertRaises(ValueError):
            word_maps.set_custom("address", "", "X")


if __name__ == "__main__":
    unittest.main()

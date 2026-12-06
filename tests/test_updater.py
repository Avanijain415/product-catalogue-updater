"""Run with:  python -m unittest discover -s tests -v"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from catalogue_updater.matcher import Matcher, build_groups, CatalogueRow  # noqa: E402
from catalogue_updater.normalize import (TextNormalizer, Size, parse_number,  # noqa: E402
                                         parse_size_text, sizes_match, to_size)
from catalogue_updater.updater import (REVIEW, UNMATCHED, UPDATED, load_config,  # noqa: E402
                                       read_manual_mappings, run)

CFG = load_config(ROOT / "config.json")
PRODUCTS = ROOT / "input" / "Product Details XL.xls"
FARMER = ROOT / "input" / "Farmer Extract XL.xls"


class TestNormalize(unittest.TestCase):
    def test_numbers(self):
        self.assertEqual(parse_number("₹ 1,250.50"), 1250.5)
        self.assertEqual(parse_number("Rs 45"), 45)
        self.assertIsNone(parse_number("  "))
        with self.assertRaises(ValueError):
            parse_number("abc")

    def test_sizes(self):
        self.assertEqual(to_size(0.25, "kg"), Size("mass", 250, 250, 250))
        self.assertEqual(to_size(1, "Bundle").dim, "bundle")
        self.assertEqual(to_size(1, "250gm").amount, 250)          # quantity inside unit
        rng = parse_size_text("950 - 1050 gm")
        self.assertTrue(sizes_match(to_size(1, "kg"), rng))
        self.assertFalse(sizes_match(to_size(0.25, "kg"), to_size(500, "gm")))
        self.assertEqual(parse_size_text("Cauliflower, 1 pc").dim, "count")

    def test_tokens(self):
        n = TextNormalizer(CFG)
        self.assertEqual(n.tokens("Mint Leaves"), ["mint", "leaf"])
        self.assertEqual(n.tokens("Pudina"), ["mint"])
        self.assertEqual(n.tokens("Shimla Mirch (Yellow)"), ["capsicum", "yellow"])
        self.assertEqual(n.farmer_profile("Cauliflower, 1 pc")[0], ["cauliflower"])
        aliases, extra = n.catalogue_profile("Rose Apple/Panneer - Natural")
        self.assertIn(["rose", "apple"], aliases)


def _rows():
    def row(r, name, q, u, var=""):
        return CatalogueRow(r, name, var, r, 10, 10, 0, to_size(q, u), parse_size_text(var), "")
    return [row(2, "Yellow Capsicum - Natural", 250, "gm"), row(3, "Yellow Capsicum - Natural", 500, "gm"),
            row(4, "Red Capsicum - Natural", 250, "gm"), row(5, "Palak / Spinach - Natural", 1, "Bundle"),
            row(6, "Baby Spinach", 1, "Bundle"), row(7, "Malbar Spinach - Natural", 1, "Bundle"),
            row(8, "Raw Banana (For Curry) - Natural", 1, "Piece"), row(9, "Banana Flower", 1, "Piece"),
            row(10, "Karpooravalli Banana - Natural", 500, "gm"), row(11, "Nendran Banana - Natural", 500, "gm"),
            row(12, "Kanji Traditional Drink (Beetroot)", 250, "ml")]


class TestMatcher(unittest.TestCase):
    def setUp(self):
        self.n = TextNormalizer(CFG)
        self.m = Matcher(build_groups(_rows(), self.n), CFG)

    def top(self, name):
        return self.m.rank(self.n.farmer_profile(name)[0])

    def test_word_order_and_spelling(self):
        self.assertEqual(self.top("Capsicum Yellow")[0].group.name, "Yellow Capsicum - Natural")
        self.assertEqual(self.top("Yelow Capsicam")[0].group.name, "Yellow Capsicum - Natural")
        self.assertGreaterEqual(self.top("Yelow Capsicam")[0].score, 0.85)

    def test_alias_and_distractors(self):
        best = self.top("Palak")[0]
        self.assertEqual(best.group.name, "Palak / Spinach - Natural")
        self.assertEqual(best.score, 1.0)
        self.assertEqual(self.top("Banana Raw")[0].group.name, "Raw Banana (For Curry) - Natural")

    def test_colour_must_match(self):
        red = [c for c in self.top("Yellow Capsicum") if c.group.name.startswith("Red")][0]
        self.assertLess(red.score, CFG["matching"]["review_threshold"])

    def test_variant_by_pack_size(self):
        g = [g for g in self.m.groups if g.name.startswith("Yellow")][0]
        row, _ = self.m.resolve_variant(g, to_size(0.25, "kg"))
        self.assertEqual(row.row, 2)
        row, note = self.m.resolve_variant(g, to_size(2, "kg"))
        self.assertIsNone(row)
        self.assertIn("not in catalogue", note)


def _write_messy_extract(path):
    """Columns reordered, misspellings, regional names, bad and missing values."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Delivery"
    ws.append(["Weekly delivery note"])                       # junk title row above header
    ws.append(["MRP", "Sale Price", "Item Name", "Unit", "Pack Size", "Delivered Quantity", "Ordered Qty"])
    ws.append([130, 125, "capsicam yelow", "kg", 0.5, 1, 1])                 # spelling + order, 500 g pack
    ws.append(["30", "₹29", "Spinach Palak", "Bundle", 1, 10, 10])           # text numbers
    ws.append([None, 22, "Raw Banana", "Piece", 1, 3, 3])                    # MRP missing
    ws.append([20, 24, "Raw Banana", "Piece", 1, 2, 2])                      # duplicate line, sale > MRP
    ws.append([60, 59, "Chukandar", "kg", 0.5, "two", 1])                    # regional name, bad qty
    ws.append([50, 45, "Banana", "kg", 1, 1, 1])                             # ambiguous
    ws.append([None, None, None, None, None, None, None])                    # blank row
    ws.append([40, 35, "Dragon Fruit", "Piece", 1, 3, 3])                    # not in catalogue
    wb.save(path)


class TestEndToEnd(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_assignment_files(self):
        res = run(PRODUCTS, FARMER, self.tmp, ROOT / "config.json", mappings_path=None)
        status = {o.line.name: o.status for o in res.outcomes}
        self.assertEqual(status, {
            "Cauliflower, 1 pc": UNMATCHED, "Palak": UPDATED, "Yellow Capsicum": UPDATED,
            "Lettuce Green": UNMATCHED, "Mint Leaves": UNMATCHED, "Raw Banana": UPDATED,
            "Papaya": UPDATED, "Beetroot Ooty": UNMATCHED, "Rose Apple": REVIEW})
        self.assertTrue(res.integrity_ok, res.integrity_msg)
        ws = openpyxl.load_workbook(res.output_file).active
        # (row, price, mrp, stock) after update
        expected = {89: (29, 30, 1035), 517: (55, 55, 8), 527: (21, 25, 5), 522: (55, 55, 8)}
        for r, vals in expected.items():
            self.assertEqual((ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 7).value), vals, r)
        self.assertEqual(ws.cell(518, 7).value, 2)    # 500 g capsicum untouched

    def test_stock_mode_delivered(self):
        res = run(PRODUCTS, FARMER, self.tmp, ROOT / "config.json", stock_mode="delivered")
        ws = openpyxl.load_workbook(res.output_file).active
        self.assertEqual(ws.cell(517, 7).value, 2)

    def test_messy_extract(self):
        farmer = self.tmp / "messy.xlsx"
        _write_messy_extract(farmer)
        res = run(PRODUCTS, farmer, self.tmp, ROOT / "config.json")
        by = {}
        for o in res.outcomes:
            by.setdefault(o.line.name, []).append(o)
        self.assertEqual(by["capsicam yelow"][0].target.row, 518)          # 500 g variant
        self.assertEqual(by["Spinach Palak"][0].target.row, 89)
        self.assertEqual(by["Banana"][0].status, REVIEW)
        self.assertEqual(by["Dragon Fruit"][0].status, UNMATCHED)
        self.assertTrue(res.integrity_ok, res.integrity_msg)
        msgs = " | ".join(i.message for i in res.issues)
        self.assertIn("is not a number", msgs)                            # "two"
        self.assertIn("mrp missing", msgs)
        self.assertIn("NOT updated", msgs)                                # sale > MRP
        self.assertIn("map to catalogue row 527", msgs)                   # duplicate lines
        ws = openpyxl.load_workbook(res.output_file).active
        self.assertEqual(ws.cell(527, 7).value, 1 + 3 + 2)                # stock summed
        self.assertEqual(ws.cell(527, 5).value, 22)                       # valid price kept
        self.assertEqual(ws.cell(89, 5).value, 29)

    def test_manual_mapping(self):
        mp = self.tmp / "map.csv"
        mp.write_text("# comment\nfarmer_product_name,action,item_code,note\n"
                      "Rose Apple,MAP,22000,approved\nMint Leaves,IGNORE,,\n", encoding="utf-8")
        self.assertEqual(read_manual_mappings(mp)["rose apple"], ("MAP", "22000"))
        res = run(PRODUCTS, FARMER, self.tmp, ROOT / "config.json", mappings_path=mp)
        st = {o.line.name: o for o in res.outcomes}
        self.assertEqual(st["Rose Apple"].status, UPDATED)
        self.assertEqual(st["Rose Apple"].target.row, 68)
        self.assertEqual(st["Mint Leaves"].status, "IGNORED")


if __name__ == "__main__":
    unittest.main()

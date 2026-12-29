import sys
import tempfile
import unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import desktop_app as desktop
class CollectTests(unittest.TestCase):
    def test_collect_files_ignores_temp_and_non_excel(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "b.xlsx").write_bytes(b"x")
            (folder / "a.xls").write_bytes(b"x")
            (folder / "c.txt").write_text("x", encoding="utf-8")
            (folder / "~$temp.xls").write_bytes(b"x")
            self.assertEqual([p.name for p in desktop.collect_excel_files(folder)], ["a.xls", "b.xlsx"])
            self.assertEqual(desktop.collect_excel_files(folder / "c.txt"), [])
            self.assertEqual(desktop.collect_excel_files(folder / "a.xls"), [folder / "a.xls"])
            combined = desktop.collect_input_paths([folder / "a.xls", folder, folder / "a.xls"])
            self.assertEqual([p.name for p in combined], ["a.xls", "b.xlsx"])
class FilterOrderTests(unittest.TestCase):
    def setUp(self):
        self.items = [
            {"id": "1", "spec_text": "BV 1", "model": "BV", "spec": "1", "voltage": "0.45/0.75kV", "sheet": "电线"},
            {"id": "2", "spec_text": "YJV 1*1.5", "model": "YJV", "spec": "1*1.5", "voltage": "0.6/1kV", "sheet": "电缆"},
            {"id": "3", "spec_text": "N-YJV 1*1.5", "model": "N-YJV", "spec": "1*1.5", "voltage": "0.6/1kV", "sheet": "电缆"},
            {"id": "4", "spec_text": "JXN-0.5KV 0.75", "model": "JXN-0.5KV", "spec": "0.75", "voltage": "0.5kV", "sheet": "电线"},
        ]
    def test_filter_by_voltage_and_query(self):
        self.assertEqual([i["id"] for i in desktop.filter_items(self.items, "0.5kV", "jxn 0.75")], ["4"])
        self.assertEqual([i["id"] for i in desktop.filter_items(self.items, "全部", "1*1.5")], ["2", "3"])
        self.assertEqual([i["id"] for i in desktop.filter_items(self.items, "0.6/1kV", "yjv 1*1.5")], ["2", "3"])
        self.assertEqual(desktop.filter_items(self.items, "全部", "不存在"), [])
    def test_order_quotes_copper_and_date(self):
        quotes = [
            {"name": "c.xls", "copper_price": 102000, "date_sort": 1117},
            {"name": "a.xls", "copper_price": 100000, "date_sort": 1226},
            {"name": "b.xls", "copper_price": 100000, "date_sort": 1117},
            {"name": "d.xls", "copper_price": None, "date_sort": 1101},
        ]
        by_copper = desktop.order_quotes(quotes, "copper")
        self.assertEqual([q["name"] for q in by_copper], ["b.xls", "a.xls", "c.xls", "d.xls"])
        by_date = desktop.order_quotes(quotes, "date")
        self.assertEqual([q["name"] for q in by_date], ["d.xls", "b.xls", "c.xls", "a.xls"])
class FormatTests(unittest.TestCase):
    def test_number_formatting(self):
        self.assertEqual(desktop.fmt_int(None), "—")
        self.assertEqual(desktop.fmt_int(9876), "9,876")
        self.assertEqual(desktop.fmt_signed_slope(7.634223), "+7.634")
        self.assertEqual(desktop.fmt_signed_slope(21.164835), "+21.16")
        self.assertEqual(desktop.fmt_signed_slope(-1.5), "-1.500")
        self.assertEqual(desktop.fmt_axis(1234.5), "1,234.5")
        ticks = desktop.nice_ticks(0, 100, 4)
        self.assertTrue(len(ticks) >= 2 and ticks[0] == 0 and ticks[-1] <= 100 and ticks == sorted(ticks))
if __name__ == "__main__":
    unittest.main(verbosity=2)
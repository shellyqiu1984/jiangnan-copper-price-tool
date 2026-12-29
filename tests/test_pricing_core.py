import io
import sys
import unittest
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook
import pricing_core as core
def make_xlsx(rows, title="报价"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for row in rows:
        ws.append(row)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
class DetectionTests(unittest.TestCase):
    def setUp(self):
        self.rules = core.load_rules()
    def test_copper_from_text(self):
        self.assertEqual(core.detect_copper_in_text("某报价12.26铜价101000"), (101000, "101000"))
        self.assertEqual(core.detect_copper_in_text("铜价101,000元/吨"), (101000, "101,000"))
        self.assertIsNone(core.detect_copper_in_text("某报价12.26"))
        self.assertEqual(core.detect_copper_in_text("铜价：99,000 元/吨"), (99000, "99,000"))
    def test_copper_source_priority_and_conflict(self):
        price, source, raw, warnings = core.detect_copper_price("测试铜价101000.xls", ["铜价99000"], ["铜价 108000 元/吨"])
        self.assertEqual(price, 101000)
        self.assertEqual(source, "文件名")
        self.assertEqual(len(warnings), 2)
        price, source, raw, warnings = core.detect_copper_price("无价格.xlsx", ["报价"], ["铜价：95,500元/吨"])
        self.assertEqual(price, 95500)
        self.assertEqual(source, "表内文字")
    def test_date_label(self):
        self.assertEqual(core.detect_date_label("报价12.26铜价101000.xls"), ("12.26", 1226))
        self.assertEqual(core.detect_date_label("报价12.11 铜价97500.xls"), ("12.11", 1211))
        self.assertEqual(core.detect_date_label("无日期报价.xls"), (None, 999999))
    def test_price_parser(self):
        self.assertEqual(core.parse_price("1,139"), 1139.0)
        self.assertEqual(core.parse_price("￥1 200元"), 1200.0)
        self.assertEqual(core.parse_price("0"), 0.0)
        self.assertIsNone(core.parse_price("-"))
        self.assertIsNone(core.parse_price("待定"))
        self.assertIsNone(core.parse_price(""))
    def test_voltage_classification(self):
        cases = {
            "BV 1": ("0.45/0.75kV", "按型号标准推定"),
            "KVV 2*0.75": ("0.45/0.75kV", "按型号标准推定"),
            "RVV 3*1.5": ("0.3/0.5kV", "按型号标准推定"),
            "RVS 2*1": ("0.3kV", "按型号标准推定"),
            "JXN-0.5KV 1.5": ("0.5kV", "型号明示"),
            "YJV 1*1.5": ("0.6/1kV", "按型号标准推定"),
            "YJV-8.7KV 1*25": ("8.7kV", "型号明示"),
            "YJV22-12KV 3*630": ("12kV", "型号明示"),
            "YJV62-8.7KV 1*25": ("8.7kV", "型号明示"),
        }
        for spec, expected in cases.items():
            self.assertEqual(core.classify_voltage(spec, self.rules), expected, spec)
        self.assertEqual(core.classify_voltage("NEWTYPE 1*2", self.rules)[0], "未分类")
class ParsingTests(unittest.TestCase):
    def setUp(self):
        self.rules = core.load_rules()
    def test_synthetic_xlsx_no_copper(self):
        data = make_xlsx([["BV 1", 1234], ["BV 2.5", "2,000"], ["YJV 1*1.5", 2500]])
        info = core.parse_workbook(data, "测试无铜价报价.xlsx", rules=self.rules)
        self.assertEqual(info["status"], "warning")
        self.assertIsNone(info["copper_price"])
        self.assertEqual(info["record_count"], 3)
        self.assertEqual(info["valid_count"], 3)
        self.assertEqual({r["spec_text"] for r in info["records"]}, {"BV 1", "BV 2.5", "YJV 1*1.5"})
        summary = core.build_summary([info], self.rules)
        self.assertEqual(summary["totals"]["items"], 3)
        self.assertIsNone(summary["quotes"][0]["copper_price"])
        self.assertIsNone(summary["items"][0]["stats"]["slope_per_1000"])
        self.assertTrue(any("未识别到铜价" in message for message in info["warnings"]))
    def test_synthetic_linear_relationship_and_duplicate_copper(self):
        a = core.parse_workbook(make_xlsx([["BV 1", 100], ["YJV 1*1.5", 200]]), "测试铜价100000.xlsx", rules=self.rules)
        b = core.parse_workbook(make_xlsx([["BV 1", 104], ["YJV 1*1.5", 204]]), "测试铜价102000.xlsx", rules=self.rules)
        c = core.parse_workbook(make_xlsx([["BV 1", 106], ["YJV 1*1.5", 206]]), "测试铜价102000-第二次.xlsx", rules=self.rules)
        for info in (a, b, c):
            self.assertEqual(info["status"], "ok")
        summary = core.build_summary([a, b, c], self.rules)
        self.assertEqual(summary["totals"]["items"], 2)
        item = next(x for x in summary["items"] if x["spec_text"] == "BV 1")
        self.assertAlmostEqual(item["stats"]["slope_per_1000"], 2.5, places=5)
        self.assertAlmostEqual(item["stats"]["same_copper_spread"], 2.0, places=6)
        self.assertEqual(item["stats"]["valid_count"], 3)
        self.assertEqual(item["stats"]["quote_count"], 3)
        self.assertLess(item["stats"]["r2"], 0.95)
    def test_bad_file_returns_error_record(self):
        info = core.parse_workbook(b"this is not a workbook", "坏文件_铜价101000.xls", rules=self.rules)
        self.assertEqual(info["status"], "error")
        self.assertTrue(info["error"])
        self.assertEqual(info["record_count"], 0)
if __name__ == "__main__":
    unittest.main(verbosity=2)
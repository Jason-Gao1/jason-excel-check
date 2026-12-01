import hashlib
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook

from jason_excel_check import check_workbook

class TestCheck(unittest.TestCase):
    def build(self, rows):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        path = Path(tmp.name) / "test.xlsx"
        wb = Workbook()
        for row in rows:
            wb.active.append(row)
        wb.save(path)
        return path

    def test_inventory(self):
        p = self.build([["商品编码", "库位", "数量"], ["0007","A",1], ["0007","B",2],
                        ["0008","A",3], ["0008","A",4], [None,"B",5], ["0009","A",6]])
        before = hashlib.sha256(p.read_bytes()).digest()
        result = check_workbook(p, aliases={"sku":["商品编码"],"bin":["库位"]},
                                required=["sku","bin"],key=["sku","bin"])
        self.assertEqual((result["rows_checked"],result["rows_accepted"],result["rows_flagged"]),(6,3,3))
        self.assertEqual([(i["code"],i["row"]) for i in result["issues"]],
                         [("duplicate_key",4),("duplicate_key",5),("missing_value",6)])
        self.assertEqual(hashlib.sha256(p.read_bytes()).digest(), before)

    def test_collision(self):
        p = self.build([["title"], ["商品编码","ＳＫＵ"], ["0010","10"]])
        r = check_workbook(p, header_row=2, aliases={"sku":["商品编码"]},key=["sku"])
        self.assertEqual(r["issues"],[{"code":"header_collision","row":2,"columns":["A","B"],"field":"sku"}])
        self.assertFalse(r["header_valid"])

    def test_types_and_row_numbers(self):
        p = self.build([["sku"], ["0007"], [7], [None], ["=1+6"], ["0007 "]])
        r = check_workbook(p, key=["sku"])
        self.assertEqual(r["rows_accepted"],1)
        self.assertEqual([i["row"] for i in r["issues"]], [2,5,6])

    def test_bad_alias(self):
        p = self.build([["a","b"]])
        with self.assertRaises(ValueError):
            check_workbook(p, aliases={"a":["same"],"b":["same"]})

    def test_missing_header(self):
        p = self.build([["sku"], ["0007"]])
        self.assertEqual(check_workbook(p,required=["bin"])["issues"][0]["code"],"missing_header")

    def test_empty(self):
        p = self.build([])
        self.assertEqual(check_workbook(p)["issues"][0]["code"],"empty_header")

# -*- coding: utf-8 -*-
"""xlkit 单元测试：python -m unittest discover -s tests -v"""
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import xlkit  # noqa: E402


def _write(df, path):
    df.to_excel(path, index=False)
    return path


class XlkitTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_merge_adds_source_column(self):
        a = _write(pd.DataFrame({"订单号": ["A1", "A2"], "金额": [10, 20]}), self.dir / "a.xlsx")
        b = _write(pd.DataFrame({"订单号": ["B1"], "金额": [30]}), self.dir / "b.xlsx")
        out = xlkit.merge_tables([a, b])
        self.assertEqual(len(out), 3)
        self.assertIn("来源文件", out.columns)
        self.assertEqual(out["金额"].sum(), 60)
        self.assertEqual(out["来源文件"].tolist(), ["a.xlsx", "a.xlsx", "b.xlsx"])

    def test_merge_without_source(self):
        a = _write(pd.DataFrame({"x": [1]}), self.dir / "a.xlsx")
        out = xlkit.merge_tables([a], add_source=False)
        self.assertNotIn("来源文件", out.columns)

    def test_split_creates_one_file_per_group(self):
        df = pd.DataFrame({"部门": ["销售", "销售", "技术", "技术", "技术"], "人": list("abcde")})
        files = xlkit.split_by_column(df, "部门", self.dir / "split")
        self.assertEqual(len(files), 2)
        self.assertTrue(all(f.exists() for f in files))
        names = sorted(f.name for f in files)
        self.assertEqual(names, ["拆分_技术.xlsx", "拆分_销售.xlsx"])

    def test_split_missing_column_raises(self):
        df = pd.DataFrame({"a": [1]})
        with self.assertRaises(KeyError):
            xlkit.split_by_column(df, "不存在", self.dir / "x")

    def test_dedupe_by_keys(self):
        df = pd.DataFrame({"订单号": ["1", "1", "2"], "金额": [5, 6, 7]})
        out = xlkit.dedupe(df, "订单号", keep="last")
        self.assertEqual(len(out), 2)
        self.assertEqual(out.loc[out["订单号"] == "1", "金额"].iloc[0], 6)

    def test_vlookup_left_join(self):
        left = pd.DataFrame({"订单号": ["1", "2", "3"], "金额": [10, 20, 30]})
        right = pd.DataFrame({"订单号": ["1", "2"], "客户": ["张三", "李四"]})
        out = xlkit.vlookup(left, right, "订单号")
        self.assertEqual(len(out), 3)
        self.assertEqual(out.loc[out["订单号"] == "1", "客户"].iloc[0], "张三")
        self.assertTrue(pd.isna(out.loc[out["订单号"] == "3", "客户"].iloc[0]))

    def test_vlookup_duplicate_right_keys_kept_first(self):
        left = pd.DataFrame({"k": ["a"]})
        right = pd.DataFrame({"k": ["a", "a"], "v": [1, 2]})
        out = xlkit.vlookup(left, right, "k")
        self.assertEqual(len(out), 1)
        self.assertEqual(out["v"].iloc[0], 1)

    def test_clean_strips_and_converts_numbers(self):
        df = pd.DataFrame({" 金额 ": [" 1,234 ", "￥2,000"], "备注": [" 好 ", None]})
        out = xlkit.clean_table(df)
        self.assertIn("金额", out.columns)
        self.assertTrue(pd.api.types.is_numeric_dtype(out["金额"]))
        self.assertEqual(out["金额"].tolist(), [1234, 2000])
        self.assertEqual(out["备注"].iloc[0], "好")

    def test_clean_drops_empty_rows(self):
        df = pd.DataFrame({"a": [1, None], "b": ["x", None]})
        out = xlkit.clean_table(df)
        self.assertEqual(len(out), 1)

    def test_read_csv_gb18030(self):
        p = self.dir / "gbk.csv"
        pd.DataFrame({"姓名": ["张三"], "城市": ["北京"]}).to_csv(p, index=False, encoding="gb18030")
        df = xlkit.read_table(p)
        self.assertEqual(df["姓名"].iloc[0], "张三")

    def test_summary_sheets(self):
        df = pd.DataFrame({"金额": [1.0, 2.0, 3.0], "客户": ["a", "b", "a"]})
        sheets = xlkit.summary_tables(df)
        self.assertEqual(set(sheets), {"字段概览", "数值汇总"})
        self.assertEqual(len(sheets["字段概览"]), 2)
        self.assertEqual(sheets["数值汇总"]["合计"].iloc[0], 6.0)

    def test_write_xlsx_and_csv_roundtrip(self):
        df = pd.DataFrame({"a": [1, 2], "b": ["x", "y"]})
        x = xlkit.write_table(df, self.dir / "o.xlsx")
        c = xlkit.write_table(df, self.dir / "o.csv")
        self.assertTrue(x.exists() and c.exists())
        self.assertEqual(len(xlkit.read_table(x)), 2)
        self.assertEqual(len(xlkit.read_table(c)), 2)

    def test_cli_merge(self):
        a = _write(pd.DataFrame({"k": [1]}), self.dir / "a.xlsx")
        b = _write(pd.DataFrame({"k": [2]}), self.dir / "b.xlsx")
        out = self.dir / "m.xlsx"
        code = xlkit.main(["merge", str(a), str(b), "-o", str(out)])
        self.assertEqual(code, 0)
        self.assertEqual(len(xlkit.read_table(out)), 2)

    def test_cli_bad_column_returns_1(self):
        a = _write(pd.DataFrame({"k": [1]}), self.dir / "a.xlsx")
        code = xlkit.main(["split", str(a), "-c", "不存在", "-o", str(self.dir / "s")])
        self.assertEqual(code, 1)


if __name__ == "__main__":
    unittest.main()

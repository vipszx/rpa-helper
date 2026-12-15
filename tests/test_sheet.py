import os
import tempfile
import unittest

from rpa_helper import ExcelSheet


class ColumnArgsTestCase(unittest.TestCase):
    def setUp(self):
        self.path = os.path.join(tempfile.gettempdir(), "rpa_helper_test_columns.xlsx")
        if os.path.exists(self.path):
            os.remove(self.path)
        self.sheet = ExcelSheet(self.path)

    def tearDown(self):
        self.sheet.close()
        if os.path.exists(self.path):
            os.remove(self.path)

    def test_ensure_columns_with_varargs(self):
        """向后兼容：可变参数写法仍可用"""
        self.sheet.ensure_columns("a", "b", "c")
        self.assertEqual(self.sheet.get_columns(), ["a", "b", "c"])

    def test_ensure_columns_with_list(self):
        """新支持：直接传 list"""
        self.sheet.ensure_columns(["a", "b", "c"])
        self.assertEqual(self.sheet.get_columns(), ["a", "b", "c"])

    def test_ensure_columns_with_tuple_and_set(self):
        self.sheet.ensure_columns(("a", "b"))
        self.sheet.ensure_columns({"c"})
        self.assertEqual(self.sheet.get_columns(), ["a", "b", "c"])

    def test_ensure_columns_mixed_args(self):
        """混合写法：容器与普通列名混传"""
        self.sheet.ensure_columns(["a", "b"], "c")
        self.assertEqual(self.sheet.get_columns(), ["a", "b", "c"])

    def test_ensure_columns_single_string(self):
        """字符串不能被逐字符拆开"""
        self.sheet.ensure_columns("name")
        self.assertEqual(self.sheet.get_columns(), ["name"])

    def test_ensure_columns_idempotent(self):
        """重复调用不应产生重复列"""
        self.sheet.ensure_columns(["a", "b"])
        self.sheet.ensure_columns(["a", "b"])
        self.assertEqual(self.sheet.get_columns(), ["a", "b"])

    def test_require_columns_with_varargs(self):
        self.sheet.ensure_columns("a", "b")
        self.assertEqual(self.sheet.require_columns("a", "x"), ["x"])

    def test_require_columns_with_list(self):
        """新支持：直接传 list"""
        self.sheet.ensure_columns(["a", "b"])
        self.assertEqual(self.sheet.require_columns(["a", "b", "x"]), ["x"])
        self.assertEqual(self.sheet.require_columns(["a", "b"]), [])

    def test_flatten_helper(self):
        from rpa_helper.excel.sheet import _flatten_columns

        self.assertEqual(_flatten_columns(("a", "b")), ["a", "b"])
        self.assertEqual(_flatten_columns((["a", "b"],)), ["a", "b"])
        self.assertEqual(_flatten_columns((["a"], "b")), ["a", "b"])
        self.assertEqual(_flatten_columns(("abc",)), ["abc"])
        self.assertEqual(_flatten_columns(()), [])


if __name__ == "__main__":
    unittest.main()

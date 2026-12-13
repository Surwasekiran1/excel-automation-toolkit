import unittest
from io import BytesIO
from openpyxl import Workbook,load_workbook
from advanced import merge_clean
class AdvancedTests(unittest.TestCase):
    def test_merge(self):
        w=Workbook(); w.active.append(["Name"]); w.active.append([" A "]); w.active.append(["A"])
        b=BytesIO(); w.save(b)
        result,kept,removed=merge_clean([b.getvalue(),b.getvalue()])
        self.assertEqual((kept,removed),(1,3))
        self.assertEqual(list(load_workbook(BytesIO(result)).active.values),[("Name",),("A",)])

    def test_mismatched_headers(self):
        inputs=[]
        for header in ("Name","Other"):
            w=Workbook(); w.active.append([header]); b=BytesIO(); w.save(b); inputs.append(b.getvalue())
        with self.assertRaises(ValueError): merge_clean(inputs)
    def test_empty_inputs(self):
        result,kept,removed=merge_clean([])
        self.assertEqual((kept,removed),(0,0))

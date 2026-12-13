import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl import Workbook,load_workbook
from toolkit import clean
class TestClean(unittest.TestCase):
    def test_duplicates(self):
        with TemporaryDirectory() as d:
            a,b=Path(d)/"a.xlsx",Path(d)/"b.xlsx"
            w=Workbook(); w.active.append(["Name"]); w.active.append([" A "]); w.active.append(["A"]); w.save(a)
            clean(a,b)
            result=load_workbook(b)
            self.assertEqual(list(result.active.values),[("Name",),("A",)])
            result.close()

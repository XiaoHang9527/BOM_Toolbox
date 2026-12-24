"""v1.2.0 data fidelity, source navigation, filtering and export."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
import os
from unittest.mock import patch

import openpyxl
from bom_toolbox_core.bom_comparer import BOMComparer
from bom_toolbox_core.bom_excel_compat import inspect_tables, read_table
from bom_toolbox_core.differences import Difference, COLUMNS, filtered, write_report, write_text_report


class DifferenceTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.comp = BOMComparer()
        self.header = "PN,Reference,Quantity,Description,MPN,贴装状态\n"

    def compare(self, before, after, hidden=False):
        self.comp.show_mpn_in_report = not hidden
        files = [self.dir / f"{letter}.csv" for letter in "AB"]
        for path, data in zip(files, [before, after]):
            path.write_text(self.header + data, encoding="utf-8")
        self.report = self.comp.compare(*files)
        return self.comp.differences

    def test_repeated_header_blank_and_order(self):
        changes = self.compare("\n" + self.header + "001,R1,1,a,x,\n001,R2,2,a,x,",
                               "001,R2,2,b,x,\n001,R1,8,b,x,")
        self.assertEqual(len(changes), 2)
        d, = filtered(changes, "数量变化", "r2")
        self.assertEqual(d.values(), ("数量变化","R1, R2","001","3","10","4, 5","2, 3"))
        self.assertEqual(filtered(changes, "描述变化")[0].after, "b")
        self.assertFalse(filtered(changes, "描述变化","missing"))

    def test_pn_relocation_with_constant_total(self):
        items = self.compare("P,C1,1,a,x,\nP,C2,2,b,y,", "P,C2,1,a,x,\nP,C1,2,b,y,")
        rows = filtered(items, "数量变化")
        self.assertEqual(len(rows), 2)
        self.assertEqual((rows[0].left,rows[0].right), ((2,),(3,)))
        self.assertEqual(len(filtered(items, text="c1")), 3)

    def test_replacement_and_add_remove(self):
        items = self.compare("A,C1,1,a,x,\nB,C2,1,b,y,", "D,R1,1,b,y,\nC,C1,1,a,x,")
        change, = filtered(items, "位号换料")
        self.assertEqual((change.left,change.right), ((2,),(3,)))
        self.assertEqual(filtered(items,"移除位号")[0].right, ())
        self.assertEqual(filtered(items,"新增物料","R1")[0].left, ())
        self.assertIn("C", change.after)
        for number, item in self.comp.report_links.items():
            text = self.report.splitlines()[number-1]
            self.assertTrue((item.pn and item.pn in text) or (item.ref and item.ref in text), text)

    def test_order_independent_alternatives(self):
        rows = ["A,C1,1,a,x,", "B,C1,1,b,y,"]
        self.assertFalse(self.compare("\n".join(rows), "\n".join(reversed(rows))))
        self.assertFalse(self.comp.report_links)
        items = self.compare("\n".join(rows), "A,C1,1,a,x,")
        self.assertEqual(filtered(items,"位号换料")[0].left, (2,3))

    def test_dnp_and_active_same_pn(self):
        items = self.compare("A,R1,1,a,x,DNP\nA,C2,1,a,x,", "A,C2,2,b,x,\nA,R1,0,c,x,DNP")
        self.assertEqual(filtered(items,"不贴装描述","R1")[0].left,(2,))
        self.assertEqual(filtered(items,"数量变化")[0].left,(3,))
        self.assertEqual(filtered(items,"不贴装数量")[0].right,(3,))

    def test_dnp_state_line(self):
        items = self.compare("A,R1,0,a,x,DNP\nA,R2,1,a,x,", "A,R2,1,a,x,\nA,R1,1,a,x,")
        d, = filtered(items,"贴装状态")
        self.assertEqual((d.before,d.after,d.left,d.right), ("不贴装","贴装",(2,),(3,)))

    def test_material_not_mounted(self):
        items = self.compare("A,,1,a,x,\nA,R2,1,a,x,", "A,R2,2,a,x,")
        d, = filtered(items,"移除无位号记录")
        self.assertEqual((d.left,d.right),((2,),()))

    def test_hidden_mpn_never_in_search_or_report(self):
        items = self.compare("A,C1,1,a,SECRET1,\nB,C2,0,b,SECRET2,DNP",
                             "A,C1,1,a,SECRET3,\nB,C2,0,b,SECRET4,DNP",True)
        self.assertEqual(len(items),2)
        self.assertNotIn("SECRET", self.report)
        self.assertEqual(filtered(items,text="secret"),[])
        self.assertTrue(all(d.before==d.after=="已隐藏" for d in items))

    def test_report_links_exact_after_summary(self):
        items = self.compare("A,C1,1,a,x,\nB,C2,2,a,y,", "B,C3,5,a,y,\nA,C1,2,z,x,")
        n=next(i for i,line in enumerate(self.report.splitlines(),1) if "描述 a → z" in line)
        self.assertEqual(self.comp.report_links[n],filtered(items,"描述变化")[0])
        n=next(i for i,line in enumerate(self.report.splitlines(),1) if "新增位号: C3" in line)
        self.assertEqual(self.comp.report_links[n].right,(2,))

    def test_large_tail_and_page_search(self):
        rows = [f"P{i},R{i},1,x,y," for i in range(1,1203)]
        items = self.compare("\n".join(rows), "\n".join(r.replace(",1,x",",2,x") for r in rows))
        self.assertEqual(len(items),1202)
        d,=filtered(items,text="p1202")
        self.assertEqual(d.left,(1203,))
        self.assertEqual(d.after,"2")

    def test_csv_preview_bounded_full_read_validates_tail(self):
        path=self.dir/"bad.csv"
        path.write_text(self.header + "001,R1,1,a,x,\n"*140 + '"unfinished', encoding="utf8")
        sheets,_=inspect_tables(path,{})
        self.assertEqual(len(sheets["文本"]),112)
        with self.assertRaisesRegex(ValueError,"分隔文本"):
            read_table(path,{})

    def test_multiline_csv_and_reusable_sheet(self):
        file=self.dir/"quoted.csv"
        for newline in ("\n", "\r\n"):
            value = "a"+newline+"b"
            file.write_bytes((self.header+f'A,C1,1,"{value}",x,\nB,C2,1,a,y,').encode("utf8"))
            result=read_table(file,{},preserve=True)
            self.assertEqual(result.data.attrs["source_rows"],[2,3])
            self.assertEqual(result.workbook.active["D2"].value,value)
            result.workbook.close()

    def test_export_and_literal(self):
        d=Difference("描述变化","C1","001","=SUM(1,2)","a\nb",(2,),(3,))
        path=self.dir/"result.xlsx"
        write_report(path, "text", [d])
        book=openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames,["BOM对比结果","差异明细"])
        ws=book["差异明细"]
        self.assertEqual(list(ws.values),[COLUMNS,d.values()])
        self.assertEqual(ws["D2"].data_type,"s")
        self.assertEqual(ws.auto_filter.ref,"A1:G2")
        self.assertEqual(ws.freeze_panes,"A2")

    def test_no_changes_still_exports_headings(self):
        path=self.dir/"empty.xlsx"
        write_report(path,"一致",[])
        book=openpyxl.load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(list(book["差异明细"].values), [COLUMNS])

    def test_verify_and_replace_failure_preserves_old(self):
        path=self.dir/"old.xlsx"
        path.write_bytes(b"unchanged")
        for target in ("openpyxl.load_workbook","os.replace"):
            with patch("bom_toolbox_core.differences."+target,side_effect=OSError("locked")):
                with self.assertRaises(OSError):
                    write_report(path,"abc",[])
            self.assertEqual(path.read_bytes(), b"unchanged")
            self.assertEqual(list(self.dir.iterdir()),[path])

    def test_cell_too_long_never_silently_cut(self):
        path=self.dir/"old.xlsx"
        path.write_bytes(b"old")
        item=Difference("描述变化","R1","P","old","X"*32768,(),())
        with self.assertRaisesRegex(ValueError,"TXT"):
            write_report(path,"abc",[item])
        self.assertEqual(path.read_bytes(),b"old")


    def test_text_atomic_verified(self):
        path = self.dir/"report.txt"
        write_text_report(path, "A\n中文")
        expected = ("A"+os.linesep+"中文").encode("utf-8")
        self.assertEqual(path.read_bytes(), expected)
        with patch.object(Path, "read_bytes", return_value=b"bad"):
            with self.assertRaisesRegex(ValueError, "校验失败"):
                write_text_report(path, "new")
        self.assertEqual(path.read_bytes(), expected)
        self.assertEqual(list(self.dir.iterdir()), [path])

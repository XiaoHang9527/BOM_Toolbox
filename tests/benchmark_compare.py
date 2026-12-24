"""Isolated Tk benchmark. Use --xlsx for 10k XLSX, default 30k CSV per side."""
from pathlib import Path
import os,sys,tempfile,time,tkinter as tk
import openpyxl
from tkinter import messagebox


def main():
    sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
    xlsx = "--xlsx" in sys.argv
    size = 10000 if xlsx else 30000
    from BOM_Toolbox import BOMToolboxApp,APP_VERSION
    from bom_toolbox_core import shared_config, BOMSwap
    def fail(*args,**kwargs):
        raise AssertionError(args)
    messagebox.showerror=messagebox.showwarning=fail
    messagebox.showinfo=messagebox.askyesno=lambda *a,**k:False
    start=os.getcwd()
    errors=[]
    with tempfile.TemporaryDirectory() as folder:
     os.chdir(folder)
     try:
        work=Path(folder)
        shared_config.get_app_dir = lambda: work
        shared_config._legacy_paths = lambda names: iter(())
        BOMSwap.load_default_config = lambda: BOMSwap.get_builtin_default_config()
        root=tk.Tk()
        root.attributes("-alpha",0)
        root.report_callback_exception=lambda *args:errors.append(str(args))
        app=BOMToolboxApp(root)
        app.show_tool("comparer")
        gui=app.tool_instances['comparer']
        gui.show_error=fail
        root.geometry("1040x640+0+0")
        root.update()
        assert not errors, errors
        ticks=[]
        def tick():
            ticks.append(time.perf_counter())
            root.after(35,tick)
        tick()
        header="Item,PN,Reference,Quantity,Description,MPN"
        options=dict(sheet="文本",header=1,columns=dict(item=0,pn=1,reference=2,quantity=3,description=4,mfr_pn=5),labels=header.split(","))
        times=[]
        for j,side in enumerate("ab"):
            def records():
                yield header.split(",")
                for i in range(1, size+1):
                    yield [i, f"PN{i:06d}", f"R{i}", 1+int(bool(j and i%50==0)), "Resistor 0402", f"M{i}"]
            if xlsx:
                path = work/f"{side}.xlsx"
                options["sheet"] = "BOM"
                book = openpyxl.Workbook(write_only=True)
                sheet = book.create_sheet("BOM")
                for row in records():
                    sheet.append(row)
                book.save(path)
            else:
                path = work/f"{side}.csv"
                with path.open("w",encoding="utf8") as f:
                    for row in records():
                        f.write(",".join(map(str,row))+"\n")
            t=time.perf_counter()
            gui._load_preview(side,str(path),options)
            root.update()
            times.append(time.perf_counter()-t)
            print(APP_VERSION,"load",side,round(times[-1],3),"rows in widget",len(gui.bom_a_tree.get_children()),flush=True)
        print("preview",sum(times),"ticks",len(ticks),flush=True)
        t=time.perf_counter()
        report=gui.comparer.compare(gui.comparer.bom_a,gui.comparer.bom_b,True)
        u=time.perf_counter()
        gui.show_result(report)
        root.update()
        print("CPU+UI",u-t,time.perf_counter()-u,flush=True)
        assert report.count("填报数量 1 → 2")==size//50
        if hasattr(gui, "detail"):
            d=gui.detail
            assert len(d.items)==size//50
            assert len(d.tree.get_children())==200 and len(gui.bom_a_tree.get_children())==200
            d.pager.next.invoke()
            d.pager.next.invoke()
            assert d.tree.get_children()[-1]==str(size//50-1)
            d.tree.selection_set(str(size//50-1))
            root.update()
            assert all(src.pager.page==size//200-1 and src.marked=={size+1} for src in gui.sources.values())
            d.search(f"pn{size:06d}")
            assert len(d.matches)==1
            d.tree.selection_set("0")
            root.update()
            assert gui.bom_a_tree.item(str(size+1),"tags")[0]=="linked"
            for width,height in [(1040,640),(1366,768),(1440,900)]:
                root.geometry(f"{width}x{height}+0+0")
                root.update()
                gui._set_embedded_compare_sash()
                root.update()
                print("window",width,height,"detail",d.tree.winfo_width(),d.tree.winfo_height(),"A",gui.bom_a_tree.winfo_width(),gui.bom_a_tree.winfo_height(),"B",gui.bom_b_tree.winfo_width(),gui.bom_b_tree.winfo_height())
                for w in [d.tree,gui.bom_a_tree,gui.bom_b_tree,d.pager.next,gui.compare_button,gui.save_button,gui.browse_b]:
                    assert w.winfo_ismapped() and w.winfo_width()>10 and w.winfo_height()>10,w
                    assert w.winfo_rootx()-root.winfo_rootx()+w.winfo_width() <= width+2,w
            assert len(ticks)>5
            gui.tabs.select(1)
            root.update()
            line=next(n for n,change in gui.comparer.report_links.items() if change.left==(size+1,))
            gui.result_text.see(f"{line}.0")
            root.update()
            x,y,*_=gui.result_text.bbox(f"{line}.0")
            for src in gui.sources.values():
                src.pager.show(0)
            from types import SimpleNamespace
            gui.on_result_double_click(SimpleNamespace(x=x+1,y=y+1))
            assert all(src.pager.page==size//200-1 and src.marked=={size+1} for src in gui.sources.values())
            from bom_toolbox_core.differences import write_report
            write_report(work/"report.xlsx",report,gui.comparer.differences)
            check=openpyxl.load_workbook(work/"report.xlsx",read_only=True)
            assert sum(1 for _ in check["差异明细"].values)==size//50+1
            check.close()
        assert not errors,errors
        print("PASS",flush=True)
        root.destroy()
     finally:
        os.chdir(start)
    


if __name__ == "__main__":
    main()

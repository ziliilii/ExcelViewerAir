"""使用临时工作簿验证发布版公式预览、共享引用和缓存回退。依赖 openpyxl。"""
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.comments import Comment

EXE = Path(__file__).resolve().parents[1] / "viewer" / "publish" / "ExcelViewer.exe"


def fixture(path):
    source = path.with_name("source.xlsx")
    book = Workbook()
    sheet = book.active
    sheet.title = "销售明细"
    sheet.freeze_panes = "B2"
    sheet.append(["数量", "单价", "金额", "折后合计", "核对", "说明"])
    sheet.append([3, 120, "=A2*B2", "=ROUND(C2*0.9,2)", '=IF(C2>0,"有货","缺货")', "含批注"])
    sheet.append([5, 20, "=A3*B3", "=1/0", "=FALSE()", "没有缓存"])
    sheet.append([7, 30, "=A4*B4", "=SUM(C2:C4)", "普通文本"])
    sheet["C2"].comment = Comment("数量乘以单价，含税。", "小张")
    sheet["F4"] = "=1+1"
    sheet["F4"].data_type = "s"
    sheet["C5"] = '=IF(A5>0,LOG10($B5)+A$2+$B$3,"C5")'
    sheet["C6"] = "=A6"
    sheet["H12"] = "=SUM(A2:A4)"
    book.save(source)
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    values = {"C2": ("n", "360"), "D2": ("n", "324"), "E2": ("str", "有货"),
              "D3": ("e", "#DIV/0!"), "E3": ("b", "0"), "C4": ("n", "210"), "D4": ("n", "670")}
    with ZipFile(source) as orig, ZipFile(path, "w") as out:
        for part in orig.namelist():
            data = orig.read(part)
            if part == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(data)
                for cell in root.iter(ns + "c"):
                    ref = cell.get("r")
                    if ref in values:
                        kind, text = values[ref]
                        cell.set("t", kind)
                        cell.find(ns + "v").text = text
                    if ref in ("C5", "C6"):
                        formula = cell.find(ns + "f")
                        formula.attrib.update(t="shared", si="3")
                        if ref == "C5":
                            formula.set("ref", "C5:C6")
                        else:
                            formula.text = None
                    if ref == "H12":
                        cell.remove(cell.find(ns + "v"))
                data = ET.tostring(root, encoding="utf-8")
            out.writestr(part, data)


def check(path, cell, expected, formulas=False):
    args = [EXE, "--probe", path, "--cell=" + cell, "--preview"]
    if formulas:
        args.append("--show-formulas")
    output = run(args, encoding="utf-8", capture_output=True, check=True, timeout=35).stdout
    assert all(s in output for s in expected), output
    print("OK", cell, "公式" if formulas else "结果")


if __name__ == "__main__":
    with TemporaryDirectory() as directory:
        path = Path(directory) / "formula.xlsx"
        fixture(path)
        check(path, "1,2", ["当前公式==A2*B2 可复制=True", "当前显示=360 预览=360", "含税"])
        check(path, "1,2", ["当前显示==A2*B2 预览=360"], True)
        check(path, "11,7", ["当前显示==SUM(A2:A4)", "无缓存结果"])
        check(path, "5,2", ['当前公式==IF(A6>0,LOG10($B6)+A$2+$B$3,"C5")'])
        check(path, "2,3", ["当前显示=#DIV/0!"])
        check(path, "3,5", ["当前公式= 可复制=False", "当前显示==1+1"], True)

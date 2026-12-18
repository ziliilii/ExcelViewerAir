"""用临时工作簿检查发布版的批注预览。测试依赖 openpyxl。"""
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.comments import Comment

EXE = Path(__file__).resolve().parents[1] / "viewer" / "publish" / "ExcelViewer.exe"


def make_fixture(path):
    book = Workbook()
    sheet = book.active
    sheet.freeze_panes = "B2"
    sheet["A1"] = "字段名"
    sheet["A1"].comment = Comment("字段说明", "张三")
    sheet["B2"] = "正文"
    sheet["B2"].comment = Comment("旧版本兼容提示", "提示")
    sheet["AA9"].comment = Comment("末尾说明", "李四")
    source = path.with_name("source.xlsx")
    book.save(source)
    # 使用非默认部件名称，检查读取器按关系定位并覆盖旧版兼容提示。
    ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
    rel = "http://schemas.microsoft.com/office/2017/10/relationships"
    with ZipFile(source) as original, ZipFile(path, "w") as archive:
        for name in original.namelist():
            data = original.read(name)
            for part, kind, target in [
                ("xl/_rels/workbook.xml.rels", "person", "persons/users.xml"),
                ("xl/worksheets/_rels/sheet1.xml.rels", "threadedComment", "../threadedComments/topic.xml"),
            ]:
                if name == part:
                    link = f'<Relationship Id="rId20" Type="{rel}/{kind}" Target="{target}"/>'
                    data = data.replace(b"</Relationships>", link.encode() + b"</Relationships>")
            archive.writestr(name, data)
        archive.writestr("xl/persons/users.xml", f"""<personList xmlns="{ns}">
            <person id="a" displayName="张三"/><person id="b" displayName="李四"/>
        </personList>""")
        archive.writestr("xl/threadedComments/topic.xml", f"""<ThreadedComments xmlns="{ns}">
            <threadedComment ref="B2" personId="a" id="1"><text>请确认</text></threadedComment>
            <threadedComment ref="B2" personId="b" id="2" parentId="1"><text>已确认</text></threadedComment>
        </ThreadedComments>""")


def check(path, cell, *expected):
    output = run([EXE, "--probe", path, "--cell=" + cell], capture_output=True,
                 encoding="utf-8", timeout=35, check=True).stdout
    assert "批注单元格数量 = 3" in output and "旧版本兼容提示" not in output, output
    assert all(word in output for word in expected), output
    print("OK", cell, *expected)


if __name__ == "__main__":
    with TemporaryDirectory() as temp:
        workbook = Path(temp) / "批注示例.xlsx"
        make_fixture(workbook)
        check(workbook, "0,0", "张三：字段说明")
        check(workbook, "1,1", "张三：请确认", "李四：已确认")
        check(workbook, "8,26", "李四：末尾说明")

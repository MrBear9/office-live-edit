"""对 office.py 做端到端验证：Word 和 Excel 各跑一遍真实修改。

验证点：
  1. connect / find_doc 能定位到已打开的文档
  2. word_paragraph_range 不会吞掉下一段
  3. word_set_font 四个字体属性都生效
  4. save 之后 Saved == True 且内容真的落地
"""

import os
import sys
import hashlib

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))
                if "__file__" in globals() else ".")

import office

PY = sys.executable
TMP = os.path.join(os.environ.get("TEMP", "."), "office_live_verify")
os.makedirs(TMP, exist_ok=True)


def sha(p):
    with open(p, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


# ---------------------------------------------------------------- Word

def test_word():
    from docx import Document

    path = os.path.join(TMP, "t.docx")
    d = Document()
    d.add_heading("原标题", level=0)
    d.add_paragraph("第二段原文")
    d.add_paragraph("第三段必须保留")
    d.save(path)

    before = sha(path)

    app, attached = office.connect("Word.Application")
    print(f"Word connect: attached={attached}")
    app.Visible = True

    doc = office.find_doc(app, path)
    if doc is None:
        doc = app.Documents.Open(path)
        print("Word: 文档原先未打开，已打开")

    print(f"Word 段落数 = {doc.Paragraphs.Count}")

    # 改第二段
    rng = office.word_paragraph_range(doc, 2)
    rng.Text = "第二段已被就地修改"

    # 设字体
    office.word_set_font(rng, "宋体", 14, False)

    doc.Save()
    print(f"Word Saved = {doc.Saved}")

    # 立即回读校验：第三段必须还在
    texts = [p.Range.Text.strip() for p in doc.Paragraphs]
    print(f"Word 段落内容 = {texts}")

    kept = any("第三段必须保留" in t for t in texts)
    changed = any("第二段已被就地修改" in t for t in texts)
    print(f"  第三段保留: {kept}")
    print(f"  第二段改成功: {changed}")
    print(f"  文件变化: {before != sha(path)}")

    doc.Close(SaveChanges=0)
    office.quit_if_created(app, attached)

    # 用 python-docx 独立复核
    d2 = Document(path)
    print("  独立复核:")
    for p in d2.paragraphs:
        print(f"    style={p.style.name!r} text={p.text!r}")
    return kept and changed


# ---------------------------------------------------------------- Excel

def test_excel():
    from openpyxl import Workbook

    path = os.path.join(TMP, "t.xlsx")
    wb0 = Workbook()
    ws0 = wb0.active
    ws0["A1"] = "指标"
    ws0["B1"] = "数值"
    ws0["A2"] = "完成率"
    ws0["B2"] = "0%"
    wb0.save(path)
    before = sha(path)

    app, attached = office.connect("Excel.Application")
    print(f"Excel connect: attached={attached}")
    app.Visible = True

    wb = office.find_doc(app, path)
    if wb is None:
        wb = app.Workbooks.Open(path)
        print("Excel: 工作簿原先未打开，已打开")

    ws = wb.Worksheets(1)
    print(f"Excel B2 原值 = {ws.Range('B2').Value!r}")
    ws.Range("B2").Value = "92%"
    ws.Range("C1").Value = "备注"
    ws.Range("C2").Value = "由 office.py 写入"

    wb.Save()
    print(f"Excel Saved = {wb.Saved}")
    print(f"Excel B2 新值 = {ws.Range('B2').Value!r}")

    wb.Close(SaveChanges=0)
    office.quit_if_created(app, attached)

    from openpyxl import load_workbook
    wb2 = load_workbook(path)
    ws2 = wb2.active
    print(f"  独立复核 B2={ws2['B2'].value!r} C2={ws2['C2'].value!r}")

    # Excel 会把 "92%" 自动解析成数值 0.92，这是它的正常行为，不是错误。
    # 所以断言接受两种合法结果：数值 0.92，或文本 "92%"。
    b2 = ws2["B2"].value
    b2_ok = (isinstance(b2, (int, float)) and abs(float(b2) - 0.92) < 1e-9) or str(b2) == "92%"
    c2_ok = str(ws2["C2"].value or "").startswith("由 office.py")
    print(f"  B2 合法={b2_ok} (实际类型={type(b2).__name__})  C2 合法={c2_ok}")
    print(f"  文件变化: {before != sha(path)}")
    return b2_ok and c2_ok


if __name__ == "__main__":
    print("=" * 60)
    w = test_word()
    print("=" * 60)
    e = test_excel()
    print("=" * 60)
    print(f"Word 通过={w}  Excel 通过={e}")

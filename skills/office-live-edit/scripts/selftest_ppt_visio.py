"""验证 PowerPoint 和 Visio 的就地编辑。

这两者与 Word/Excel 差异大：
  - PPT 不支持 Visible=False，文字在形状的 TextFrame 里
  - Visio 文字在 Shape.Text，位置靠 Cells 的 FormulaU
"""

import os
import sys
import hashlib

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import office

TMP = os.path.join(os.environ.get("TEMP", "."), "office_live_verify")
os.makedirs(TMP, exist_ok=True)


def sha(p):
    with open(p, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def test_ppt():
    from pptx import Presentation
    from pptx.util import Inches

    path = os.path.join(TMP, "t.pptx")
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])   # 标题和内容
    s.shapes.title.text = "原标题"
    s.placeholders[1].text = "正文内容"
    prs.save(path)
    before = sha(path)

    app, attached = office.connect("PowerPoint.Application")
    print(f"PPT connect: attached={attached}")

    pres = office.find_doc(app, path)
    if pres is None:
        pres = app.Presentations.Open(path, WithWindow=True)
        print("PPT: 未打开，已打开")

    slide = pres.Slides(1)
    print(f"PPT 第1页形状数 = {slide.Shapes.Count}")

    found = False
    for shp in slide.Shapes:
        try:
            if shp.HasTextFrame and shp.TextFrame.HasText:
                txt = shp.TextFrame.TextRange.Text
                print(f"  形状 {shp.Name!r} text={txt!r}")
                if "原标题" in txt:
                    # 只改第1段，保留其他内容
                    shp.TextFrame.TextRange.Paragraphs(1).Text = "新标题"
                    f = shp.TextFrame.TextRange.Font
                    f.Name = "宋体"
                    f.NameFarEast = "宋体"
                    f.Size = 28
                    found = True
        except Exception as e:
            print(f"  形状读取跳过: {e}")

    pres.Save()
    print(f"PPT Saved = {pres.Saved}, 找到并修改={found}")

    pres.Close()
    office.quit_if_created(app, attached)

    # 复核
    prs2 = Presentation(path)
    texts = []
    for shp in prs2.slides[0].shapes:
        if shp.has_text_frame:
            texts.append(shp.text_frame.text)
    print(f"  独立复核 texts={texts}")
    ok = any("新标题" in t for t in texts) and any("正文内容" in t for t in texts)
    print(f"  文件变化: {before != sha(path)}")
    return ok


def test_visio():
    path = os.path.join(TMP, "t.vsdx")
    if os.path.exists(path):
        os.remove(path)

    app, attached = office.connect("Visio.Application")
    print(f"Visio connect: attached={attached}")

    doc = app.Documents.Add("")
    print(f"Visio 新建文档, 页面数={doc.Pages.Count}")

    page = doc.Pages(1)

    # 模具里的形状名随语言变化：中文版是「矩形」，英文版是 Rectangle。
    # 先按 ID 取（跨语言稳定），拿不到再退回按名字找。
    stencil = None
    for fname in ("BASIC_U.VSSX", "BASIC_M.VSSX", "BASIC_U.VSS", "BASIC_M.VSS"):
        try:
            stencil = app.Documents.OpenEx(fname, 64)   # 64 = visOpenHidden
            break
        except Exception:
            continue
    if stencil is None:
        raise RuntimeError("找不到基本形状模具，请检查 Visio 安装")

    try:
        master = stencil.Masters.ItemU("Rectangle")
    except Exception:
        # 中文版：按已知 ID 2 取矩形，或直接取第一个
        try:
            master = stencil.Masters.Item(2)
        except Exception:
            master = stencil.Masters(1)
    print(f"Visio 模具={stencil.Name!r} 使用的 Master={master.Name!r}")

    shp = page.Drop(master, 2.0, 3.0)
    shp.Text = "原标签"
    print(f"Visio 形状 ID={shp.ID} text={shp.Text!r}")

    # 改文字
    shp.Text = "新标签"

    # 改位置：FormulaU 必须带单位
    shp.Cells("PinX").FormulaU = "4 in"
    shp.Cells("PinY").FormulaU = "5 in"
    print(f"  改后 text={shp.Text!r} PinX={shp.Cells('PinX').ResultIU:.2f}in")

    # 改颜色
    shp.Cells("FillForegnd").FormulaU = "RGB(0,200,100)"

    doc.SaveAs(path)
    print(f"Visio Saved={doc.Saved} -> {path}")

    text_ok = shp.Text == "新标签"
    pos_ok = abs(shp.Cells("PinX").ResultIU - 4.0) < 0.01
    print(f"  文字正确={text_ok} 位置正确={pos_ok}")

    doc.Close()
    office.quit_if_created(app, attached)
    print(f"  文件已生成: {os.path.exists(path)} 大小={os.path.getsize(path) if os.path.exists(path) else 0}")
    return text_ok and pos_ok


if __name__ == "__main__":
    print("=" * 60)
    p = test_ppt()
    print("=" * 60)
    v = test_visio()
    print("=" * 60)
    print(f"PowerPoint 通过={p}  Visio 通过={v}")

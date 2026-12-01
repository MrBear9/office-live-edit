"""Office 实时编辑公共层。

附加到用户已打开的 Office 应用，就地修改文档。
四个应用（Word/Excel/PowerPoint/Visio）共用本模块的连接、定位、保存、释放逻辑。

用法：
    from office import connect, find_doc, norm

    app, attached = connect("Word.Application")
    doc = find_doc(app.Documents, r"C:\\path\\a.docx")
    ...
    doc.Save()

命令行自检：
    python office.py status          # 列出所有打开着的 Office 文档
"""

from __future__ import annotations

import os
import sys

try:
    import win32com.client as win32
    import pythoncom
except ImportError:  # pragma: no cover
    win32 = None
    pythoncom = None

# 各应用的文档集合属性名
DOC_COLLECTION = {
    "Word.Application": "Documents",
    "Excel.Application": "Workbooks",
    "PowerPoint.Application": "Presentations",
    "Visio.Application": "Documents",
}


def available() -> bool:
    """pywin32 是否可用。"""
    return win32 is not None


def connect(progid: str):
    """附加到用户已打开的实例；没有则新建。

    返回 (app, attached)。
    attached=True 表示附加成功，用户眼前就有一个开着该应用的窗口；
    attached=False 表示用户没开，脚本新起了一个实例。
    """
    if win32 is None:
        raise RuntimeError("缺少 pywin32，请先运行: pip install --user pywin32")
    try:
        return win32.GetActiveObject(progid), True
    except Exception:
        return win32.Dispatch(progid), False


def norm(path: str) -> str:
    """路径归一化，用于可靠比较。"""
    return os.path.normcase(os.path.abspath(path))


def find_doc(app, target_path: str):
    """按完整路径在已打开的文档里查找。找不到返回 None。"""
    name = DOC_COLLECTION.get(getattr(app, "Name", ""), None)
    if name is None:
        # app.Name 对 Word 是 "Microsoft Word"，无法直接映射，逐个尝试
        for coll in ("Documents", "Workbooks", "Presentations"):
            if hasattr(app, coll):
                name = coll
                break
    collection = getattr(app, name)
    want = norm(target_path)
    for doc in collection:
        try:
            if norm(doc.FullName) == want:
                return doc
        except Exception:
            continue
    return None


def list_open(progid: str):
    """列出某应用当前打开的全部文档，返回 [(索引, 名称, 完整路径, 是否已保存)]。"""
    app, attached = connect(progid)
    name = None
    for coll in ("Documents", "Workbooks", "Presentations"):
        if hasattr(app, coll):
            name = coll
            break
    out = []
    for i, doc in enumerate(getattr(app, name), 1):
        try:
            out.append((i, doc.Name, doc.FullName, bool(doc.Saved)))
        except Exception:
            out.append((i, "<无法读取>", "", False))
    return out, attached


def save(doc):
    """保存回原文件。不用 SaveAs——那会生成新文件。"""
    doc.Save()
    return bool(doc.Saved)


def scroll_to(app, doc, rng):
    """把某个范围滚到可见位置并激活窗口，让用户当场看到改动。

    用户正在别处打字时不要调用，会抢焦点。
    """
    try:
        rng.Select()
        app.Activate()
        doc.ActiveWindow.ScrollIntoView(rng, True)
    except Exception:
        pass


def release(*objs):
    """释放 COM 对象。PowerShell 侧更严格，Python 侧 del 通常够，但显式释放更稳。"""
    for o in objs:
        try:
            del o
        except Exception:
            pass


def quit_if_created(app, attached: bool):
    """只在脚本自己新建的实例上 Quit；用户开着的实例绝不动。"""
    if not attached:
        try:
            app.Quit()
        except Exception:
            pass


def word_set_font(rng, name="宋体", size=None, bold=None):
    """设置 Word 字体。中文必须同时设四个属性，否则只有西文生效。"""
    f = rng.Font
    f.Name = name
    f.NameFarEast = name
    f.NameAscii = name
    f.NameOther = name
    if size is not None:
        f.Size = size
    if bold is not None:
        f.Bold = bold
    return f


def word_paragraph_range(doc, index: int):
    """取第 index 段（1-based）的文字区间，排除末尾段落标记。

    直接对 Paragraph.Range 赋 Text 会把段落标记一起替换掉，
    导致下一段被吞进本段。必须用 End - 1。
    """
    p = doc.Paragraphs(index)
    return doc.Range(p.Range.Start, p.Range.End - 1)


def word_cell_range(doc, cell):
    """表格单元格的文字区间，排除末尾的 \\r\\a 标记。"""
    return doc.Range(cell.Range.Start, cell.Range.End - 1)


# ---------------------------------------------------------------- 自检

def _status():
    print("pywin32:", "可用" if available() else "缺失（pip install --user pywin32）")
    print()
    for progid, label in (
        ("Word.Application", "Word"),
        ("Excel.Application", "Excel"),
        ("PowerPoint.Application", "PowerPoint"),
        ("Visio.Application", "Visio"),
    ):
        try:
            docs, attached = list_open(progid)
        except Exception as e:
            print(f"{label:12} 不可用/未安装  ({type(e).__name__})")
            continue
        state = "用户已打开" if attached else "未运行"
        print(f"{label:12} {state}，文档数={len(docs)}")
        for i, name, full, saved in docs:
            flag = "已保存" if saved else "有未保存修改"
            print(f"    [{i}] {name}  {full}  ({flag})")
    print()


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "status":
        _status()
    else:
        print(__doc__)

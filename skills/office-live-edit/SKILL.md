---
name: office-live-edit
description: 直接修改用户已经在 Word / Excel / PowerPoint / Visio 中打开的文档，而不是重新生成文件。适用于「在打开的 Word 里改这句话」「把这个 Excel 单元格改成 X」「PPT 这一页标题换掉」「Visio 图形改颜色」这类要求；也适用于批量替换、调整字体字号、插入段落、改表格内容、加标题等原地编辑。当用户明确要在已打开的应用里看到改动，或要求不要另存新文件时使用。
whenToUse: 用户提到「打开的 Word/Excel/PPT/Visio」「直接改」「不要重新生成」「在当前文档里修改」「我开着某个文档」，或需要保留文档原有格式只做局部改动时。
metadata:
  version: "1.1.0"
  engines: Word, Excel, PowerPoint, Visio (Windows COM)
---

# Office 实时编辑（Live Edit）

通过 Windows COM 附加到**用户已经打开**的 Office 进程，就地修改文档并保存回原文件。

核心区别：不是读取文件、改完另存新文件，而是**钻进用户眼前那个实例**，改完当场显示。

## 何时用 / 何时不用

**用本 skill**：用户说「打开着的」「正在编辑的」「直接改这个文件」「不要生成新文件」「改完我看看」。
**不用本 skill**：需要新建文档（用 `office-docx` / `office-xlsx` / `office-pptx`）；用户只给路径没开应用且不介意另存；需要精确排版生成（python-docx 更可控）。

## 铁律（违反会毁数据或挂死）

1. **先查有没有开着，再决定附加还是新建。** 一律先 `GetActiveObject`；成功才说明用户在编辑，此时绝不能再 `Dispatch` 新实例——两个实例同时改同一文件会互相覆盖。
2. **一文档原则：绝不产生多版本文件。** 不建 `草稿_1.vsdx`、`draft_2.xlsx`；不反复打开预览图；同一路径只 `Open` 一次，之后复用。
3. **改段落必须避开段落标记。** `paragraph.Range.Text = x` 会吞掉下一段。正确：`doc.Range(p.Range.Start, p.Range.End - 1).Text = x`。表格单元格同理用 `End - 1`。
4. **保存用 `Save()`，不是 `SaveAs`。** `SaveAs` 会产生新文件，违背「不重新生成」的要求。
5. **中文字体要设四个属性**：`Name`、`NameFarEast`、`NameAscii`、`NameOther`。只设 `Name` 会出现「只有英文变了」或显示 `+中文正文`。
6. **COM 对象必须释放。** PowerShell 侧用 `ReleaseComObject` + `GC`；Python 侧 `del` 后 `Quit`。否则残留隐藏进程锁死文件，下次打开会卡住。
7. **不主动 Quit 用户的实例。** 用户没要求关闭时，改完就放手。`Quit()` 只用于自己新建的实例，绝不杀用户进程。
8. **验证后才清理。** 先实际看到结果正确（导出预览 / 回读内容），再删本次产生的临时文件；失败时保留现场。只删自己创建的，不碰用户素材和其他任务缓存。

## 最短路径

```python
import win32com.client as win32
app = win32.GetActiveObject("Word.Application")   # 失败=没开，需先询问用户
doc = None
for d in app.Documents:
    if d.FullName.lower() == target.lower():
        doc = d
        break
```

准备环境：DSH 内置 Python 需装 `pywin32`（`pip install --user pywin32`，已验证可用）。运行时设 `PYTHONIOENCODING=utf-8`，否则中文输出乱码。

具体操作查 `references/`：
- `references/word.md` — 段落、字体、样式、查找替换、表格、插入
- `references/excel.md` — 单元格、区域、公式、格式
- `references/powerpoint.md` — 幻灯片、形状、文本框、备注
- `references/visio.md` — 页面、形状、连接线、**期刊图规范**（原生可编辑、配色、导出验证）
- `references/common.md` — 附加、定位、保存、释放、**验证后清理**、故障排查

现成脚本在 `scripts/office.py`，可直接调用也可当模板改。`python office.py status` 列出当前打开的 Office 文档。

## Visio 的额外规范

Visio 部分吸收了 `visio-journal-figures` 插件的操作纪律，除通用铁律外还有：

- **只用一份目标文档**，按绝对路径复用，不造草稿版本
- 有未保存的用户修改时先确认，不擅自覆盖
- 用 `BeginUndoScope` / `EndUndoScope` 包住批量修改，失败可整批回退
- 只改用户指定的形状，不动整页；需要整页重建时先确认无用户手工对象
- **「可编辑」不等于塞了张图进 VSDX**：面板字母、标签、箭头、坐标轴等应保持为原生 Visio 形状，文字独立可编辑
- 配色克制、无阴影渐变背景板；透明度要实际检查 alpha，别把白底当透明
- 导出预览后**必须实际看图**，脚本成功退出不等于视觉正确

详见 `references/visio.md`。

## 交付前必做

1. 读回内容确认改动落地（不是只看脚本没报错）
2. 确认 `bool(doc.Saved) == True`
3. 需要视觉确认时导出预览并实际查看
4. 清理本次临时文件，如实报告剩余项
5. 告诉用户改了什么、文件路径、以及「你现在窗口里应该已经能看到了」

## 与 office-* skill 的分工

生成新文档 → `office-docx` / `office-xlsx` / `office-pptx`。
就地改、要实时可见、要保住原格式 → 本 skill。
期刊级 Visio 图从零重建 → `visio-journal-figures`；在已有图上改 → 本 skill。

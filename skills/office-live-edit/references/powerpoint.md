# PowerPoint 就地编辑

`progid = "PowerPoint.Application"`，演示文稿集合 `app.Presentations`。

## 与 Word/Excel 的最大区别

**PowerPoint 的 COM 模型不支持 `Visible = False`**（会报错），而且 `Dispatch` 一定会显示窗口。所以：

- 如果用户已开着 PPT，用 `GetActiveObject` 附加，不新开
- PPT 的 `Presentations` 无法只读访问——只要打开窗口就会显示

```python
try:
    app = win32.GetActiveObject("PowerPoint.Application")
except Exception:
    app = win32.Dispatch("PowerPoint.Application")
```

不要设 `app.Visible = False`，会抛异常。

## 定位演示文稿

```python
import os
def norm(p): return os.path.normcase(os.path.abspath(p))

pres = None
for p in app.Presentations:
    if norm(p.FullName) == norm(target):
        pres = p
        break
```

## 幻灯片

```python
print(pres.Slides.Count)
slide = pres.Slides(1)          # 1-based
```

## 形状（内容都在形状里）

PPT 的文字不在「段落」里，而在形状的文本框里。这是最容易卡住的地方。

```python
# 列出某页所有形状
for shp in slide.Shapes:
    print(shp.Name, shp.Type, shp.HasTextFrame and shp.TextFrame.HasText)
```

`shp.Type` 常见值：`1`=自选图形，`17`=文本框，`13`=图片，`14`=占位符。

## 修改文字

```python
# 方式一：整框替换（会丢框内原有分段格式）
shp.TextFrame.TextRange.Text = "新标题"

# 方式二：只改第 N 段（保留其他段落和格式）
shp.TextFrame.TextRange.Paragraphs(1).Text = "新标题"
```

**`TextRange.Text` 赋值会替换整个文本框内容**，如果框里有多段，全没了。只改某一段用 `Paragraphs(i)`。

段落末尾可能带 `\r`，赋值时参考：

```python
tr = shp.TextFrame.TextRange.Paragraphs(1)
# 若要去掉 \r 避免影响下一段
```

## 定位特定内容的形状

```python
def find_shape_by_text(slide, keyword):
    for shp in slide.Shapes:
        try:
            if shp.HasTextFrame and shp.TextFrame.HasText:
                if keyword in shp.TextFrame.TextRange.Text:
                    return shp
        except Exception:
            continue
    return None
```

建议先打印所有形状和文字，确认目标后再改：

```python
for i, s in enumerate(slide.Shapes):
    try:
        txt = s.TextFrame.TextRange.Text if s.HasTextFrame and s.TextFrame.HasText else ""
    except Exception:
        txt = ""
    print(f"[{i}] name={s.Name!r} type={s.Type} text={txt!r}")
```

## 字体格式

```python
tr = shp.TextFrame.TextRange
f = tr.Font
f.Name = "宋体"
f.NameFarEast = "宋体"
f.Size = 24
f.Bold = True
f.Color.RGB = 0xFF0000      # 这里 RGB 就是 RGB（与 Excel 的 BGR 不同！）
```

**注意**：PowerPoint 的 `Font.Color.RGB` 是标准 RGB，红=0xFF0000。Excel 是 BGR，红=0x0000FF。两者相反，容易搞混。

## 段落级格式

```python
para = shp.TextFrame.TextRange.Paragraphs(1)
para.ParagraphFormat.Alignment = 2      # 1=左 2=中 3=右 4=两端
para.ParagraphFormat.Level = 1          # 项目符号层级
```

## 新增幻灯片

```python
# 12 = ppLayoutBlank，其他版式见下表
new_slide = pres.Slides.Add(pres.Slides.Count + 1, 12)
```

常用版式常量：

| 值 | 版式 |
|---|---|
| 1 | 标题幻灯片 |
| 2 | 标题和内容 |
| 12 | 空白 |
| 11 | 仅标题 |

## 新增文本框

```python
tb = new_slide.Shapes.AddTextbox(1, 50, 50, 400, 100)   # 1=msoTextOrientationHorizontal
tb.TextFrame.TextRange.Text = "新增的文字"
tb.TextFrame.TextRange.Font.Size = 20
tb.TextFrame.TextRange.Font.Name = "宋体"
tb.TextFrame.TextRange.Font.NameFarEast = "宋体"
```

参数是 `(方向, left, top, width, height)`，单位是磅（1 英寸 = 72 磅）。

## 形状位置尺寸

```python
shp.Left = 100
shp.Top = 100
shp.Width = 300
shp.Height = 80
```

## 备注

```python
slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "演讲者备注"
```

占位符序号（`Placeholders(2)`）指的是「正文」占位符，不是页码。

## 保存

```python
pres.Save()
print(pres.Saved)
```

**`Saved` 返回 `-1`（True）或 `0`（False），不是 Python 的 `True`/`False`**。判断时用 `bool(pres.Saved)` 或直接 `if pres.Saved:`，不要写 `pres.Saved is True`。

## 常见问题

| 现象 | 原因 |
|---|---|
| `Visible = False` 报错 | PPT 不支持隐藏窗口 |
| 文字改了但格式丢了 | 整框 `TextRange.Text` 赋值会重置格式，改用 `Paragraphs(i)` |
| 找不到文字 | 文字在组合形状里，需递归进入 `shp.GroupItems` |
| 颜色成了互补色 | 误用了 BGR 规则，PPT 用标准 RGB |
| `HasTextFrame` 为 False | 图片、线条等形状没有文本框 |

## 遍历组合内形状

```python
def walk(shapes):
    for shp in shapes:
        if shp.Type == 6:          # 6 = msoGroup
            yield from walk(shp.GroupItems)
        else:
            yield shp
```

## 关闭

不 Quit 用户实例。自己新建的：`pres.Close()` 后 `app.Quit()`。

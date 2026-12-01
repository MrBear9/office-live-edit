# Word 就地编辑

`progid = "Word.Application"`，文档集合 `app.Documents`。

## 段落：最容易出错的地方

Word 的 `Paragraph.Range` **包含末尾的段落标记 `\r`**。直接赋值会把这个标记一起替换掉，结果是本段和下一段合并——表现为「下一段的文字被吞进本段」。

```python
# 错误：会吞掉下一段
doc.Paragraphs(2).Range.Text = "新内容"

# 正确：只替换文字部分
p = doc.Paragraphs(2)
rng = doc.Range(p.Range.Start, p.Range.End - 1)
rng.Text = "新内容"
```

`End - 1` 就是排掉那个段落标记。

## 检查段落结构

```python
for i, p in enumerate(doc.Paragraphs, 1):
    print(f"[{i}] style={p.Style.NameLocal!r} text={p.Range.Text!r}")
```

`NameLocal` 返回中文名（`标题 1`、`正文`），英文环境是 `Heading 1`、`Normal`。用 `NameLocal` 匹配更稳的是同时兼容两种，或改用 `p.Style.NameLocal in ("标题 1", "Heading 1")`。

## 字体设置（中文必须四个属性）

```python
f = rng.Font
f.Name = "宋体"        # 西文
f.NameFarEast = "宋体"  # 中文，关键
f.NameAscii = "宋体"    # ASCII
f.NameOther = "宋体"
f.Size = 14            # 磅值
f.Bold = True
```

**只设 `Name` 会出现只有西文变、中文没变，或字体显示成 `+中文正文`**（表示继承主题）。

字号对照：

| 中文字号 | 磅值 |
|---|---|
| 初号 | 42 |
| 小初 | 36 |
| 一号 | 26 |
| 小一 | 24 |
| 二号 | 22 |
| 小二 | 18 |
| 三号 | 16 |
| 小三 | 15 |
| 四号 | 14 |
| 小四 | 12 |
| 五号 | 10.5 |
| 小五 | 9 |

## 计算整篇范围

```python
full = doc.Range(0, doc.Content.End - 1)   # 整篇正文（不含最后段落标记）
full = doc.Content                          # 也行，但含段落标记
```

## 插入内容

```python
# 在文档末尾追加
rng = doc.Content
rng.Collapse(0)          # 0 = wdCollapseEnd
rng.InsertAfter("要加的话")

# 在第 N 段之前插入新段
doc.Paragraphs(N).Range.InsertParagraphBefore()
doc.Paragraphs(N).Range.Text = "新段内容"
```

`InsertParagraphBefore` 会插入一个空段，之后对其 Range 赋值即可。注意此时新段会继承上一段的样式。

## 插入标题

```python
doc.Paragraphs(1).Range.InsertParagraphBefore()
title = doc.Paragraphs(1)
tr = doc.Range(title.Range.Start, title.Range.End - 1)
tr.Text = "文档标题"
title.Style = doc.Styles("标题 1")
```

`doc.Styles` 里是本地化名字。找不到时用 `doc.Styles(-2)`（`wdStyleHeading1` 常量值）或遍历 `doc.Styles` 找 `NameLocal` 匹配项。

## 查找替换

```python
find = doc.Content.Find
find.ClearFormatting()
find.Replacement.ClearFormatting()
find.Text = "待更新"
find.Replacement.Text = "已完成"
find.Forward = True
find.Wrap = 1              # 1 = wdFindContinue
find.MatchCase = False
find.Execute(Replace=2)    # 2 = wdReplaceAll
```

`Execute` 的位置参数易混淆，用关键字参数。替换全部用 `Replace=2`，替换一个用 `Replace=1`。

带格式的替换：

```python
find.Replacement.Font.Bold = True
```

## 表格

```python
t = doc.Tables(1)
print(t.Rows.Count, t.Columns.Count)

# 读
print(t.Cell(2, 2).Range.Text)     # 注意末尾带 \r\a

# 写（同样避开单元格标记）
c = t.Cell(2, 2)
rng = doc.Range(c.Range.Start, c.Range.End - 1)
rng.Text = "92%"
```

单元格文本末尾是 `\r\a`（段落标记 + 单元格标记），比较时 `.strip()` 或切掉后两位。

## 选中与滚动（让用户看到改动）

```python
doc.Range(p.Range.Start, p.Range.End).Select()
app.Activate()                     # 把 Word 窗口带到前台
doc.ActiveWindow.ScrollIntoView(doc.Bookmarks("\Sel").Range, True)
```

主动 `Activate()` 便于用户立即看到，但会抢焦点。用户正在别处打字时不要调。

## 样式枚举（常用常量）

| 常量 | 值 | 含义 |
|---|---|---|
| wdStyleNormal | -1 | 正文 |
| wdStyleHeading1 | -2 | 标题 1 |
| wdStyleHeading2 | -3 | 标题 2 |
| wdStyleTitle | -63 | 标题（文档标题） |

用 `doc.Styles(-2)` 比按名字查找更稳，跨语言版本一致。

## 页码、页眉页脚

```python
sec = doc.Sections(1)
print(sec.Footers(1).Range.Text)         # 页脚
sec.Headers(1).Range.Text = "页眉文字"    # 1 = wdHeaderFooterPrimary
```

修改页眉页脚同样要避开末尾标记。

## 保存与释放

```python
doc.Save()
print(doc.Saved)      # 应为 True
```

不要 Quit 用户的实例。

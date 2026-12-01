# Visio 就地编辑

`progid = "Visio.Application"`，文档集合 `app.Documents`。

本文件吸收自 `visio-journal-figures` 插件的操作规范，改造为**在已打开的文档里修改**，而不是每次新建文档。

## 第一原则：一图一文档，永不重复新建

这是最重要的约束，来自原插件的 "One document per figure"：

- **绝对不要**生成 `draft_1.vsdx`、`draft_2.vsdx` 之类的多版本文件
- **绝对不要**反复打开导出的预览图去「看看效果」
- 目标文档通常已经打开：**按解析后的绝对路径去找，找到就复用那一份**
- 同一个目标路径只应 `Open` 一次

```python
def get_target_document(app, target_path, create_if_missing=False):
    """按绝对路径复用已打开的文档；只有明确允许时才新建。"""
    import os
    want = os.path.normcase(os.path.abspath(target_path))
    for d in app.Documents:
        try:
            if d.FullName and os.path.normcase(os.path.abspath(d.FullName)) == want:
                return d, "reused"
        except Exception:
            continue
    if not create_if_missing:
        raise RuntimeError(f"目标文档未打开：{target_path}")
    return app.Documents.Open(target_path), "opened"
```

## 动手前必须检查未保存的修改

原插件要求：**目标文档有未保存的用户修改时，拒绝覆盖**。

```python
if not doc.Saved:
    # 不要擅自 Save，也不要覆盖
    raise RuntimeError("目标文档有未保存的修改，请先确认如何处理")
```

在就地编辑场景下语义略有不同——我们本来就是要改用户那份文档。但**如果用户正在手动编辑且有未保存改动**，先说清楚再动手，避免打断对方的工作。

## 用 UndoScope 保护，失败可回退

每次批量修改包在一个撤销作用域里，出问题时整批撤回：

```python
scope = doc.BeginUndoScope("DSH: 修改图形")
try:
    # ... 所有修改 ...
    doc.EndUndoScope(scope, True)    # True = 提交
except Exception:
    doc.EndUndoScope(scope, False)   # False = 回退
    raise
```

## 页面归属：只动自己的页面

原插件用一个「归属标记」判定页面是否由脚本创建，避免误清用户手绘的内容。

就地编辑时对应做法：

- **只改用户明确指定的形状**，不动整页
- 需要整页重建时，先确认该页没有用户手工添加的对象
- 用户的页面、其他文档一律不动

```python
# 检查页面上是否有非脚本管理的形状
def page_shape_summary(page):
    rows = []
    for shp in page.Shapes:
        try:
            rows.append((shp.ID, shp.Name, shp.Text or ""))
        except Exception:
            rows.append((shp.ID, "<无法读取>", ""))
    return rows
```

## 定位文档

```python
import os
def norm(p): return os.path.normcase(os.path.abspath(p))

doc = None
for d in app.Documents:
    if norm(d.FullName) == norm(target):
        doc = d
        break
```

## 页面

```python
print(doc.Pages.Count)
page = doc.Pages(1)             # 1-based
page = doc.Pages.ItemU("页-1")   # 按通用名
```

## 形状

```python
print(page.Shapes.Count)

for shp in page.Shapes:
    print(shp.ID, shp.Name, repr(shp.Text))

shp = page.Shapes.ItemFromID(5)
```

`shp.Text` 读写形状上的文字。赋值会替换原有文字：

```python
shp.Text = "新标签"
```

## 让形状「原生可编辑」

原插件强调「可编辑不只是塞了张图进 VSDX」。就地修改时同样适用：

- 面板字母、标题、标签、图例、箭头、边框、简单图层、坐标轴、采样点 → 应当保持为**原生 Visio 形状**，文字独立可编辑
- 只有真正复杂的插图才用栅格图
- 导入整张 PNG 当单个对象只是「参考图」，不是可编辑重建

如果用户要求的是「可直接在 Visio 里改」，就不要把文字烤进图片。

## 颜色与样式规范（取自原插件）

- 学术配色克制，层次清晰，留白紧凑，图形元素少字
- 默认不加阴影、渐变和背景板
- 颜色用 `#RRGGBB` 表达，中文需显式指定中文字体
- 透明度要**实际检查 alpha**，不要把白底当成透明

```python
shp.Cells("FillForegnd").FormulaU = "RGB(237,242,247)"
shp.Cells("LineColor").FormulaU = "RGB(54,93,141)"
shp.Cells("LineWeight").FormulaU = "1.2 pt"
shp.Cells("FillPattern").FormulaU = "0"     # 0 = 无填充
shp.Cells("ShdwPattern").FormulaU = "0"     # 0 = 无阴影
```

## 修改文字格式

**用 `CellsU` 按单元格名访问，不要用 `CellsSRC(1, 0, n)`。** 这是实测踩出来的区别：

```python
# 正确：按名字访问，读写都可靠
shp.CellsU("Char.Font").FormulaU  = '"宋体"'      # 字体名必须带引号
shp.CellsU("Char.Size").FormulaU  = "14 pt"      # 字号
shp.CellsU("Char.Style").FormulaU = "1"          # 1=加粗
shp.CellsU("Char.Color").FormulaU = "RGB(30,30,30)"

# 错误：这种写法不报错但写不进去，读回来全是空字符串
shp.CellsSRC(1, 0, 0).FormulaU = '"宋体"'        # ✗
```

**为什么 `CellsSRC` 不行**：字符节是多行结构，`CellsSRC(节, 行, 列)` 的行索引要指向真实存在的字符行。新建形状的字符行延迟创建，用 `(1, 0, col)` 访问会拿到空单元格——**赋值不抛异常，但读回来是 `''`，等于白写**。这种「静默失败」比报错更危险，会让人误以为设置成功了。

验证方式：写完立刻回读

```python
print(shp.CellsU("Char.Font").FormulaU)    # 应输出 '"宋体"'
```

如果读到 `''`，说明没写进去。

**颜色和几何用 `Cells()` 简写即可**（等价于 `CellsU`）：

```python
shp.Cells("FillForegnd").FormulaU = "RGB(237,242,247)"
shp.Cells("LineColor").FormulaU   = "RGB(54,93,141)"
shp.Cells("LineWeight").FormulaU  = "1.5 pt"
```

## 形状位置

```python
shp.Cells("PinX").FormulaU = "2 in"
shp.Cells("PinY").FormulaU = "3 in"
shp.Cells("Width").FormulaU = "1.5 in"
shp.Cells("Height").FormulaU = "0.5 in"
```

**`FormulaU` 必须带单位**。写 `"2"` 会按内部单位（英寸）解析，容易错位。

读数用 `ResultIU`（英寸）或 `Result("mm")`：

```python
print(shp.Cells("PinX").ResultIU)
print(shp.Cells("PinX").Result("mm"))
```

坐标系**原点在左下**，与常见绘图软件相反，摆放时注意。

## 连接线

```python
for conn in page.Connects:
    print(f"{conn.FromSheet.ID} -> {conn.ToSheet.ID}")
```

普通线段可编辑但**不会自动粘附**到形状；要移动后随动，需用 COM `Drop` 动态连接线 + `GlueTo`。

## 新增形状（模具名本地化，重要）

模具文件名和 Master 名都随 Office 语言变化：

| 场景 | 中文版实际值 |
|---|---|
| 模具文件 | `BASIC_M.vssx`（M=公制），不是 `BASIC_U.vssx`（英制） |
| Master 名 | `矩形`，不是 `Rectangle` |

按英文名取会报「未找到对象名」。稳妥写法：

```python
stencil = None
for fname in ("BASIC_U.VSSX", "BASIC_M.VSSX", "BASIC_U.VSS", "BASIC_M.VSS"):
    try:
        stencil = app.Documents.OpenEx(fname, 64)   # 64 = visOpenHidden
        break
    except Exception:
        continue

try:
    master = stencil.Masters.ItemU("Rectangle")   # 英文版
except Exception:
    master = stencil.Masters.Item(2)              # 中文版矩形 ID=2
```

中文版基本形状常用 ID：`2`=矩形、`4`=正方形、`6`=圆形、`7`=三角形、`28`=圆角矩形。

## 导出预览（用于自检）

```python
page.Export(r"C:\path\preview.png")
```

导出后**必须实际看这张图**，脚本成功退出不等于视觉正确。检查：科学逻辑、标签顺序、坐标刻度、点数、箭头、字号、内容是否被裁、以及透明度是否真的透明。

导出分辨率的临时设置：

```python
old = app.Settings.RasterExportResolution   # 需按版本确认属性名
# 设置 -> 导出 -> 恢复原值，不要改用户全局设置
```

## 保存

```python
doc.Save()
print(bool(doc.Saved))       # VARIANT_BOOL，用 bool() 包一层
```

## 关闭

**不要 Quit 用户的 Visio**，不要杀进程，不要关闭用户的文档。

只有「本次任务自己打开的中转文档」才在明确归属下关闭：

```python
if opened_by_this_task and doc.Name != user_target:
    doc.Close()
```

绝不为了让提示消失而把任意文档标记为已保存。

## 清理中间产物

任务结束时清理，但**只在验证通过后**：

1. 先导出预览并实际查看
2. 确认最终 VSDX 可读、内容正确
3. 再删除本次产生的临时文件

清理边界：

- **只删本次任务自己创建的临时文件**
- 不删用户素材、源图、其他任务的缓存
- 不递归删目录树
- 含符号链接 / junction 的路径拒绝处理
- 校验通过（散列未变）才删；文件被改过就保留

**失败或中断时保留可恢复的现场**，并报告路径，不要为了清理而强行收尾。

## 常见问题

| 现象 | 原因 |
|---|---|
| 文字改了但显示没变 | 形状是组合的子形状，需递归进入 `shp.Shapes` |
| `FormulaU` 赋值报错 | 缺单位或语法错，如 `"2"` 应为 `"2 in"` |
| 找不到 Master | 中文版模具名不同，按 ID 取 |
| 颜色不对 | Visio 用 `RGB()` 函数式，不是十六进制 |
| 导出图是白底 | 未配置透明，需检查实际 alpha |
| 打开模具失败 | 版本差异，VSS / VSSX 并存 |

## 递归遍历组合内形状

```python
def walk(shapes, depth=0):
    for shp in shapes:
        yield shp, depth
        if shp.Shapes.Count > 0:
            yield from walk(shp.Shapes, depth + 1)

for shp, d in walk(page.Shapes):
    print("  " * d, shp.ID, repr(shp.Text))
```

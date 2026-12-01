# Excel 就地编辑

`progid = "Excel.Application"`，工作簿集合 `app.Workbooks`。

## 最容易踩的坑：Dispatch 会开新实例

Excel 的 `Dispatch("Excel.Application")` **即使已有实例在运行，也可能新建一个独立的隐藏进程**。用户看不到你的改动，两边各自打开同一文件，后保存的覆盖先保存的。

所以必须先 `GetActiveObject`：

```python
try:
    app = win32.GetActiveObject("Excel.Application")
except Exception:
    app = win32.Dispatch("Excel.Application")
```

## 定位工作簿

```python
import os
def norm(p): return os.path.normcase(os.path.abspath(p))

wb = None
for w in app.Workbooks:
    if norm(w.FullName) == norm(target):
        wb = w
        break
```

Excel 还有个特殊情况：用户可能只开了工作簿但没保存过（`FullName` 为空）。这时用 `w.Name` 匹配。

## 定位工作表

```python
ws = wb.Worksheets("Sheet1")      # 按名字
ws = wb.Worksheets(1)             # 按序号
ws = wb.ActiveSheet               # 当前活动表
```

名字带空格或中文时直接用字符串即可。`Sheets` 和 `Worksheets` 区别：`Sheets` 包含图表页。

## 单元格读写

```python
# 读
val = ws.Cells(2, 3).Value          # 第2行第3列
val = ws.Range("C2").Value          # A1 写法，更直观

# 写
ws.Range("C2").Value = "完成率"
ws.Range("D2").Value = 0.87
ws.Cells(3, 4).Value = 42
```

**行列为 1-based**，`Cells(1,1)` 是 A1。

## 区域操作

```python
rng = ws.Range("A1:D10")
rng = ws.Range(ws.Cells(1,1), ws.Cells(10,4))   # 等价，便于计算

rng.Value = 1                                    # 整块赋值

# 读成二维元组
data = rng.Value
for row in data:
    print(row)
```

整块读写比逐格快几十倍，数据量大时务必用区域操作。

## 公式

```python
ws.Range("E2").Formula = "=SUM(A2:D2)"
ws.Range("E2").FormulaR1C1 = "=SUM(RC[-4]:RC[-1])"   # 相对引用
ws.Range("E2").Value = "=SUM(A2:D2)"                   # 也会被识别为公式
```

读公式文本用 `.Formula`，读计算结果用 `.Value`。若只想取值不想留公式：

```python
ws.Range("E2").Value = ws.Range("E2").Value
```

## 格式

```python
r = ws.Range("A1:D1")
r.Font.Name = "宋体"
r.Font.Size = 12
r.Font.Bold = True
r.Font.Color = 0x0000FF          # BGR 格式：红
r.Interior.Color = 0xE0E0E0      # 背景色
r.HorizontalAlignment = -4108     # -4108=居中 -4131=左 -4152=右
r.VerticalAlignment = -4108
r.NumberFormat = "0.00%"          # 百分比
r.NumberFormat = "@"              # 文本格式
r.WrapText = True
```

**颜色是 BGR 不是 RGB**：红色 `0x0000FF`，蓝色 `0xFF0000`。算错会得到互补色。

## 列宽行高

```python
ws.Columns("A").ColumnWidth = 15
ws.Rows(1).RowHeight = 24
ws.Columns("A:D").AutoFit()
```

`AutoFit()` 对含大量文本的列可能过宽，酌情手动定宽。

## 批量替换

```python
ws.Cells.Replace(What="待更新", Replacement="已完成", LookAt=2)   # 2=整格匹配
ws.Cells.Replace(What="待更新", Replacement="已完成", LookAt=1)   # 1=部分匹配
```

`LookAt` 语义容易搞反：`1` 是 `xlPart`（包含即匹配），`2` 是 `xlWhole`（整格相等）。

## 增加/删除行列

```python
ws.Rows(2).Insert()
ws.Columns("C").Delete()
ws.Rows(5).EntireRow.Delete()
```

删除会移动引用，注意后续操作的行号。

## 工作表管理

```python
ws_new = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
ws_new.Name = "汇总"
```

## 保存

```python
wb.Save()
print(wb.Saved)
```

另存会使 `FullName` 改变，本 skill 不用。

## 常见问题

| 现象 | 原因 |
|---|---|
| 改动看不到 | 附加到了新实例，检查 `app.Workbooks.Count` 是否与用户窗口一致 |
| `Value` 读到 `None` | 空单元格返回 None，不是空字符串 |
| 日期读成数字 | Excel 存的是序列号，用 `.Text` 读显示值 |
| 公式不计算 | `app.Calculation = -4105`（自动）或 `ws.Calculate()` |
| 文件被占用 | 用户开着且未保存，正常；保存即可 |

## 关闭

不 Quit 用户实例。若是自己新建的：`wb.Close(SaveChanges=False)` 后 `app.Quit()`。

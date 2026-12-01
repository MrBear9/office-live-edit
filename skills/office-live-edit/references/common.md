# 通用：附加、定位、保存、释放

四个 Office 应用共用同一套套路，差异在「怎么找文档」和「怎么改内容」。

本文件吸收了 `visio-journal-figures` 插件的两条核心纪律，改写为就地编辑场景：
**一文档原则**（永不重复新建）与 **验证后再清理**（先看图再删缓存）。

## 一、附加到用户已打开的实例

```python
import win32com.client as win32

def get_app(progid):
    """优先附加用户已开的实例；没有则新建。第二个返回值表示是否附加成功。"""
    try:
        return win32.GetActiveObject(progid), True
    except Exception:
        return win32.Dispatch(progid), False
```

**为什么必须先试 `GetActiveObject`**：`Dispatch` 在已有实例运行时会**新开一个隐藏实例**（Excel 尤其如此），你的修改会写进一个用户看不见的进程；用户那个窗口毫无变化，两边各自持有一份文件，最后谁保存谁覆盖谁，可能丢数据。

## 二、一文档原则（来自 visio-journal-figures）

**绝不产生多版本文件，绝不反复打开。**

- 不生成 `草稿_1.vsdx`、`draft_2.xlsx`、`临时版.docx`
- 不反复打开导出的预览图「看看效果」
- 同一目标路径只 `Open` 一次，之后一律复用

```python
def find_doc(collection, target):
    import os
    want = os.path.normcase(os.path.abspath(target))
    for d in collection:
        try:
            if d.FullName and os.path.normcase(os.path.abspath(d.FullName)) == want:
                return d
        except Exception:
            continue
    return None
```

路径比较必须归一化，否则大小写或分隔符差异会导致找不到。

## 三、动手前检查未保存的修改

```python
if not doc.Saved:
    # 用户有未保存的改动，先说清楚再动手
    ...
```

不要擅自 `Save` 用户正在编辑的内容，也不要覆盖。我们的目的是改，但**在用户手上有未落盘改动时贸然操作会打断对方**。

## 四、按路径定位文档

不同应用的集合名不同：

| 应用 | 文档集合 | 元素标识 |
|---|---|---|
| Word | `app.Documents` | `d.FullName` |
| Excel | `app.Workbooks` | `wb.FullName` |
| PowerPoint | `app.Presentations` | `p.FullName` |
| Visio | `app.Documents` | `d.FullName` |

拿不到路径时先列出全部打开的文档，让用户确认：

```python
for i, d in enumerate(app.Documents, 1):
    print(i, d.Name, d.FullName, "已保存" if d.Saved else "有未保存修改")
```

## 五、保护性修改（可回退）

批量改动放进撤销作用域，出错整批撤回。Visio 用 `BeginUndoScope` / `EndUndoScope`，Word/Excel 可先记录原值再改。

```python
scope = doc.BeginUndoScope("DSH 修改")     # Visio
try:
    ...
    doc.EndUndoScope(scope, True)
except Exception:
    doc.EndUndoScope(scope, False)
    raise
```

## 六、保存

```python
doc.Save()          # 存回原文件。这是本 skill 的唯一正确保存方式
```

- **不要用 `SaveAs`**：会生成新文件，违背「不重新生成」。
- 只读文件会抛异常。先检查 `doc.ReadOnly`，是只读就告诉用户。
- 验证结果：`bool(doc.Saved)` 应为 `True`。

## 七、释放（不做会挂死）

Python 侧：

```python
doc.Close(SaveChanges=0)   # 0 = 不保存，因为已经 Save() 过了
del doc
app.Quit()                 # 仅限自己新建的实例！
del app
```

PowerShell 侧必须显式释放：

```powershell
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
```

**用户开着的实例不要 Quit，不要杀进程。** 只对本次任务自己 `Dispatch` 出来的实例 Quit。

## 八、验证后才清理（来自 visio-journal-figures）

任务结束默认要清理中间产物，但**必须按顺序**：

1. **先验证**：导出预览 / 回读内容，实际看到结果正确
2. **再清理**：删除本次任务产生的临时文件

清理边界：

- **只删本次任务自己创建的临时文件**
- 不删用户素材、源图、其他任务的缓存、Office 恢复文件
- 不递归删目录树
- 含符号链接 / junction 的路径拒绝处理
- 校验和未变才删；文件被改过就保留

**失败或中断时保留现场**并报告路径，不要为了干净而强行删掉可恢复的文件。

不要声称「缓存已全部清理」而实际保留了部分——如实报告剩余文件。

## 九、常见故障

| 现象 | 原因 | 解法 |
|---|---|---|
| 打开文件卡住不返回 | 残留隐藏进程锁着文件 | 杀掉该应用进程后重开 |
| `GetActiveObject` 失败但用户说开着 | 用户开的是 WPS 不是 Office | 确认进程名：`WINWORD.EXE` vs `wps.exe` |
| 中文输出乱码 | 控制台编码 | 设 `PYTHONIOENCODING=utf-8` |
| 修改没显示 | 附加到了另一个实例 | 检查是否误用 Dispatch |
| `pywin32` 缺失 | 未安装 | `pip install --user pywin32` |
| 只读文档报错 | 文件属性只读 | 告知用户，不要擅自改文件属性 |
| 保存后内容没变 | 改的是 Range 副本 | 确认对 Document 内对象操作 |
| PowerShell 7 下 `GetActiveObject` 失效 | PWSH 7 兼容问题 | 改用 Windows PowerShell 5.1 |

## 十、批量替换

各应用都有原生查找替换，比逐个改文本快且不破坏格式。

Word 用 `Content.Find`（见 `word.md`），Excel 用 `Range.Replace`（见 `excel.md`），PowerPoint / Visio 需遍历形状后改 `TextRange.Text` / `Shape.Text`。

## 十一、安全边界

- 改动前先确认目标段落/单元格/形状定位正确，宁可多读一次也不要改错地方
- 涉及删除、清空、覆盖整段的操作，先说清要改什么，等用户确认
- 用户没要求关闭时不要关应用，也不要 `Quit` 用户的实例
- 不把任意文档标记为已保存来抑制提示

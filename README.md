# Office Live Edit

在**已经打开的** Microsoft Word / Excel / PowerPoint / Visio 窗口里直接改内容，保存回同一个文件——而不是读取文件、生成一份新的。

> Edit Office documents in the windows you already have open. The change appears where you are looking, and the file stays the same file.

## 为什么做这个

一般的文档生成是「读文件 → 改副本 → 另存一份」。可在真实工作里，经常不是这样：

- 你正在 Word 里改一段话，希望 AI 就改这一段，别的地方一个字都别动
- 你开着 Excel 做表，只想让某个单元格变成新值
- 你的 PPT 已经排好版，只想换掉标题，格式全留下
- 你要求「不要生成新文件」，因为一有新文件就要重新核对版本

本插件通过 Windows COM **附加到你眼前那个 Office 进程**，改完当场可见，`Save()` 回原文件。

## 安装

需要 **Windows + Microsoft Office**（Word / Excel / PowerPoint / Visio 任一或全部）+ **Python 3**。

### 1. 装依赖

```powershell
pip install --user pywin32
```

### 2. 安装插件

一条命令装好两边：

```powershell
pnpm run install:all
```

它会做两件事：
1. 把技能挂到 `~/.agents/skills/office-live-edit`——**Codex 和 DSH 都会扫这里**
2. 注册 Codex 插件并安装

想分开装：

```powershell
pnpm run install:skill    # 只挂技能（两边都能用，但 Codex 不显示在插件列表）
pnpm run install:codex    # 只装 Codex 插件
```

也可以全手动：

```powershell
codex plugin marketplace add <本仓库根目录>
codex plugin add office-live-edit@mrbear9-office
```

装完重启 Codex。

> **`pnpm install` 不会安装这个插件。** 那条命令只是装 npm 依赖（本项目零依赖，等于什么也没做）。要装工具用的是上面那几条 `install:*` 脚本。

### 3. 确认可用

```powershell
python skills/office-live-edit/scripts/office.py status
```

它会列出当前开着的 Office 文档。看到内容就说明通了。

## 在 DeepSeek Harness (DSH) 里使用

Codex 用插件机制，DSH 不用——它只认目录里的 `SKILL.md`。但**同一份 `SKILL.md` 两边通用**，不需要改任何内容。

`pnpm run install:all` 或 `pnpm run install:skill` 已经处理好了。原理是把技能目录挂到 `~/.agents/skills`，**这个路径 Codex 和 DSH 都会读**：

| 工具 | 扫描路径 | 说明 |
|---|---|---|
| Codex | `$HOME/.agents/skills` | 官方文档列为 USER 范围 |
| DSH | `~/.agents/skills` | 优先级 500 |

用目录联接（junction）而不是复制，所以 `git pull` 之后两边同时生效，不用手动同步。junction 在 Windows 上创建不需要管理员权限。

放进去就生效，DSH 无需重启。

### 手动挂载

```powershell
node scripts/link-skill.mjs --dry-run   # 先看要做什么
node scripts/link-skill.mjs             # 实际执行
```

脚本是幂等的：已存在正确链接时什么都不做；遇到同名**真实目录**会拒绝并退出，不会擅自删除你可能自己放的副本。

### DSH 的完整扫描路径

| 优先级 | 路径 | 说明 |
|---|---|---|
| 100 | `<项目根>\.dsh\skills` | 单项目 |
| 200 | `<项目根>\.agents\skills` | 单项目，Codex 也读 |
| 300 | `customSkillDirs` 配置项 | 需改 profile |
| 400 | `$DSH_HOME\skills` | 跨项目 |
| 500 | `~\.agents\skills` | 跨项目，**Codex 也读，推荐** |


## 怎么用

在和 Codex 对话时直接说人话，插件会自己匹配：

- 「在打开的 Word 里把第二段改成宋体四号」
- 「把当前 Excel 的 B2 改成 92%」
- 「这页 PPT 的标题换掉，正文别动」
- 「Visio 里那个矩形改成蓝色」

也可以显式点名：`$office-live-edit`。

**前提**：目标文档要**先在 Office 里打开**。没打开的话脚本会新起一个实例，你就看不到过程了。

## 四个组件的能力

| 组件 | 能做 |
|---|---|
| Word | 改段落、设字体字号、插入内容、加标题、查找替换、表格读写、页眉页脚 |
| Excel | 单元格/区域读写、公式、格式、列宽、批量替换、工作表管理 |
| PowerPoint | 改形状文字、字体、位置尺寸、新增幻灯片与文本框、备注、遍历组合 |
| Visio | 改形状文字、字体、位置、颜色、连接线、递归遍历组合、导出预览 |

详细用法见 `skills/office-live-edit/references/`。

## 几条硬规则

这些是踩过坑总结出来的，写进插件里强制执行：

1. **先附加再新建**——`GetActiveObject` 优先。用 `Dispatch` 会开一个隐藏实例，你改了用户看不见，两边互相覆盖。
2. **一文档原则**——不产生 `草稿_1.docx` 这类多版本文件，同一路径只打开一次。
3. **改段落避开段落标记**——`Range.End - 1`，否则会吞掉下一段。
4. **保存用 `Save()`**——不是 `SaveAs`，那会生成新文件。
5. **中文字体设四个属性**——`Name` / `NameFarEast` / `NameAscii` / `NameOther`。
6. **不 Quit 用户的实例**——改完放手，别关人家窗口。
7. **验证后才清理**——先看到结果正确，再删临时文件；失败保留现场。

## 开发

```powershell
pnpm run check        # 校验清单和 skill 结构
pnpm run pack         # 打包成 dist/*.zip
pnpm run status       # 列出当前打开的 Office 文档
pnpm run selftest     # 四组件回归测试（会真的开 Office）
```

安装相关：

```powershell
pnpm run install:all     # 技能挂载 + Codex 插件，一次装好
pnpm run install:skill   # 只挂技能
pnpm run install:codex   # 只装 Codex 插件
node scripts/link-skill.mjs --dry-run   # 预览挂载动作
```

注意：**`pnpm install` 与安装本插件无关**。本项目零运行时依赖，那条命令不会把技能或插件装到任何工具里。

## 已知限制

- **仅 Windows**：COM 是 Windows 专有。macOS 上的 Office 用 AppleScript，是另一套。
- **需要装 Office**：不能操作 WPS 或 LibreOffice。
- **需要 pywin32**：运行插件的 Python 环境里要有它。
- **PPT 无法隐藏窗口**：PowerPoint 的 COM 不支持 `Visible = False`。
- **Visio 模具名随语言变化**：中文版是「矩形」不是 `Rectangle`，插件里已做兼容。

## 目录结构

```
office-live-edit/
├── .codex-plugin/plugin.json      # Codex 插件清单
├── .agents/plugins/marketplace.json
├── skills/office-live-edit/
│   ├── SKILL.md                   # 技能主入口（铁律 + 路由）
│   ├── references/                # 四组件详细参考
│   └── scripts/                   # 公共库 + 自检
├── scripts/                       # 打包与校验（Node）
├── install.ps1
└── package.json
```

## 许可

MIT

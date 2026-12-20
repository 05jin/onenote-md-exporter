# OneNote 导出 Markdown

更新日期：2026-12-21

第一次用先看 [使用说明.md](使用说明.md)，按「准备程序 → 先导一页 → 整本导出 → 核对」做。本篇写安装细节、命令和设置。

把桌面版 OneNote 笔记本批量转成 Markdown 文件夹。工具走 OneNote → Word → Pandoc，本机离线完成。

本仓库：<https://github.com/05jin/onenote-md-exporter>  
上游：<https://github.com/alxnbl/onenote-md-exporter>

当前这份源码已修过表格单元格里多张图片丢失、路径、过滤、失败重试、假 `<img>` 打断抽图，并可指定导出根目录，见 [修改记录.md](修改记录.md)。

别人直接用时，到本仓库 Releases 下载 `OneNoteMdExporter.v1.6.1.zip`，解压后运行 `OneNoteMdExporter.exe`。发行包是自包含的，不必另装 .NET。v1.6.1 发行包包含表格多图修复，还没有路径过滤、原标题匹配、失败重试、改用原页发布、假 `<img>` 不打断抽图，以及指定导出根目录。要用这些行为，需从当前源码编译。

## 要安装什么

| 软件 | 是否必须 | 说明 |
| --- | --- | --- |
| Windows 10 及以上 | 必须 | 工具只跑 Windows |
| 桌面版 OneNote 2013+ | 必须 | 商店版「OneNote for Windows 10」不行。路径一般是 `C:\Program Files\Microsoft Office\root\Office16\ONENOTE.EXE` |
| 桌面版 Word 2013+ | 必须 | OneNote 先把页面发布成 DocX，没有 Word 导不出 |
| Pandoc | 必须 | 官方发行包已带。从源码编译时，要把 `pandoc.exe` 解压到 `src/OneNoteMdExporter/pandoc/` |
| .NET 10 | 看用法 | 官方发行包是自包含的，运行不必另装。从源码编译需要 .NET 10 SDK |
| Visual Studio / MSBuild | 仅编译 | `dotnet build` 处理不了 OneNote 的 COM 引用，要用 Visual Studio 的 MSBuild |

### 已有 OneNote 时怎么补 Word

导出依赖桌面 OneNote 和桌面 Word 同时可用。笔记本已经在当前 OneNote 里时，不要为了装 Word 去卸载 OneNote。

和现有 Click-to-Run OneNote 能共存、不必先卸 OneNote 的，是同一通道的零售/订阅桌面版，例如：

- Microsoft 365 个人版 / 家庭版
- Word 2024 零售版
- Office 家庭版 2024 / 家庭和业务版 2024

位数要一致，这台机器是 64 位。批量授权的 LTSC / 批量版通道不同，容易和当前 OneNote 冲突。

Word 需要能正常启动。未激活时，只要还能打开并完成 DocX 发布，导出仍可进行。

### 这台机器当前环境

- OneNote：`Microsoft OneNote - zh-cn`，`16.0.20625`，桌面版
- Word：随 `Microsoft 365 企业应用版 - zh-cn` 安装
- .NET SDK：`10.0.401`
- MSBuild：Visual Studio Community 2026
- 源码：`D:\OneNoteExport\onenote-md-exporter`

## 怎么导出

### 1. 准备

1. 打开桌面版 OneNote，确认要导出的笔记本已经加载。
2. 确认 Word 能启动。
3. 工具和 OneNote 都用普通权限启动，不要用管理员身份。
4. 导出前自己留一份 OneNote 备份。密码分区要先解锁；手写内容不会正确导出。

从源码编译：

```powershell
# 解压 pandoc.exe 到 src\OneNoteMdExporter\pandoc\
& "d:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe" `
  "D:\OneNoteExport\onenote-md-exporter\src\OneNoteMdExporter\OneNoteMdExporter.csproj" `
  /p:Configuration=Debug /p:Platform=AnyCPU
```

编好的程序：

`D:\OneNoteExport\onenote-md-exporter\src\OneNoteMdExporter\bin\Debug\net10.0-windows7.0\win-x86\OneNoteMdExporter.exe`

程序按 exe 所在目录找 `pandoc\pandoc.exe` 和 `appSettings.json`。当前默认导出根目录是 `D:\OneNote`，Markdown 写到 `D:\OneNote\md\`。

### 2. 交互导出

1. 进入 exe 所在目录，启动 `OneNoteMdExporter.exe`
2. 选笔记本
3. 格式选 `1`，即 Markdown 文件夹
4. 需要时改高级设置
5. 等导出结束，资源管理器会打开结果目录

### 3. 命令行导出

可以从任意目录启动 exe。程序会转到自己所在目录，读取 `appSettings.json` 和 `pandoc\pandoc.exe`。当前默认导出根目录是 `D:\OneNote`，Markdown 写到 `D:\OneNote\md\`。`D:\OneNote\16.0` 是本机 OneNote 自己的缓存，导出器不会动它。要改到别处，修改 `appSettings.json` 里的 `ExportRootPath`，或命令行加 `-o "路径"`。JSON 里的反斜杠写成 `\\`。相对路径按 exe 目录解析。`ExportRootPath` 留空时，仍写到 exe 目录的 `Exports\`。临时笔记本仍建在 exe 目录的 `Exports\` 下。

笔记本名必须和 OneNote 里显示的完全一致。当前源码的分区可以写标题，也可以写路径，例如 `xxx\新分区 1`。页面标题写 OneNote 原标题即可；旧的截断标题（前 50 字加 `...`）也能匹配。v1.6.1 发行包的分区过滤只看标题，页面过滤要用截断后的标题。

导出整个笔记本：

```powershell
.\OneNoteMdExporter.exe -n "笔记本名" -f 1 --no-input
```

指定输出根目录：

```powershell
.\OneNoteMdExporter.exe -n "笔记本名" -f 1 --no-input -o "D:\OneNoteExport\md-out"
```

只导出一个分区：

```powershell
.\OneNoteMdExporter.exe -n "笔记本名" -f 1 -s "分区名" --no-input
```

只导出一页：

```powershell
.\OneNoteMdExporter.exe -n "笔记本名" -f 1 -s "分区名" -p "页面标题" --no-input
```

`-f 1` 是 Markdown 文件夹，`-f 2` 是 Joplin。`--no-input` 跳过设置问答。页面多、图片多时会比较慢，一页通常要经过 OneNote 发布 DocX 和 Pandoc 转换。

列笔记本、整本导出、对页、合并补导、查图，可用仓库里的 `scripts\`，见 [scripts/README.md](../../scripts/README.md)。

当前源码遇到很大的页面时，预处理克隆可能让 OneNote 报 `0x800706BE`。导出器会重试一次；若预处理再失败，会改用原始页面发布。不要一看到这个错误就先关掉预处理。只有自动回退仍失败时，才临时把 `DisablePageXmlPreProcessing` 设为 `true`，只导这一页，然后改回 `false`。v1.6.1 发行包没有这一步自动回退。

### 4. 导出结果长什么样

```text
D:\OneNote\md\笔记本名-日期时间秒\
  resources\          图片和附件
  笔记本名\
    分区\
      页面.md
      父页面\
        子页面.md
```

常用设置在 `appSettings.json`：

| 设置 | 当前默认 | 含义 |
| --- | --- | --- |
| `PanDocMarkdownFormat` | `gfm` | GitHub 风格 Markdown |
| `OneNoteLinksHandling` | `ConvertToWikilink` | 内部链接转成 `[[页面]]`，适合 Obsidian |
| `ProcessingOfPageHierarchy` | `HierarchyAsFolderTree` | 子页面放进父页面文件夹 |
| `ResourceFolderLocation` | `RootFolder` | 图片集中放在导出根目录的 `resources` |
| `ExportRootPath` | `D:\OneNote` | 导出根目录。结果写到 `<根目录>\md\笔记本名-日期时间`。留空则写到 exe 目录下的 `Exports` |
| `UseHtmlStyling` | `true` | 保留颜色等 HTML 样式 |

## 导出后能看到什么

| 内容 | 结果 |
| --- | --- |
| 分区 / 分区组 | 变成文件夹 |
| 普通段落、列表、链接 | Markdown |
| 简单表格 | Markdown 表格 |
| 复杂表格、合并单元格 | HTML `<table>` |
| 图片、附件 | 复制到 `resources`，正文里改成本地引用 |
| 字体颜色、背景色 | HTML，需要编辑器支持 |
| 手写 | 基本丢失 |
| 密码分区 | 未解锁则丢失 |

Obsidian 能显示导出的 HTML 表格。注意：HTML 块里的 Markdown 图片语法通常不会渲染，所以表格单元格里的图会保持 `<img>`。HTML 块中间也不要插入空行。

## 建议顺序

1. 先导出一个分区，确认文字、表格、图片都在。
2. 再导出整本。页数多时放到空间足够的磁盘；当前默认结果写在 `D:\OneNote\md\`。
3. 抽查图片：Markdown 里不应再出现 `AppData\Local\Temp` 这类临时路径。笔记正文里如果本来就写了 `<img ...>` 或相对路径图片，导出后会原样留下，那不是 OneNote 附件。
4. 确认无误后再考虑删 OneNote 里的原稿。工具不保证百分之百无损。

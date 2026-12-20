# OneNote 导出辅助脚本

更新日期：2026-12-21

第一次导出先看 [src/doc/使用说明.md](../src/doc/使用说明.md)。这些脚本配合本仓库的 OneNote Md Exporter 使用。导出本身仍走桌面 OneNote、Word 和 Pandoc。脚本负责列笔记本、启动导出、对页、合并补导结果、检查图片引用。

`export-notebook.ps1` 默认先找带 `pandoc\pandoc.exe` 的 Debug 程序，没有再找发行包目录。启动时会打印实际使用的 `ExporterDir`，以及结果将写入的根目录。当前默认根目录是 `D:\OneNote`。可用 `-OutputDir` 临时改掉，或改导出程序 `appSettings.json` 里的 `ExportRootPath`。

当前源码编出来的 Debug 程序一般在：

`src\OneNoteMdExporter\bin\Debug\net10.0-windows7.0\win-x86\OneNoteMdExporter.exe`

发行包目录一般在：

`src\OneNoteMdExporter\bin\Release\net10.0-windows7.0\win-x64\publish`

也可用 `-ExporterDir` 指定别的目录。主目录和补导必须用同一个 `ExporterDir`，否则结果会写到两棵目录树里。运行前打开桌面版 OneNote。工具和 OneNote 都不要用管理员身份。

路径过滤、原标题匹配、失败重试和改用原页发布，这些是 v1.6.2 和当前源码里的行为。已发布的 `OneNoteMdExporter.v1.6.1.zip` 还没有这些修复。

## 建议顺序

1. 列出笔记本，确认名字和页数。
2. 导出整本。
3. 导出页面清单，按创建时间找出缺页。
4. 缺页按分区或单页补导。导出目录名已精确到秒；若仍撞上已有目录，会再加数字后缀。补导后马上合并。
5. 把补导目录并回主目录。
6. 再对一次缺页，并检查图片引用。

回收站分区 `OneNote_RecycleBin` 不会导出。对页脚本会跳过它。

这次实际碰到的失败、原因和处理，见 [问题与解决.md](问题与解决.md)。

## 命令

在仓库根目录执行。笔记本名必须和 OneNote 里显示的完全一致。

```powershell
# 列出笔记本和页数
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\list-notebooks.ps1

# 导出整本
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export-notebook.ps1 -Notebook "笔记本名"

# 指定导出程序目录，补导时与主目录保持一致
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export-notebook.ps1 -Notebook "笔记本名" -ExporterDir "导出程序目录"

# 指定导出根目录
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export-notebook.ps1 -Notebook "笔记本名" -OutputDir "D:\OneNoteExport\md-out"

# 只导出一个分区，或一页
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export-notebook.ps1 -Notebook "笔记本名" -Section "分区名"
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export-notebook.ps1 -Notebook "笔记本名" -Section "分区名" -Page "页面标题"

# 导出 OneNote 页面清单
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\dump-onenote-pages.ps1 -Notebook "笔记本名"

# 按分区统计页数
py scripts\compare-onenote-md.py "笔记本名" "导出目录" "scripts\out\pages-笔记本名.json"

# 按创建时间找出缺页
py scripts\find-missing-pages.py "笔记本名" "导出目录" "scripts\out\pages-笔记本名.json"

# 把补导目录并回主目录
py scripts\merge-exports.py "笔记本名" "主目录" "补导目录1" "补导目录2"

# 检查图片是否落到 resources，有没有临时路径
py scripts\audit-export-images.py "导出目录"
```

导出目录指 `D:\OneNote\md\笔记本名-日期时间` 这一层，里面应有 `resources` 和以笔记本名命名的文件夹。`ExportRootPath` 留空时，这一层在 exe 目录的 `Exports\md\` 下。`scripts\out\` 里的页面清单只留在本机，不进仓库。笔记本名含 Windows 非法文件名字符时，JSON 文件名会把这些字符换成 `_`。

`compare-onenote-md.py` 会按导出器的规则清理分区文件夹名，默认标题最大长度 50。若改过 `PageTitleMaxLength`，把新长度作为第 4 个参数传入。

## 补导时注意

- 页面标题超过 `PageTitleMaxLength`（默认 50）时，工具会截成前 50 个字符再加 `...`。v1.6.2 的 `-Page` 可用 OneNote 原标题；v1.6.1 发行包仍要用截断标题。
- 只写分区标题时，多个同名分区都会被导出。要只导其中一个，写成路径，例如 `xxx\新分区 1`。v1.6.1 发行包的分区过滤只看标题。
- 父页面标题清理后变成空，或截断后以 `...` 结尾时，Windows 可能写不出子页面路径。v1.6.2 会去掉末尾的点和空格。v1.6.1 发行包仍可临时加大标题长度，只补那一页。
- 大页在预处理克隆时可能报 `0x800706BE`，OneNote 随后重启。用带失败回退的 v1.6.2 再导：它会重试一次，预处理再失败时改用原页发布。不要先关预处理。v1.6.1 发行包没有这一步自动回退。
- 自动回退仍失败时，才临时把 `DisablePageXmlPreProcessing` 设为 `true` 再导那一页，导完改回 `false`。
- `0x8001010A` 多半是 OneNote 或 Word 正忙。等进程空闲后重试该页。

## 文件

| 文件 | 用途 |
| --- | --- |
| `list-notebooks.ps1` | 列出当前 OneNote 笔记本和页数 |
| `export-notebook.ps1` | 在导出程序目录启动导出器 |
| `dump-onenote-pages.ps1` | 把页面标题、分区路径、创建时间写成 JSON |
| `compare-onenote-md.py` | 按分区比较 OneNote 页数和 Markdown 文件数 |
| `find-missing-pages.py` | 按创建时间找出还没导出的页 |
| `merge-exports.py` | 把补导出来的缺页和图片并回主目录 |
| `audit-export-images.py` | 检查图片引用是否存在、是否还指向临时目录 |
| `问题与解决.md` | 导出时遇到的问题和对应处理 |

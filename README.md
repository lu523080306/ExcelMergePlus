# ExcelMergePlus

简体中文 | [English (upstream)](https://github.com/skanmera/ExcelMerge/blob/master/README.md) | [日本語 (upstream)](https://github.com/skanmera/ExcelMerge/blob/master/README.jp.md)

Excel / CSV / TSV 的图形化差异比较与合并工具（Windows 桌面应用），基于 [skanmera/ExcelMerge](https://github.com/skanmera/ExcelMerge) 演进。当前版本 **1.5.0**。

在保留上游「并排查看差异」能力的基础上，本项目重点补齐了：

- **内存合并**：按差异块、整文件或任意选区把一侧内容同步到另一侧，`Ctrl+S` 落盘，`Ctrl+Z` / `Ctrl+Y` 撤销重做。
- **SVN 场景适配**：识别 TortoiseSVN 传入的历史副本，提供「分块合并」与「只读」模式。
- **大表性能优化**：流式读取、按需加载 Sheet、稀疏 diff 模型、字符串池、只定向写回目标 Sheet。
- **字节级安全**：只读打开不回写文件；无改动保存不产生字节变化；内容与对侧一致时直接用对侧字节覆盖。
- **公式保护**：合并时不会用来源值覆盖目标公式格，并提示被跳过的公式数量。
- **中文本地化**：默认简体中文界面，可切换 English / 日本語。

## 支持的文件格式

| 格式 | 读取 | 写回 |
|------|------|------|
| `.xlsx` / `.xlsm` | 支持 | 纯数据表走定向 XML 写回；复杂结构回退 NPOI 整本保存 |
| `.xls` | 支持 | NPOI 整本保存（不走定向 XML 写回） |
| `.csv` | 支持 | 支持（按单 Sheet 处理） |
| `.tsv` | 支持 | 支持（按单 Sheet 处理） |

同一工作簿按 Sheet 逐一比较；不同 Sheet 的差异会在 Sheet 下拉框中以红色标记。

## 系统要求

- Windows 7 SP1 或更高版本
- .NET Framework 4.5.2 或更高
- 程序以 `AnyCPU` + `Prefer32Bit=false` 编译，在 64 位系统上以 64 位进程运行，便于处理大表

## 安装

### 使用安装包

运行构建产物 `Build\Release\ExcelMergeSetup.msi`。安装包要求 .NET Framework 4.5.2 及以上，默认以 x86 平台安装到 `Program Files (x86)\ExcelMerge`。

### 使用源码构建

见下文「从源码构建」。

## 快速开始

### 命令行启动

```bash
ExcelMerge.GUI.exe diff -s "左文件路径" -d "右文件路径"
```

省略子命令时默认执行 `diff`：

```bash
ExcelMerge.GUI.exe -s "left.xlsx" -d "right.xlsx"
```

### 在界面中打开文件

- 通过菜单「文件 → 打开源文件 / 打开目标文件」选择文件。
- 也可以把文件直接拖到左、右两侧的路径输入框。
- 菜单「文件 → 最近文件 / 最近文件组」可快速恢复上次的对比。

### 从 Git 作为 difftool 启动

`.gitconfig`：

```ini
[diff]
    tool = ExcelMerge

[difftool "ExcelMerge"]
    cmd = \"C:/Program Files (x86)/ExcelMerge/ExcelMerge.GUI.exe\" diff -s \"$LOCAL\" -d \"$REMOTE\" -v -k

[alias]
    windiff = difftool -g -y -t ExcelMerge
```

### 从 Mercurial 作为 diff 工具启动

`mercurial.ini`：

```ini
[merge-tools]
excelmerge.executable = C:\Program Files (x86)\ExcelMerge\ExcelMerge.GUI.exe
excelmerge.diffargs = diff -s $parent1 -d $child -v -e empty -k

[tortoisehg]
vdiff = excelmerge
```

### 从 TortoiseSVN 启动

在 TortoiseSVN 的「设置 → 差异查看器 → 外部程序」中配置：

```text
"C:\Program Files (x86)\ExcelMerge\ExcelMerge.GUI.exe" -s %base -d %mine -v
```

工具会根据文件名识别 SVN 历史副本（如 `xxx.xlsx-revBASE.svn00d.tmp.xlsx`）：

- 一侧是历史副本、另一侧是工作副本 → 固定**左 → 右**（历史副本 → 工作副本）合并；
- 两侧都是历史副本 → 只读，不提供合并；
- 两侧都是普通文件 → 普通对比，左右两个方向都可合并。

> 资源管理器右键菜单由 `ExcelMerge.ShellExtension`（SharpShell）提供，需要自行注册或另行打包；当前 `installer\build-msi.cmd` 只收录 GUI 输出。

## 命令行参数

```text
ExcelMerge.GUI diff [Options]
```

| 选项 | 说明 | 类型 | 默认 |
|------|------|------|------|
| `-s` / `--src-path` | 源文件路径 | string | |
| `-d` / `--dst-path` | 目标文件路径 | string | |
| `-c` / `--external-cmd` | 指定外部命令名称；文件类型不支持或发生异常时调用 | string | |
| `-i` / `--immediately-execute-external-cmd` | 不弹错误对话框，直接执行外部命令 | bool | false |
| `-w` / `--wait-external-cmd` | 等待外部进程结束 | bool | false |
| `-v` / `--validate-extension` | 打开前校验扩展名 | bool | false |
| `-e` / `--empty-file-name` | 空文件名占位符；传入该名称时创建空工作簿 | string | |
| `-k` / `--keep-file-history` | 不把本次文件加入最近文件 | bool | false |

> 目前只实现了 `diff` 子命令；`Merge` 为后续预留，尚未注册到 `CommandFactory`。

## 界面与交互

- **顶部工具栏**：提取差异、交换左右、上一张 / 下一张 Sheet、Sheet 下拉框（红色 = 有差异）、全部显示 / 仅显示差异、左右文件路径与 Sheet、差异统计与跳转按钮。
- **搜索**：支持精确匹配、区分大小写、正则；`F8` / `F9` 在匹配项之间跳转。
- **小地图定位**：左右两侧的缩略定位区可快速拖动到表格对应位置。
- **差异着色**：新增、删除、修改的单元格与行使用可配置颜色显示。
- **复制**：`Ctrl+C` 以 TSV 复制选中单元格，`Ctrl+Shift+C` 以 CSV 复制。

## 合并

在左侧或右侧表格上**右键**打开合并菜单：

- `Use this xlsx block`：把当前差异块同步到另一侧；
- `Use this whole file`：把整个文件同步到另一侧；
- `Use this selection`：普通对比模式下，把当前选区同步到另一侧。

合并方向：

- **普通对比**：左表 → 右、右表 → 左，两个方向都可用；
- **SVN 分块模式**：固定左 → 右；
- **SVN 只读**：合并项禁用。

合并不会立即写盘，而是先进入内存中的 `MergeSession`：

- `Ctrl+S` 保存到目标文件；
- `Ctrl+Z` / `Ctrl+Y` 撤销 / 重做；
- 对应一侧存在未保存改动时，路径框右侧显示红色 `*`。

保存时的安全与字节策略：

- **公式格不覆盖**：目标格是公式时跳过写入，并在保存后提示跳过的公式数量（**单元格公式的合并/同步尚未实现**，详见「已知限制」）；
- **定向写回**：纯数据表只替换目标 Sheet 的 XML，其余 Sheet / 部件保持原字节；含合并单元格、公式、条件格式、数据验证、图表、表格、超链接等结构时回退到 NPOI 整本保存；
- **无改动不落盘**：内容与原文逐字节相同时不写文件，连修改时间都不变；
- **内容等价镜像**：目标与对侧的内容完全等价时，直接用对侧原始字节覆盖目标，避免 SVN / Git 因工具重写文件而误报「已修改」；
- **外部修改与文件锁**：保存前检测目标是否被外部修改；文件被占用时可重试。

## 设置

设置统一保存到：

```text
%APPDATA%\ExcelMerge\ExcelMerge.yml
```

### 通用设置

- 读取：跳过开头空行 / 空列、裁剪末尾空行 / 空列；
- 比较：忽略大小写、忽略前后空格；
- 行为：无差异提示、自动展开单元格差异、自动聚焦第一个差异；
- 样式：列宽、最大行高、自动行高、交替行颜色、表头颜色、增删改颜色、字体；
- 日志：单元格 / 新增行 / 删除行的日志格式。

### 文件设置

可为特定文件或 Sheet 指定：

- Sheet 序号 / 名称 / 启动 Sheet；
- 列头 / 行头所在行列；
- 表头匹配是否精确匹配、是否使用正则；
- 行头最大宽度。

### 外部命令

在「设置 → 外部命令」中配置名称、可执行文件和参数，参数支持：

| 变量 | 含义 |
|------|------|
| `${SRC}` | 源文件路径 |
| `${DST}` | 目标文件路径 |

### 语言

「设置 → 语言」可在简体中文（默认）、English、日本語之间切换；中文资源缺失时会回退到英文。

## 快捷键

| 快捷键 | 说明 |
|--------|------|
| `Ctrl + →` | 下一个修改单元格 |
| `Ctrl + ←` | 上一个修改单元格 |
| `Ctrl + ↓` | 下一个修改行 |
| `Ctrl + ↑` | 上一个修改行 |
| `Ctrl + K` | 下一个新增行 |
| `Ctrl + I` | 上一个新增行 |
| `Ctrl + L` | 下一个删除行 |
| `Ctrl + O` | 上一个删除行 |
| `Ctrl + F` | 搜索单元格 |
| `F9` | 下一个匹配项 |
| `F8` | 上一个匹配项 |
| `Ctrl + C` | 以 TSV 复制选中单元格 |
| `Ctrl + Shift + C` | 以 CSV 复制选中单元格 |
| `Ctrl + D` | 显示 / 隐藏日志控制台 |
| `Ctrl + B` | 输出所选差异为日志 |
| `Ctrl + S` | 保存当前内存合并 |
| `Ctrl + Z` | 撤销合并 |
| `Ctrl + Y` | 重做合并 |
| `Ctrl + PageDown` | 下一张 Sheet（左右按同一序号成对切换） |
| `Ctrl + PageUp` | 上一张 Sheet（左右按同一序号成对切换） |

## 输出差异日志

选中单元格后按 `Ctrl+B`，或右键选择「输出日志」，可把差异输出为文本日志。格式来自「通用设置 → 日志格式」：

| 变量 | 含义 |
|------|------|
| `${ROW}` | 行头 |
| `${COL}` | 列头 |
| `${LEFT}` | 源侧值 |
| `${RIGHT}` | 目标侧值 |

新增行 / 删除行使用独立的格式，仅支持 `${ROW}`。

## 实现要点

- **只读打开**：diff、取 Sheet 名、取值等只读场景使用只读包打开，关闭后磁盘文件字节不变（`WorkbookFileOpener`）。
- **流式读取**：`.xlsx` / `.xlsm` 优先经 ExcelDataReader 读取值，并用 SharpZipLib + XmlReader 解析行列形状；失败或 `.xls` 回退 NPOI（`XlsxStreamReader`）。
- **按需 Sheet**：先只解析 `xl/workbook.xml` 取 Sheet 名，切换 Sheet 后才读取内容，并缓存已读取的 Sheet。
- **稀疏 diff 模型**：等值格与结构行不创建对象，按需从原始行读取；行容器使用数组式结构，差异计数为 O(1)。
- **字符串池**：单次读取内对重复字符串去重，并设置硬上限，避免唯一值多的表被字典拖慢。
- **定向写回**：值级与结构级改动只重写目标 Sheet 的 XML；探测到引用型结构时安全回退 NPOI（`XlsxValueWriter` / `XlsxSheetXmlTarget`）。
- **字节镜像**：保存后若目标与对侧内容等价，用对侧原始字节原子替换目标（`WorkbookFileMirror`）。

## 从源码构建

### 前置条件

- Visual Studio 2022 Build Tools（或带 MSBuild 的 Visual Studio）
- .NET Framework 4.5.2 Targeting Pack；未安装时 `build.cmd` 会通过 NuGet 下载 `Microsoft.NETFramework.ReferenceAssemblies`
- 首次构建需要联网执行 NuGet restore

### 构建 GUI

```bat
build.cmd            :: Debug 构建
build.cmd rebuild    :: Debug 重建
```

产物：`ExcelMerge.GUI\bin\Debug\ExcelMerge.GUI.exe`。

`build.cmd` 会检查 `ExcelMerge.GUI.exe` 是否正在运行，避免输出文件被占用。

### 回归验证

```bat
verify.cmd
```

无头运行 `tests\probes\ApplyVerify.cs`，要求应用后重新 diff 的指标为 `mod=0 add=0 rem=0 addRow=0 remRow=0`，且文件逐行等价。

### 性能 / 行为基线

```bat
tests\o2-baseline.cmd [NpcDir] [SheetName]
```

只读测量并生成快照到 `tests\baseline\`，不会修改产品代码。

### 打包 MSI

```bat
installer\build-msi.cmd
```

脚本会：

1. 以 Release 重建 GUI；
2. 用 WiX 3.11（`tools\WiX.3.11.2`）的 `heat` / `candle` / `light` 打包；
3. 输出 `Build\Release\ExcelMergeSetup.msi`。

发布新版本前需同步递增 `installer\Product.wxs` 与 `ExcelMerge.GUI\Properties\AssemblyInfo.cs` 中的版本号。

## 项目结构

| 目录 | 说明 |
|------|------|
| `ExcelMerge` | 核心库：读取、值模型、diff、内存合并、写回、镜像 |
| `ExcelMerge.GUI` | WPF 界面、命令解析、设置、本地化、PowerShell 控制台 |
| `ExcelMerge.ShellExtension` | SharpShell 资源管理器右键扩展 |
| `ExcelMerge.Installer` / `installer` | MSI 安装工程与 WiX 打包脚本 |
| `FastWpfGrid` | 高性能 WPF 表格控件 |
| `NetDiff` | diff 算法库 |
| `tests` | 回归探针、测试夹具与基线快照 |
| `tools` | WiX 等打包工具 |

## 已知限制

- **单元格公式合并尚未实现**：当前只保证「不破坏目标公式」，不会把来源侧的公式文本同步到目标。公式本身分多种类型，还可能带跨文件引用，处理方式各不相同，暂未确定统一策略：
  - **普通公式**：相对 / 绝对 / 混合引用（`A1`、`$A$1`）与区域引用（`SUM(A1:A10)`），行列增删后需要重定位；
  - **数值公式**：结果为数字的公式，还要处理缓存值与写后重算（`fullCalcOnLoad`），否则 Excel 会显示旧值；
  - **其他公式**：共享公式（从属格只有 `si`）、数组 / 动态数组、数据表等，不能按单格复制；
  - **跨表 / 跨 xlsx 引用**：`Sheet2!A1`、`[Book.xlsx]Sheet1!A1`、定义名称、结构化引用，复制到目标文件后可能指向不存在的 Sheet / 工作簿而变成 `#REF!`。
- 结构级行列增删不处理合并单元格与公式引用改写；插入行不继承样式。
- 合并值时目标格为公式则跳过写入，以保证公式本身不被破坏。
- 定向 XML 写回只适用于「纯数据表」；含合并单元格、公式、条件格式、数据验证、图表、表格、超链接等结构时回退 NPOI 整本保存。
- `.xls` 只能走 NPOI 写回，不享受定向 XML 写回。
- `Merge` 子命令尚未实现。
- 列增删后如果表头位置不符合预期，可在右键菜单选择「以该行/列为表头重新提取差异」。
- SVN 历史副本仅按 TortoiseSVN 的文件名规则识别，不看所在目录。
- 合并菜单项当前为英文文案（`Use this xlsx block` 等）。

## 许可证

MIT License。

上游项目版权：Copyright (c) 2017 skanmera。

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

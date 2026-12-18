# 批量格式转换器

**Word · Excel · PowerPoint · 图片 一键批量转 PDF，可合并为带书签的合集。**

一个面向 Windows 的本地离线小工具：把文件夹（或选中的多个文件）里的 Word、Excel、PowerPoint 与常见图片批量转换为 PDF，可按顺序合并成一本带一级书签的合集，并生成一份中文转换报告。提供中文图形界面、完整命令行和单文件 exe。

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-0078D6.svg)](#运行环境)
[![Python](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](#方式二源码运行)
[![Version](https://img.shields.io/badge/version-v1.0.0-success.svg)](https://github.com/chenmo123321/Format-conversion-Word---PDF-/releases/latest)

![批量格式转换器 GUI](docs/images/gui-demo.png)

> 上图为 6 个样例文件（Word / Excel / PPT / 图片共 8 页）转换完成后的界面：6 成功、0 跳过、0 失败，合集 8 页 6 个书签，耗时 13.8 秒（含打开 Word/Excel/PowerPoint）。

## 目录

- [功能特性](#功能特性)
- [快速开始](#快速开始)
- [图形界面（GUI）](#图形界面gui)
- [命令行（CLI）](#命令行cli)
- [支持格式与转换方式](#支持格式与转换方式)
- [输出、重名、跳过与覆盖](#输出重名跳过与覆盖)
- [书签与合集规则](#书签与合集规则)
- [转换报告](#转换报告)
- [从源码构建 exe](#从源码构建-exe)
- [测试](#测试)
- [项目结构](#项目结构)
- [运行环境](#运行环境)
- [已知限制](#已知限制)
- [排障（FAQ）](#排障faq)
- [许可证](#许可证)

## 功能特性

- **多格式批量转换**：Word（`.doc` `.docx` `.docm` `.dot` `.dotx` `.rtf`）、Excel（`.xls` `.xlsx` `.xlsm`）、PowerPoint（`.ppt` `.pptx` `.pptm`）、图片（`.png` `.jpg` `.jpeg` `.bmp` `.tif` `.tiff` `.webp` `.gif`）。
- **批量与递归**：添加多个文件或整个文件夹；文件夹可递归子文件夹，按文件名自然排序（`2` 排在 `10` 前）。
- **带书签的合集**：按输入顺序把本批 PDF 合并为一本合集，1 个源文件 = 1 条一级书签，书签标题为输出 PDF 文件名。
- **书签可控**：单份 PDF 默认清除源文档标题书签（0 书签）；可用 `--keep-bookmarks` / GUI“保留源标题书签”保留。
- **中文转换报告**：每次转换生成 `转换报告_YYYYMMDD_HHMMSS.txt`，记录选项、逐文件结果、错误原因、合集与书签明细、耗时汇总。
- **不修改源文件**：只读打开、隐藏运行；单份/合集均先写临时文件再原子替换，失败或取消不会留下损坏的 PDF。
- **默认不覆盖**：目标 PDF 已存在时默认跳过；勾选“覆盖已存在的 PDF” / `--overwrite` 才重写。旧文件不是有效 PDF 时会报错并提示，而不是盲目跳过。
- **转换前结构预检**：校验文件魔数与容器结构，损坏/伪装/空文件直接报清晰错误，避免 Office 把损坏文件当纯文本“成功”导出。
- **双形态 + 离线**：tkinter 中文 GUI、完整 CLI、PyInstaller 单文件 exe；全部在本机完成，不联网、不上传任何文件。
- **自带测试**：`tests/test_samples.py` 构造全格式样例并做 85 项断言，覆盖中文路径、递归、合并书签、跳过/覆盖、重名、旧格式、多页 TIFF、损坏文件等。

## 快速开始

### 方式一：直接使用 exe（推荐）

到 [Releases](https://github.com/chenmo123321/Format-conversion-Word---PDF-/releases/latest) 下载：

| Release 资产（下载文件名） | 对应仓库/打包产物名 | 说明 |
| --- | --- | --- |
| `BatchConverter-v1.0.0-GUI.exe` | `批量格式转换器.exe` | 图形界面版（窗口程序，双击即用，约 148 MB） |
| `BatchConverter-v1.0.0-CLI.exe` | `批量格式转换器-命令行.exe` | 命令行版（控制台程序，支持全部 CLI 参数，约 148 MB） |
| `start-gui.bat` | `启动.bat` | 放到 GUI exe 同目录后双击：自动以同目录 `runtime-temp` 作为临时目录再启动 GUI，规避 `%TEMP%` 不可写的环境；脚本同时识别 `批量格式转换器.exe` 与 `BatchConverter-v1.0.0-GUI.exe` |
| `install-deps.bat` | `安装依赖.bat` | 源码方式运行前安装 Python 依赖（exe 用户不需要） |
| `BatchConverter-v1.0.0-source.zip` | `批量格式转换器-源码-v1.0.0.zip` | 源码快照（不含 exe） |

> **关于文件名**：GitHub 会把 Release 资产文件名里的中文替换掉（只保留 ASCII），所以下载到的 exe/bat/zip 是英文名；功能与仓库里打包出的中文名文件完全一致，可自行改名（`start-gui.bat` 对 `批量格式转换器.exe` 与 `BatchConverter-v1.0.0-GUI.exe` 都识别）。

exe 已内嵌 Python 运行时与全部第三方依赖，**不需要安装 Python**；但 Word / Excel / PowerPoint 的转换仍需要本机安装并激活 **Microsoft Office**（只转图片与合并合集不需要 Office）。

> **注意**
> - exe 是 PyInstaller 单文件程序（约 148 MB），每次启动先解压到临时目录，实测冷启动约 3–6 秒（约 5 秒），之后才开始转换。
> - 个别杀毒软件可能对单文件 exe 误报，可加入信任，或改用“方式二：源码运行”。
> - 若本机 `%TEMP%` 不可写（沙箱、受控账户等），直接双击 exe 可能报 `[PYI-xxxx:ERROR] Could not create temporary directory!` 并立即退出。请把 Release 里的 `start-gui.bat`（即仓库里的 `启动.bat`）与 GUI exe 放同一目录后双击它（自动准备同目录 `runtime-temp`），或手动把环境变量 `TEMP`/`TMP` 指到可写目录。

### 方式二：源码运行

要求 Windows 10/11 x64、Python 3.10+、已安装 Microsoft Office。

```powershell
git clone https://github.com/chenmo123321/Format-conversion-Word---PDF-.git
cd Format-conversion-Word---PDF-
python -m pip install -r requirements.txt
python app.py                  # 启动图形界面
python app.py --help           # 命令行帮助（带参数即 CLI）
```

也可以双击项目根目录的 `启动.bat`（同目录有 exe 时优先启动 exe，否则用源码方式启动）或先运行 `安装依赖.bat` 安装依赖。

### 方式三：命令行

```powershell
# 源码方式
python -m converter.cli "D:\资料" -o "D:\输出" --merge

# 命令行 exe（从 Release 下载后；CLI 资产名为 BatchConverter-v1.0.0-CLI.exe）
.\BatchConverter-v1.0.0-CLI.exe "D:\资料" -o "D:\输出" --merge
```

## 图形界面（GUI）

启动后窗口分三块：左侧“待转换文件”列表与“输出位置/选项”；右侧“开始转换 / 进度 / 本次结果”；底部“运行日志”。

![空状态](docs/images/gui-empty.png)

### 基本流程

1. **添加文件**：选择一个或多个文件（可多选）；**添加文件夹**：按当前“递归子文件夹”选项扫描支持的格式，按文件名自然排序加入列表。
2. 列表每行显示序号、文件名、类型（Word 文档 / Excel 表格 / PPT 演示 / 图片）、大小、状态（待转换 → 转换中 → 已完成 / 已跳过 / 失败 / 已取消）。
3. 按需设置“输出位置”和选项（见下表）。
4. 点击 **开始转换**（或按 `Ctrl+Enter`）。转换在后台线程进行，界面不卡；进度条、状态、日志实时更新。
5. 完成后右侧“本次结果”显示成功/跳过/失败/用时，以及合集与报告位置；底部日志给出完整过程。
6. **打开输出文件夹** 直接打开结果目录；**查看报告** 打开本次转换报告；双击列表中的成功/跳过行会打开输出文件夹，双击失败行弹出失败原因。
7. 可随时 **取消**：当前正在转换的文件完成后停止（不会中途损坏 PDF），未处理的文件标记为“已取消”，合集不生成。

### 输出位置与选项（默认值）

| 控件 | 默认 | 说明 |
| --- | --- | --- |
| 输出到指定目录 + 输入框 + 浏览 | 不勾选 | 不勾选时输出到**每个源文件所在目录下的 `PDF` 子文件夹**；勾选后全部输出到指定目录（可点“浏览”选择） |
| 覆盖已存在的 PDF | 不勾选 | 默认跳过已存在的同名 PDF；勾选后覆盖重转 |
| 递归子文件夹 | 勾选 | 添加文件夹时是否递归扫描子文件夹 |
| 合并为带书签的合集 | 勾选 | 把本批成功/跳过的 PDF 按列表顺序合并为一个合集（1 个源文件 = 1 个一级书签） |
| 合集文件名 | `合并合集` | 自动补 `.pdf`；与批内单份同名时自动加 `_2` |
| 保留源标题书签 | 不勾选 | 默认单份 PDF 一律 0 书签；勾选后保留 Word 自动生成的标题书签（见[书签与合集规则](#书签与合集规则)） |

### 列表操作与快捷键

- **移除选中** / 按 `Delete`：移除列表中选中的行。
- **清空**：清空列表（转换进行中禁用列表操作）。
- **开始转换**：`Ctrl+Enter`。
- 转换进行中禁用“添加/移除/清空/选项/开始”，**取消**可用。

## 命令行（CLI）

### 用法

```text
批量格式转换器-命令行.exe [输入 ...] [选项]
python -m converter.cli [输入 ...] [选项]          # 源码方式
python app.py [输入 ...] [选项]                    # 源码方式（带参数即 CLI）
```

- 输入可以是文件或文件夹，可多个；**处理顺序 = 输入顺序**（合并合集的书签顺序也按它）。
- 文件夹按“文件名自然排序”展开；位置参数在前，`-i/--input` 追加的在后。
- 显式给出的文件不存在 / 扩展名不支持 / 被 `--formats` 排除时，会作为失败项记录并让退出码为 1（不会静默吞掉）。

### 参数表

| 参数 | 说明 |
| --- | --- |
| `inputs`（位置参数，可多个） | 待转换的文件或文件夹；顺序即合并顺序 |
| `-i, --input 路径` | 追加待转换的文件或文件夹（可重复）；位置参数在前，追加的在后 |
| `-o, --output, --output-dir 目录` | 输出目录；默认输出到每个源文件所在目录下的 `PDF` 子文件夹 |
| `-r, --recursive` | 扫描文件夹时递归子文件夹 |
| `--overwrite` | 覆盖已存在的 PDF（含合集）；默认跳过 |
| `--merge / --no-merge` | 是否把本批 PDF 合并为带书签的合集（CLI 默认不合并；`--no-merge` 显式关闭） |
| `--merge-name 名称` | 合集文件名，默认 `合并合集`，自动补 `.pdf` |
| `--keep-bookmarks` | 保留单份 PDF 的源标题书签（默认关闭 → 单份 0 书签；不影响合集书签） |
| `--formats 格式` | 仅处理指定格式，如 `docx,png`、`word,image`；别名：`word/doc/docx/rtf/excel/xls/xlsx/ppt/pptx/image/img/图片/all`；也接受扩展名（`docm` 等） |
| `--report 路径` | 报告保存位置（文件路径，或已存在目录/以斜杠结尾的目录）；默认自动存到输出目录 |
| `--no-report` | 不生成转换报告 |
| `--plan` | 只扫描并显示“源 → 目标”计划与跳过状态，不实际转换、不写报告 |
| `-q, --quiet` | 仅输出错误/警告与最终汇总 |
| `--engines` | 检测并显示本机可用引擎（Word/Excel/PowerPoint/LibreOffice/Pillow/PyMuPDF）后退出 |
| `--version` / `-h, --help` | 版本号 / 帮助 |

### 示例

> 示例以源码构建产物名 `批量格式转换器-命令行.exe` 书写；从 Release 下载的 CLI 文件名为 `BatchConverter-v1.0.0-CLI.exe`，按实际文件名替换即可（下同）。

```powershell
# 1) 整个文件夹转成单份 PDF：默认输出到 各源文件目录\PDF，并合并合集、生成报告
.\批量格式转换器-命令行.exe "D:\资料\课程讲义" --merge --merge-name "00-课程讲义合集"

# 2) 指定输出目录，覆盖旧文件，递归子文件夹，只看计划
.\批量格式转换器-命令行.exe "D:\资料" -o "D:\输出\PDF" -r --overwrite --plan

# 3) 按指定顺序转换并合并（合并顺序 = 你传入的顺序）
.\批量格式转换器-命令行.exe "D:\资料\A卷-参考答案.docx" "D:\资料\A卷-空白卷.docx" `
  "D:\资料\B卷-参考答案.docx" "D:\资料\B卷-空白卷.docx" -o "D:\输出" --merge

# 4) 用 -i 追加输入、只转 docx 与 png、不合并、不写报告
.\批量格式转换器-命令行.exe -i "D:\a.docx" -i "D:\b.png" -i "D:\c.xlsx" --formats docx,png --no-merge --no-report

# 5) 查看引擎 / 保留源标题书签
.批量格式转换器-命令行.exe --engines
.\批量格式转换器-命令行.exe "D:\资料\B卷-空白卷.docx" -o "D:\输出\B" --keep-bookmarks
```

### 退出码

| 退出码 | 含义 |
| --- | --- |
| `0` | 全部成功（含全部/部分跳过，且合集、报告均正常） |
| `1` | 有文件失败（损坏/不支持/路径不存在/Office 转换失败等），或合集生成失败、报告写入失败 |
| `2` | 没有可处理的输入（未提供输入、`--formats` 无法识别、输出目录无法创建等致命错误） |
| `130` | 用户中断（Ctrl+C 或取消） |

## 支持格式与转换方式

| 类别 | 扩展名 | 转换方式 | 说明 |
| --- | --- | --- | --- |
| Word 文档 | `.doc` `.docx` `.docm` `.dot` `.dotx` `.rtf` | 本机 Microsoft Word（COM，隐藏运行） | `ExportAsFixedFormat` 导出 PDF；只读打开，不修改源文件 |
| Excel 表格 | `.xls` `.xlsx` `.xlsm` | 本机 Microsoft Excel（COM，隐藏运行） | 按工作表打印设置导出；页数由打印区域/分页决定 |
| PowerPoint 演示 | `.ppt` `.pptx` `.pptm` | 本机 Microsoft PowerPoint（COM，隐藏运行） | `SaveAs(ppSaveAsPDF)` 导出；每张幻灯片通常 1 页 |
| 图片 | `.png` `.jpg` `.jpeg` `.bmp` `.tif` `.tiff` `.webp` `.gif` | Pillow 排版（无需 Office） | A4 150dpi；自动纵横；白边 36px；等比缩放居中、不裁剪；白底；处理 EXIF 方向、透明通道铺白、CMYK→RGB；**多页 TIFF 每帧一页；GIF/WebP 取第一帧** |
| 合集合并 | 由本批 PDF 生成 | PyMuPDF（无需 Office） | 1 个源文件 = 1 个一级书签；不重新压缩/重排页面 |
| PDF 输入 / OCR | — | 不支持 | 只做“转成 PDF + 合并”，不处理 PDF 输入、不做扫描件 OCR |

### 转换前结构预检

调用 Office 前先校验文件魔数与容器结构，不合格直接报清晰错误：

- 空文件（0 字节）→ `文件为空（0 字节），无法转换。`
- `.docx/.docm/.dotx` 必须是 ZIP 且含 `word/document.xml`；`.xlsx/.xlsm` 需含 `xl/workbook.xml`；`.pptx/.pptm` 需含 `ppt/presentation.xml`；
- `.doc/.xls/.ppt` 允许 OLE 复合文档（`D0CF11E0…`），也兼容“实为 docx/xlsx/pptx 但扩展名是旧格式”的文件；
- `.rtf` 需以 `{\rtf` 开头；
- 不符合时报：`无法转换：文件不是有效的 Word 文档（可能已损坏、被加密，或扩展名与实际格式不符）。`（Excel/PowerPoint 同理）。

> 预检抓不住“结构合法但打开密码加密”的文档——这类会在 COM 打开阶段失败并报错（可能弹密码框），请先用 Office 解除密码保护再转换。Word 的“只读推荐/限制编辑”一般不影响导出。

## 输出、重名、跳过与覆盖

- **输出位置**：未指定输出目录时，每个源文件输出到 `源文件所在目录\PDF\源文件名.pdf`；指定输出目录（GUI 勾选 / CLI `-o`）时全部输出到该目录（自动创建）。合集与单份输出同目录。
- **文件名**：`源文件 stem + .pdf`（保留中文、空格、全角括号等原始字符）。
- **原子写入**：单份先写 `_~tmp_*.pdf`、合集先写 `_~merge_tmp_*.pdf` 再替换；失败/取消时清理临时文件，不会留下半个 PDF。
- **同批重名**：输出依次为 `名称.pdf`、`名称_2.pdf`、`名称_3.pdf`…（按输入顺序）。
- **已存在（默认跳过）**：目标已存在且未开启覆盖时，先校验旧 PDF 是否有效——有效则**跳过**（状态“已跳过”，不算失败）；不是有效 PDF 则**失败**并提示勾选覆盖或删除后重试。跳过/覆盖是整批选项。
- **合集**：只合并“已完成/已跳过且 PDF 存在”的文件；失败项不参与；取消时不合并；没有任何可合并 PDF 时不算生成合集。合集名与批内单份同名时自动加 `_2`。合并只拷贝页面内容与书签，不重新压缩/重排页面（尺寸、文本、图片与单份一致）。
- **合集元数据**：title=合集名，subject=`批量格式转换合集`，creator/author=`批量格式转换器`，producer=`PyMuPDF`。

## 书签与合集规则

- **单份 PDF：默认 0 书签。** 无论源文档自带什么标题书签，导出后都会用 PyMuPDF 清除（`set_toc([])`），保证单份 PDF 干净、无杂项导航。
- **`--keep-bookmarks`（GUI“保留源标题书签”）：保留源文档自动生成的标题书签。** Word 的书签是 Word 按“标题样式”自动生成的，**标题是文档内的标题段落文本，不是文件名**。
- **合集：1 个源文件 = 1 条一级书签**，与单份是否保留源书签无关（合集书签总是重新生成，不继承单份书签）；**书签标题 = 该源文件输出 PDF 的文件名（stem）**；起始页 = 该文件在合集里的第一页；重名自动加 ` (2)` 兜底。
- 本工具**不按语义重命名书签**（不会自动写成“A卷｜参考答案”之类）；需要语义标题可在合并后用 PDF 工具改，或改源文件名。
- **合集顺序 = 输入顺序**：显式传入的文件保持你给的顺序；文件夹扫描按**文件名自然排序**（数字按数值比较：`2` 在 `10` 前）。工具**不会**按年份/A-B 卷/“答案在空白卷前”做语义排序。需要特定顺序时，请显式按序传入文件（或改文件名让自然序符合预期）。位置参数在前，`-i/--input` 追加的在后。

## 转换报告

- **触发**：GUI 每次转换都会生成；CLI 默认生成，`--no-report` 关闭，`--report 路径` 指定位置（文件路径；若是已存在目录或以斜杠结尾，则在该目录生成带时间戳的文件名）。
- **默认位置与命名**：输出目录下 `转换报告_YYYYMMDD_HHMMSS.txt`（重名自动 `_2`、`_3`）；若未指定输出目录且无任何输出（如输入全不存在），写到当前工作目录。
- **内容**：程序版本与时间、选项、逐文件结果（源/输出/页数/大小/耗时/状态/失败原因/跳过原因）、合集结果（页数、书签数、耗时）、书签明细、汇总（成功/跳过/失败/总耗时）、失败明细。
- 编码 UTF-8（带 BOM，记事本/Excel 可直接打开）。

## 从源码构建 exe

```powershell
python -m pip install -r requirements-dev.txt
python build_exe.py                  # 打包两个 exe + 部署到 release\
python build_exe.py --skip-build     # 只部署已有 dist 产物（不重新打包）
python build_exe.py --deploy D:\out  # 部署到指定目录
```

- 打包使用 PyInstaller 单文件模式（`--onefile`），GUI 版 `--windowed`、命令行版 `--console`，内嵌 `assets`（图标/logo）、Tk/Tcl、Pillow、PyMuPDF、pywin32 等。
- 脚本会在项目根目录生成 `dist\`（两个 exe）和 `release\`（两个 exe + README + LICENSE + 启动/安装脚本 + requirements + 源码 zip；`release\` 已 `.gitignore`）。
- 产物约 148 MB/个属正常（内嵌 Python 运行时与依赖）；冷启动约 3–6 秒。
- 若在受限环境构建/运行：打包需能写 `build\`、`dist\` 与临时目录；运行时 `%TEMP%` 不可写请用 `启动.bat`（会自动使用 `runtime-temp`；从 Release 下载时对应 `start-gui.bat`）。

## 测试

```powershell
python -m pip install -r requirements-dev.txt
python tests/test_samples.py
```

- 自造全格式样例并执行 85 项断言（约 55 秒；本机实测 85/85 通过）。覆盖：`docx`/`doc`/`rtf`/`xlsx`/`xls`/`pptx`/`ppt`/常见图片/多页 TIFF、中文+空格+全角括号路径、递归子文件夹、`--merge` 书签与起始页、`--formats`、`--plan`、`--report`/`--no-report`、`--quiet`、`--engines`、退出码 0/1/2、跳过/覆盖、同批重名、损坏/伪装/空文件、不支持格式、缺失路径、源文件未被修改等。
- 测试产物只写到项目根目录下的 `test-output/samples`（已 `.gitignore`），不会改动你的源文件。
- 测试需要本机 Microsoft Office（生成旧格式样例与转换均用到 Word/Excel/PowerPoint）；仅做图片/合并相关冒烟不需要 Office。
- 仓库**未包含**依赖私有真实考题的 `test_real14.py` 对照测试（那是一次性交付验收脚本，依赖特定考题文件与参考 PDF，不在公开仓库）。

## 项目结构

```text
Format-conversion-Word---PDF-/
├─ app.py                 # 统一入口：无参数→GUI；带参数→CLI；--gui / --smoke-* 强制 GUI
├─ cli_entry.py           # 命令行版 exe 的入口
├─ build_exe.py           # PyInstaller 打包 + 部署到 release\
├─ make_icon.py           # 生成 assets 图标（icon.ico / logo_*.png）
├─ requirements.txt       # 运行依赖（源码运行需要）
├─ requirements-dev.txt   # 测试与打包依赖
├─ 启动.bat               # 同目录有 exe 则启动 exe（自备 runtime-temp 临时目录），否则用源码方式启动；Release 资产名为 start-gui.bat
├─ 安装依赖.bat           # pip 安装 requirements.txt（源码方式）；Release 资产名为 install-deps.bat
├─ LICENSE                # MIT
├─ assets/                # icon.ico、logo_64/128/256.png
├─ docs/images/           # README 截图
├─ converter/
│  ├─ __init__.py         # 版本与名称
│  ├─ __main__.py         # python -m converter → GUI
│  ├─ core.py             # 核心引擎：扫描、预检、Office COM、图片、合并、报告、事件回调
│  ├─ cli.py              # 命令行解析与输出（退出码）
│  ├─ widgets.py          # 自绘控件（圆角按钮、复选框、胶囊、圆角矩形）
│  └─ gui.py              # tkinter 图形界面（DPI 感知、后台线程、队列轮询）
└─ tests/
   ├─ _common.py          # 测试公共工具（CLI 子进程、PDF 信息、sha256、断言记录）
   └─ test_samples.py     # 自造全格式样例测试
```

## 运行环境

- **操作系统**：Windows 10 / 11（x64）。依赖 COM（`pywin32`）、注册表（`winreg`）、`os.startfile`，不支持 macOS / Linux。
- **Microsoft Office**：Word / Excel / PowerPoint 需分别安装并激活。缺哪个，对应类别格式就转换失败并给出“未检测到 Microsoft X…”提示；图片与合并不依赖 Office。
- **LibreOffice（可选回退）**：程序会检测 `soffice`（PATH、`Program Files\LibreOffice\program` 等），检测到后对 Office 格式可在 MS Office 不可用时尝试 `soffice --headless --convert-to pdf` 回退。**本机未安装 LibreOffice，回退路径未实测**；有 Office 时优先用 MS Office。
- **源码运行**：Python 3.10+（开发/实测 3.11.9）；`pip install -r requirements.txt` 安装 `pywin32>=306`、`Pillow>=10.0`、`PyMuPDF>=1.24`（实测 pywin32 312、Pillow 12.3.0、PyMuPDF 2.2）。
- **exe 运行**：不需要 Python 与上述包。
- 不需要联网；不上传任何文件；所有处理在本机完成。

## 已知限制

- 仅支持 Windows + Microsoft Office（或未实测的 LibreOffice 回退）；**不支持 WPS**、不支持 macOS/Linux。
- 不做 PDF 输入、不做 OCR、不转 Word/图片格式之间的互转——只做“转成 PDF + 合并”。
- Office 文档的页数、分页、字体替换由本机 Office 渲染决定；不同 Office 版本/字体环境结果可能有差异。
- 单份 PDF 默认 0 书签；合集书签标题为输出文件名（stem），不按语义重命名。
- 合集顺序 = 输入顺序（文件夹为自然序），不做语义排序。
- 图片固定 A4 150dpi 排版、白边 36px、等比居中不裁剪；GIF/WebP 只取第一帧；多页 TIFF 每帧一页。
- 加密/受密码保护的文档会在 Office 打开阶段失败（可能弹密码框）；请先解除保护。
- 取消在当前文件转换完成后生效；转换按文件串行执行（依赖 Office COM），大文件批次耗时较长。
- 不递归处理文件夹时只看当前层；同名源文件输出自动加 `_2`/`_3`。
- exe 体积较大（约 148 MB/个）且冷启动 3–6 秒；部分杀毒软件可能误报。
- 受限环境（`%TEMP%` 不可写）直接运行 exe 会失败，需用 `启动.bat`（Release 中的 `start-gui.bat`）或手动设置 `TEMP/TMP`。
- 不提供自动更新、不联网查重、不保留转换历史，仅生成每次的报告文件。

## 排障（FAQ）

**Q：双击 exe 报 `[PYI-xxxx:ERROR] Could not create temporary directory!` 并退出？**
A：`%TEMP%` 不可写（沙箱/受控账户）。把 Release 里的 `start-gui.bat` 与 GUI exe 放到同一目录后双击它（自动用同目录 `runtime-temp` 作为临时目录；脚本识别 `BatchConverter-v1.0.0-GUI.exe` 与改名后的 `批量格式转换器.exe`），或手动把 `TEMP`/`TMP` 设到可写目录；仍不行则改用源码方式运行。

**Q：没有装 Office / 只装了 WPS，能用吗？**
A：Word/Excel/PPT 转换需要本机 Microsoft Office；WPS 未适配。只转图片和合并 PDF 不需要 Office。没有 Office 时也可以用 `--formats image` 只处理图片。

**Q：为什么我转换出来的单份 PDF 没有书签？**
A：设计如此：单份默认清除源标题书签，保证干净；勾选“保留源标题书签”或加 `--keep-bookmarks` 可保留 Word 按标题样式生成的书签。合集书签总是每个输出 PDF 一条一级书签。

**Q：合集顺序和我预期不一样？**
A：工具按**输入顺序**合并；文件夹扫描为文件名自然序（数字按数值比较）。需要特定顺序时显式按序传入文件，或重命名源文件让自然序符合预期。

**Q：转换后源目录多了一个 `PDF` 文件夹？**
A：未指定输出目录时默认输出到每个源文件所在目录下的 `PDF` 子文件夹（GUI 默认行为，CLI 不加 `-o` 时相同）。想输出到别处请勾选“输出到指定目录”或加 `-o`。

**Q：为什么已存在的 PDF 没被更新？**
A：默认跳过已存在的有效 PDF（即使源文件更新了）。需要重转请勾选“覆盖已存在的 PDF”或加 `--overwrite`，或先删除旧 PDF。

**Q：转换到某个文件失败，其他文件还会继续吗？**
A：会继续；失败项不参与合集，其余按顺序合并，退出码为 1，报告里记录失败原因。

**Q：exe 太大 / 启动慢 / 杀软报毒？**
A：单文件 exe 内嵌 Python 运行时与依赖，约 148 MB、冷启动 3–6 秒属正常。可改用源码方式运行，或自行 `python build_exe.py` 重新打包；杀软误报请加入信任。

## 许可证

[MIT](LICENSE) © 2026 xing

---

**版本**：v1.0.0 · 2026-12-18 · 问题与建议请提 [Issue](https://github.com/chenmo123321/Format-conversion-Word---PDF-/issues)。

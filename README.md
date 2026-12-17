# PDF 转换工具（C# / WinForms）

> 一个面向 Windows 的桌面文档转换工具：支持常见的「转为 PDF」「由 PDF 转换」「PPT/PPTX 转换」与 PDF 页面处理功能，可批量转换，发布为单文件 exe，无需安装 .NET 运行库。

## 快速开始

直接运行：

```
publish\PdfConverter.exe
```

- 平台：Windows 10/11 x64
- 依赖：无（.NET 8 已打包进 exe，PDFium 等原生库随 exe 自动释放）
- 体积：约 76 MB（单文件）

## 功能清单

### 转为 PDF

| 功能 | 说明 |
|---|---|
| 图片 → PDF | 支持 PNG/JPG/JPEG/BMP/GIF/TIF/TIFF/WEBP；多张图片按列表顺序合并为一个 PDF，自动适配横竖版 |
| Word → PDF | 支持 `.docx`：保留标题、段落、粗体/斜体、字号、对齐、列表标记、表格与基础版式；`.doc` 旧格式会提示先另存为 `.docx` |
| 文本 / Markdown → PDF | 支持 `.txt`、`.md`/`.markdown`；Markdown 支持标题、列表、引用、代码块、分隔线、链接与行内强调标记 |
| HTML → PDF | 优先调用本机 Microsoft Edge 无头模式打印；未找到 Edge 或打印失败时自动回退为纯文本排版 |
| PPT → PDF | 支持 `.pptx`：内置渲染标题、正文、项目符号、图片、表格、矩形/圆角矩形/椭圆/线条、纯色/渐变/图片背景；`.ppt` 旧格式会提示先另存为 `.pptx` |

### 由 PDF 转换

| 功能 | 说明 |
|---|---|
| PDF → 图片 | 输出 PNG 或 JPG，可选页码范围与 DPI（72–600），每页一张 |
| PDF → Word | 输出 `.docx`：按文字行重建段落、标题（按字号）与粗体；无文字层的页面自动以整页图片插入并给出提示 |
| PDF → 文本 | 输出 UTF-8 `.txt` |
| PDF → Excel | 输出 `.xlsx`：每行文字对应一行，按文字横向间隙拆分列 |
| PDF → PPT | 输出 `.pptx`：每页渲染为一张整页幻灯片图片 |
| PDF → HTML | 输出按页分区的文字版 HTML |

### PPT / PPTX 转换

| 功能 | 说明 |
|---|---|
| PPT → 图片 | 按页码范围与 DPI 将每张幻灯片渲染为 PNG 或 JPG 图片（支持 `.pptx`） |
| PPT → Word | 提取每页幻灯片文字、表格与备注生成 `.docx`；无文字内容的幻灯片自动以渲染图片插入并给出提示 |
| PPT → 文本 | 提取幻灯片文字（含项目符号）、表格（单元格以制表符分隔）与备注为 UTF-8 文本 |
| PPT → HTML | 把每页幻灯片渲染为图片并内嵌 base64 到单个 HTML 文件，便于浏览与分享 |

> 说明：`.ppt` 旧格式（二进制）暂不支持，程序会给出明确提示，请先用 PowerPoint 或 WPS 另存为 `.pptx`。

### PDF 工具

| 功能 | 说明 |
|---|---|
| 合并 PDF | 按列表顺序合并多个 PDF（至少 2 个），可自定义输出文件名 |
| 拆分 PDF | 按每 N 页拆分为多个 PDF；N=1 时每页单独成文件 |
| 提取页面 | 按页码范围（如 `1-3,5`）提取页面生成新 PDF |

### 通用能力

- 左侧功能导航 + 右侧文件列表、动态选项区、输出目录、进度条与日志。
- 支持多选添加文件、拖拽文件到窗口、批量逐个处理，出错的文件单独报告原因并继续处理其余文件。
- 支持取消正在进行的转换。
- 输出文件不会覆盖已有文件：同名时自动追加 ` (1)`、` (2)` 等后缀。
- 输出目录默认为 `文档\PDF转换输出`，转换完成后可一键打开输出目录。

## 界面使用步骤

1. 在左侧选择功能（如「PPT → 图片」）。
2. 点击「添加文件」或将文件拖入窗口；列表会按当前功能过滤扩展名。
3. 按需设置选项：页码范围（`1-3,5`，留空为全部）、DPI、图片格式、拆分页数、合并输出文件名。
4. 选择输出目录，点击「开始转换」。
5. 查看日志与结果提示；成功后点击「打开输出目录」。

## 命令行用法

同一份 exe 也支持 `--cli` 模式，便于脚本批处理：

```
PdfConverter.exe --cli <操作名> <输入文件...> --out <输出目录> [选项]
```

操作名：`ImagesToPdf`、`WordToPdf`、`TextToPdf`、`HtmlToPdf`、`PptToPdf`、`PdfToImages`、`PdfToWord`、`PdfToText`、`PdfToExcel`、`PdfToPpt`、`PdfToHtml`、`PptToImages`、`PptToWord`、`PptToText`、`PptToHtml`、`MergePdf`、`SplitPdf`、`ExtractPages`

选项：`--range 1-3,5`、`--dpi 150`、`--jpg`、`--split 2`、`--name 合并结果.pdf`

示例：

```
PdfConverter.exe --cli PptToPdf 汇报.pptx --out D:\output
PdfConverter.exe --cli PptToImages 汇报.pptx --out D:\output --range 1-3 --dpi 150 --jpg
PdfConverter.exe --cli PptToWord 汇报.pptx --out D:\output
PdfConverter.exe --cli PdfToImages 手册.pdf --out D:\output --range 1-3 --dpi 150 --jpg
PdfConverter.exe --cli TextToPdf 说明.txt 说明.md --out D:\output
PdfConverter.exe --cli MergePdf a.pdf b.pdf c.pdf --out D:\output --name 合集.pdf
```

退出码：全部成功返回 0，存在失败返回 1，参数错误返回 2。

## 已知限制

- **PPTX 渲染范围**：内置渲染引擎（不依赖 PowerPoint/Office）支持文字、项目符号、颜色、字号/粗体/斜体、文本框对齐与垂直锚点、图片、表格（含合并列）、矩形/圆角矩形（按矩形绘制）/椭圆/直线、纯色/渐变近似/图片背景、组合形状位置变换、备注文字。**不支持**：动画与切换、图表与 SmartArt、3D/艺术字、竖排文字、媒体、页眉页脚/日期占位符、主题复杂样式（母版占位符仅用于补全缺失的位置尺寸，母版/版式的装饰图形不绘制）。复杂真实演示文稿的还原度有限，建议对重要文件核对渲染结果。
- **`.ppt` 旧格式**：不支持，请另存为 `.pptx`。
- **PPT → 图片/HTML/Word 中的纯图片页**：PPT → 图片/HTML 与 PDF 一样按渲染结果输出；PPT → Word 中不含文字/表格的幻灯片以整页图片插入并提示。
- **PPT → 文本**：表格单元格以制表符分隔，备注以「备注：」开头追加；自动编号项目符号统一显示为 `•`。
- **扫描版 PDF**：没有文字层的 PDF（扫描图片）在 PDF→文本/Word/Excel/HTML 时无法提取文字，会给出提示；本工具不含 OCR。PDF→Word 会把无文字层的页面以整页图片插入。
- **PDF → Word**：属于文字与基础结构重建（段落、标题、粗体、字号），不保证像素级版式还原；不重建表格结构。
- **Word → PDF**：不包含本机 Word/LibreOffice，使用内置排版引擎，保留标题、段落、粗体/斜体、字号、对齐、列表标记与表格；Word 文档中的图片不还原，复杂版式（分栏、文本框、艺术字等）会简化为顺序段落。
- **HTML → PDF**：依赖本机 Edge 无头打印。当前开发机上 Edge 无头模式退出码为 0 但未产出文件（疑似受本机环境限制），因此实际验证走的是纯文本回退路径；在 Edge 可正常无头打印的机器上会优先使用 Edge 保留样式。
- **PDF → Excel**：基于文字行与横向间隙分列（间隙超过约 0.8 个字号视为新列），合并单元格、跨行复杂表格可能不准确。
- **PDF → PPT**：输出为整页图片幻灯片，幻灯片文字不可编辑。
- **加密文件**：不支持打开需要密码的 PDF。
- **旧版 `.doc`**：不支持，请先用 Word 另存为 `.docx`。
- **文本编码**：文本文件按 UTF-8 读取，非 UTF-8 编码（如旧 GBK 文本）建议先转换为 UTF-8。

## 从源码构建

需要 .NET 8 SDK。本机已将 SDK 安装到 `%USERPROFILE%\.dotnet`（`dotnet --version` 为 `8.0.428`）。

```
set PATH=%USERPROFILE%\.dotnet;%PATH%
dotnet build src\PdfConverter\PdfConverter.csproj -c Release
dotnet run --project tests\PdfConverter.SelfTest\PdfConverter.SelfTest.csproj -c Release
dotnet publish src\PdfConverter\PdfConverter.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -o publish
```

## 项目结构

```
C:\pdf转换
├─ README.md
├─ publish\
│  └─ PdfConverter.exe             发布产物（单文件、自包含）
├─ src\PdfConverter\
│  ├─ PdfConverter.csproj
│  ├─ Program.cs                   入口（GUI / --cli 分派）
│  ├─ CliRunner.cs                 命令行模式
│  ├─ MainForm.cs                  WinForms 界面
│  ├─ Models.cs                    操作目录、页码解析、输出命名等
│  └─ Services\
│     ├─ ConversionDispatcher.cs   批量调度、校验、进度与错误收集
│     ├─ PdfRenderService.cs       PDF → 图片（PDFtoImage / PDFium）
│     ├─ PdfTextService.cs         PDF 文字提取 → TXT / Word / Excel / HTML（PdfPig + OpenXML）
│     ├─ PdfToPptService.cs        PDF → PPTX（OpenXML）
│     ├─ PdfToolsService.cs        合并 / 拆分 / 提取页面（PDFsharp）
│     ├─ PdfCreateService.cs       图片 / 文本 / Markdown / Word / HTML → PDF（PDFsharp 排版引擎）
│     ├─ PptxModel.cs              PPTX 幻灯片模型
│     ├─ PptxReader.cs             PPTX 解析（文字/图片/表格/形状/背景/备注）
│     ├─ PptxRenderService.cs      PPTX 内置渲染为 PDF（PDFsharp）
│     └─ PptxService.cs            PPT/PPTX → PDF / 图片 / Word / 文本 / HTML
└─ tests\PdfConverter.SelfTest\
   ├─ Program.cs                   端到端自测（生成样例并验证全部功能）
   └─ PptxTestHelper.cs            生成 PPTX 测试样例
```

## 验证记录

- 端到端自测：`dotnet run --project tests\PdfConverter.SelfTest\PdfConverter.SelfTest.csproj -c Debug` → **通过 78 项，失败 0 项**。覆盖 18 种操作（含 PPTX → PDF/图片/Word/文本/HTML）、页码解析边界、输出不覆盖、取消、无效扩展名、缺失文件、扫描版页面提示、Excel 分列与无重复词、PPTX 幻灯片数/页码范围/表格与备注提取/纯图片页、PPTX 转 Word 的 OpenXML 校验、PDF/PPTX 的 OpenXML 校验、旧版 `.doc`/`.ppt` 错误提示。
- 发布产物验证：使用 `publish\PdfConverter.exe --cli` 实际执行 `PptToPdf`、`PptToImages`（页码 1-2、96 DPI）、`PptToWord`、`PptToText`、`PptToHtml` 均返回退出码 0 且输出有效；`.ppt` 返回退出码 1 并给出明确提示。此前已验证的 PDF/Word/文本/图片等命令行转换路径保持不变。
- 界面冒烟：启动 `PdfConverter.exe`，主窗口标题「PDF 转换工具」正常显示，截图确认功能列表包含全部 18 项（含 PPT → PDF / 图片 / Word / 文本 / HTML）。
- 人工目检：PPTX 渲染图片中标题、项目符号、图片、背景色、形状色块、表格与图片页显示正常；PDF 中文字体渲染清晰、无缺字；Word→PDF 的标题、粗体与表格边框渲染正常。

## 第三方库与许可证

| 库 | 版本 | 许可证 | 用途 |
|---|---|---|---|
| PDFtoImage | 5.4.0 | MIT | PDF 渲染为位图 |
| bblanchon.PDFium.Win32 | 152.0.7961 | Apache-2.0 | PDFium 原生渲染引擎 |
| SkiaSharp | 4.150.1 | MIT | 图像编解码与缩放 |
| PdfPig | 0.1.16 | Apache-2.0 | PDF 文字与坐标提取 |
| PDFsharp-GDI | 6.2.4 | MIT | 生成/合并/拆分 PDF 与文字排版（注意：PDFsharp 6.5+ 已改为 AGPL，这里固定使用 MIT 的 6.2.4） |
| DocumentFormat.OpenXml | 3.5.1 | MIT | 读写 docx / xlsx / pptx，解析 PPTX |

## 未验证与清理

- 未使用 Microsoft PowerPoint / WPS 实机打开输出或输入真实复杂演示文稿验证 PPTX 渲染（自测使用程序生成的样例 `.pptx`，覆盖标题、正文、项目符号、图片、表格、形状、背景与备注；复杂版式、图表、SmartArt、动画等未覆盖）。
- 未在装有 Microsoft Word / LibreOffice 的环境验证高保真 Word→PDF（程序不依赖它们）。
- 未在 Edge 可正常无头打印的环境验证高保真 HTML→PDF（本机验证为回退路径）。
- 未用 Microsoft PowerPoint / Excel / Word 实机打开输出文件（已通过 OpenXML SDK 重新解析与 OpenXML 校验）。
- 清理/回滚：删除本项目新增的 `src`、`tests`、`publish`、`README.md` 即可；本机额外安装了 .NET 8 SDK 到 `%USERPROFILE%\.dotnet`，不需要时可删除该目录。

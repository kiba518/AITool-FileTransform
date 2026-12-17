# PDF 转换工具（C# / WinForms）

> 一个面向 Windows 的桌面文档转换工具：支持常见的「转为 PDF」「由 PDF 转换」「PPT/PPTX 转换」与 PDF 页面处理功能，可批量转换，发布为单文件 exe，无需安装 .NET 运行库。

## 快速开始

直接运行：

```
publish\PdfConverter.exe
```

- 平台：Windows 10/11 x64
- 依赖：无（.NET 8 已打包进 exe，PDFium 等原生库随 exe 自动释放）
- 体积：约 76.6 MB（单文件）
- 高保真 HTML→PDF 使用系统自带的 WebView2 运行时（Windows 10/11 通常已预装）；若缺失会自动回退到 Edge 无头打印或纯文本排版。

## 功能清单

### 转为 PDF

| 功能 | 说明 |
|---|---|
| 图片 → PDF | 支持 PNG/JPG/JPEG/BMP/GIF/TIF/TIFF/WEBP；多张图片按列表顺序合并为一个 PDF，自动适配横竖版；JPEG 原图直嵌避免二次压缩；多帧 TIFF / GIF 逐帧转为多页 |
| Word → PDF | 支持 `.docx`：保留标题、段落、富文本样式（粗体/斜体/字号/字体/文字颜色）、对齐方式、列表（项目符号与自动编号，解析 `numbering.xml`）、内嵌图片、表格（列宽、单元格底色、跨列）、分页符；`.doc` 旧格式会提示先另存为 `.docx` |
| 文本 / Markdown → PDF | 支持 `.txt`、`.md`/`.markdown`；Markdown 支持标题、列表、引用、代码块、分隔线，以及行内 `**粗体**`、`*斜体*`、`` `代码` ``、链接（蓝色显示）与管道表格 |
| HTML → PDF | 优先通过本机 WebView2 运行时渲染并打印（保留颜色、CSS 布局、图片、表格等完整样式）；WebView2 不可用时回退 Edge 无头模式，再不可用则回退纯文本排版 |
| PPT → PDF | 支持 `.pptx`：内置渲染引擎，见下方「PPTX 渲染能力」；`.ppt` 旧格式会提示先另存为 `.pptx` |

### PPT / PPTX 渲染能力

PPT → PDF / 图片 / HTML 共享同一套内置渲染引擎（不依赖 PowerPoint/Office）：

- **颜色与主题**：主题配色方案（dk/lt/accent/hlink）、`clrMap` 映射、颜色修饰（`lumMod`/`lumOff`/`satMod`/`tint`/`shade`）、`p:style` 样式引用（`fillRef`/`lnRef`/`fontRef` 与主题样式列表）、主题字体（`+mj-lt`/`+mn-lt` 等）。
- **版式与母版**：幻灯片占位符按 idx → 类型 → 标题/正文类别逐级匹配版式与母版占位符，无 `xfrm` 时继承位置/尺寸，未显式指定时继承版式占位符的填充（如红底标题栏）；绘制母版与版式中的非占位符装饰图形，并遵循 `showMasterSp` 控制是否显示母版图形；支持纯色/渐变/图片背景及 `bgRef` 背景样式引用。
- **文字排版**：多 run 富文本（同一段落内混合颜色/粗细/斜体/字号/字体）、段落对齐、垂直锚点、内边距、缩进（`marL`/`indent`）、项目符号（使用符号字体渲染，避免缺字方框）与自动编号、段前段后间距与行距、自动缩放（`normAutofit fontScale`）、母版文本样式/版式/形状 `lstStyle` 层级继承；支持 `+mj-lt`/`+mn-lt` 主题字体与 `a:sym` 符号字体解析；字体支持楷体/仿宋/等线/黑体/微软雅黑（TTC 字体不可用时回退可用中文字体）。
- **图形与图片**：图片裁剪（`srcRect`）、翻转、旋转、形状内图片填充；矩形、圆角矩形（`adj` 半径）、椭圆、直线/连接线，以及三角形、菱形、平行四边形、梯形、五边形、六边形、八边形、箭头、V 形、星形、加号等预设多边形（其余未覆盖的预设按矩形近似）；表格内置样式近似（表头强调色、斑马纹、单元格文字样式/对齐/跨列）；组合形状坐标变换。

### 由 PDF 转换

| 功能 | 说明 |
|---|---|
| PDF → 图片 | 输出 PNG 或 JPG，可选页码范围与 DPI（72–600），每页一张（PDFium 渲染，视觉保真） |
| PDF → Word | 输出 `.docx`：保留文字颜色、字号、粗体、标题层级与居中/右对齐；连续且列位置对齐的文本行重建为 Word 表格；无文字层的页面自动以整页图片插入并给出提示 |
| PDF → 文本 | 输出 UTF-8 `.txt` |
| PDF → Excel | 输出 `.xlsx`：每行文字对应一行，按横向间隙拆分为单元格，并按全文单元格起点聚类对齐到同一列，适合清单与简单表格 |
| PDF → PPT | 输出 `.pptx`：每页渲染为一张整页幻灯片图片 |
| PDF → HTML | 输出单文件 HTML：每页渲染为 144 DPI 图片并内嵌 base64，保留版式与颜色，可直接浏览分享（需要文字请用 PDF→文本） |

### PPT / PPTX 转换

| 功能 | 说明 |
|---|---|
| PPT → 图片 | 按页码范围与 DPI 将每张幻灯片渲染为 PNG 或 JPG 图片（支持 `.pptx`） |
| PPT → Word | 提取每页幻灯片文字、表格与备注生成 `.docx`，并保留正文页中的图片形状；无文字内容的幻灯片自动以渲染图片插入并给出提示 |
| PPT → 文本 | 提取幻灯片文字（含项目符号与自动编号）、表格（单元格以制表符分隔）与备注为 UTF-8 文本 |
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
PdfConverter.exe --cli HtmlToPdf 页面.html --out D:\output
PdfConverter.exe --cli PdfToImages 手册.pdf --out D:\output --range 1-3 --dpi 150 --jpg
PdfConverter.exe --cli TextToPdf 说明.txt 说明.md --out D:\output
PdfConverter.exe --cli MergePdf a.pdf b.pdf c.pdf --out D:\output --name 合集.pdf
```

退出码：全部成功返回 0，存在失败返回 1，参数错误返回 2。

## 已知限制

- **PPTX 渲染范围**：内置渲染引擎不依赖 Office，覆盖上面列出的颜色/版式/文字/图片/表格/形状能力。**不支持**（会被跳过）：图表、SmartArt、动画与切换、3D/艺术字、竖排文字、音视频等媒体、页眉页脚/日期占位符；图表/SmartArt/嵌入对象会在日志中给出提示。未覆盖的预设形状按矩形近似；文字对齐以水平方向为主，自动编号按层级计数近似；实际复杂的 PowerPoint/WPS 模板建议核对渲染结果。
- **`.ppt` 旧格式**：不支持，请另存为 `.pptx`。
- **PPT → 图片/HTML/Word 中的纯图片页**：PPT → 图片/HTML 按渲染结果输出；PPT → Word 中不含文字/表格的幻灯片以整页图片插入并提示。
- **PPT → 文本**：表格单元格以制表符分隔，备注以「备注：」开头追加；自动编号按层级计数近似。
- **扫描版 PDF**：没有文字层的 PDF（扫描图片）在 PDF→文本/Word/Excel 时无法提取文字，会给出提示；本工具不含 OCR。PDF→Word 会把无文字层的页面以整页图片插入。
- **PDF → Word**：属于文字与基础结构重建（颜色、字号、粗体、标题、对齐、表格、无文字页图片），不保证像素级版式还原；不提取 PDF 内嵌图片；表格识别基于文字列位置对齐，复杂合并单元格表格可能不准确。
- **Word → PDF**：不包含本机 Word/LibreOffice，使用内置排版引擎；支持富文本、图片、表格（列宽/底色/跨列）、列表与分页符；不支持旧版 VML 图形/文本框、分栏、脚注尾注、图表与 SmartArt（会简化为顺序内容或忽略）。
- **HTML → PDF**：依赖 WebView2 运行时；不可用时回退 Edge 无头；再不可用回退纯文本（会丢失样式的提示写入日志）。无 WebView2 且 Edge 无头不可用的环境无法保证高保真。
- **PDF → Excel**：基于文字行与横向间隙（约 0.8 个字号）拆列，再按单元格起点聚类对齐列（18pt 容差）；复杂合并单元格、跨行表格可能不准确。
- **PDF → PPT**：输出为整页图片幻灯片，幻灯片文字不可编辑。
- **PDF → HTML**：输出页面图片，不含可选中文本（需要文字请用 PDF→文本）。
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
C:\GitHub\AITool-FileTransform
├─ README.md
├─ .gitignore
├─ publish\
│  └─ PdfConverter.exe             发布产物（单文件、自包含）
├─ src\PdfConverter\
│  ├─ PdfConverter.csproj
│  ├─ Program.cs                   入口（GUI / --cli 分派）
│  ├─ CliRunner.cs                 命令行模式
│  ├─ MainForm.cs                  WinForms 界面
│  ├─ Models.cs                    操作目录、页码解析、输出命名、PDF 文本模型等
│  └─ Services\
│     ├─ ConversionDispatcher.cs   批量调度、校验、进度与错误收集
│     ├─ PdfRenderService.cs       PDF → 图片（PDFtoImage / PDFium）
│     ├─ PdfTextService.cs         PDF 文字/颜色/位置提取 → TXT / Word / Excel / HTML（PdfPig + OpenXML）
│     ├─ PdfToPptService.cs        PDF → PPTX（OpenXML）
│     ├─ PdfToolsService.cs        合并 / 拆分 / 提取页面（PDFsharp）
│     ├─ PdfCreateService.cs       排版引擎 + 图片 / 文本 / Markdown / Word / HTML → PDF（PDFsharp）
│     ├─ WebView2HtmlPrinter.cs    HTML → PDF 高保真渲染（WebView2）
│     ├─ PptxModel.cs              PPTX 幻灯片模型
│     ├─ PptxReader.cs             PPTX 解析（主题/样式/占位符继承/母版版式/表格/形状/背景/备注）
│     ├─ PptxRenderService.cs      PPTX 内置渲染为 PDF（富文本、渐变、裁剪、路径）
│     └─ PptxService.cs            PPT/PPTX → PDF / 图片 / Word / 文本 / HTML
└─ tests\PdfConverter.SelfTest\
   ├─ Program.cs                   端到端自测（生成样例并验证全部功能）
   └─ PptxTestHelper.cs            生成 PPTX 测试样例
```

## 验证记录

- 端到端自测：`dotnet run --project tests\PdfConverter.SelfTest\PdfConverter.SelfTest.csproj -c Debug` → **通过 102 项，失败 0 项**。覆盖 18 种操作与以下质量点：
  - PPTX：主题色与 `p:style` 样式引用渲染（验证渲染像素含主题强调色）、母版装饰图形、渐变背景、版式占位符位置继承、版式占位符按类别匹配（idx 不匹配）与红底填充继承、`showMasterSp=0` 隐藏母版图形、符号字体项目符号、表格内置样式、图片/表格/备注提取、纯图片页转 Word 插图、页码范围、OpenXML 校验。
  - Word→PDF：标题/正文/表格、彩色文字、内嵌图片、表格单元格底色（渲染图像素校验）。
  - Markdown→PDF：行内粗体/斜体/代码/链接（链接颜色像素校验）、管道表格。
  - HTML→PDF：WebView2 高保真渲染，PDF 内容文字提取与输出校验。
  - PDF→Word：表格重建（OpenXML 表格元素）、颜色保留（`FF0000`/`0000FF`）、居中对齐、OpenXML 校验、无文字层页面图片插入。
  - PDF→Excel：列聚类对齐到 A/B 列（校验 `A1=姓名、B1=分数、A2=张三、B2=95` 等单元格引用）。
  - 原有：页码解析边界、输出不覆盖、取消、无效扩展名、缺失文件、扫描版提示、旧版 `.doc`/`.ppt` 错误提示等。
- 发布产物验证：使用 `publish\PdfConverter.exe --cli` 实际执行 `HtmlToPdf`（WebView2 在单文件 exe 中正常工作，无回退提示）、`PptToPdf`、`PptToImages`、`WordToPdf` 均返回退出码 0 且输出有效。
- 人工目检：PPT 渲染图中的主题样式引用形状、母版底栏、渐变背景、表格表头/斑马纹、版式继承占位符显示正常；Word→PDF 中的彩色文字、内嵌图片与表格底色显示正常；Markdown 的行内样式/表格/代码块显示正常；WebView2 生成的 HTML PDF 保留蓝色标题与页面排版。
- 真实样例验证：对 `C:\规训【思想力】【敬天爱人、日行一善】宣讲会2026-12-17V1.pptx`（15 页）逐页渲染检查，全部页面有内容、无空白页；修复了该样例暴露的问题：内容占位符 `idx="13"` 与版式 `idx="1"` 不匹配导致整页正文丢失、版式红底标题占位符填充未继承、版式 `showMasterSp="0"` 未生效导致母版页眉重复、楷体字体与项目符号缺字方框。

## 第三方库与许可证

| 库 | 版本 | 许可证 | 用途 |
|---|---|---|---|
| PDFtoImage | 5.4.0 | MIT | PDF 渲染为位图 |
| bblanchon.PDFium.Win32 | 152.0.7961 | Apache-2.0 | PDFium 原生渲染引擎 |
| SkiaSharp | 4.150.1 | MIT | 图像编解码与缩放 |
| PdfPig | 0.1.16 | Apache-2.0 | PDF 文字、颜色与坐标提取 |
| PDFsharp-GDI | 6.2.4 | MIT | 生成/合并/拆分 PDF 与文字排版（注意：PDFsharp 6.5+ 已改为 AGPL，这里固定使用 MIT 的 6.2.4） |
| DocumentFormat.OpenXml | 3.5.1 | MIT | 读写 docx / xlsx / pptx，解析 PPTX |
| Microsoft.Web.WebView2 | 1.0.4402.50 | Microsoft WebView2 SDK（BSD 风格许可，见包内 LICENSE.txt） | HTML → PDF 高保真渲染（使用系统 WebView2 运行时） |

## 未验证与清理

- 未使用 Microsoft PowerPoint / WPS 实机打开真实复杂演示文稿验证 PPTX 渲染（自测使用程序生成的样例 `.pptx`，覆盖主题色/样式引用/母版装饰/占位符继承/渐变/表格/图片/形状/富文本）；真实文件中的图表、SmartArt、动画、复杂母版版式、竖排文字、控制点自定义几何等未覆盖或已提示忽略。
- 未用 Microsoft Word / WPS / Excel / PowerPoint 实机打开输出文件（已通过 OpenXML SDK 重新解析与 OpenXML 校验，以及渲染图像素校验）。
- 多帧 TIFF / GIF 逐帧转换逻辑已实现，但自测未构造多帧样例验证。
- 编号列表（Word→PDF）与旧版 `.docx` 复杂结构（文本框、分栏等）未做完整验证。
- WebView2 高保真 HTML→PDF 已在当前机器验证；未在缺少 WebView2 运行时的环境验证回退到 Edge/纯文本的路径。
- 清理/回滚：删除 `src`、`tests`、`publish`、`README.md`、`.gitignore` 即可；本机额外安装了 .NET 8 SDK 到 `%USERPROFILE%\.dotnet`，不需要时可删除该目录。

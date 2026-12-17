using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using PdfConverter.Models;
using PdfConverter.Services;
using SkiaSharp;
using UglyToad.PdfPig;
using W = DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace PdfConverter.SelfTest;

internal static class Program
{
    private static int _passed;
    private static int _failed;
    private static readonly List<string> Failures = new();
    private static string _root = "";

    private static int Main()
    {
        Console.OutputEncoding = Encoding.UTF8;
        _root = Path.Combine(Path.GetTempPath(), "PdfConverterSelfTest_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
        string inputDir = Path.Combine(_root, "input");
        string outputRoot = Path.Combine(_root, "output");
        Directory.CreateDirectory(inputDir);
        Directory.CreateDirectory(outputRoot);
        Console.WriteLine("测试目录: " + _root);

        try
        {
            RunAll(inputDir, outputRoot);
        }
        catch (Exception ex)
        {
            Console.WriteLine("自测运行异常: " + ex);
            _failed++;
        }

        Console.WriteLine();
        Console.WriteLine($"===== 自测结果: 通过 {_passed} 项，失败 {_failed} 项 =====");
        foreach (string failure in Failures)
            Console.WriteLine("  失败: " + failure);
        Console.WriteLine("测试输出目录: " + _root);
        return _failed == 0 ? 0 : 1;
    }

    private static void Check(string name, bool condition, string detail = "")
    {
        if (condition)
        {
            _passed++;
            Console.WriteLine($"[PASS] {name}");
        }
        else
        {
            _failed++;
            string line = string.IsNullOrEmpty(detail) ? name : $"{name}（{detail}）";
            Failures.Add(line);
            Console.WriteLine($"[FAIL] {line}");
        }
    }

    private static void RunAll(string inputDir, string outputRoot)
    {
        // ---------------- 生成样例文件 ----------------
        string txtPath = Path.Combine(inputDir, "sample.txt");
        File.WriteAllText(txtPath,
            "第一段：这是一段测试文本，用于验证 PDF 转换功能。\n" +
            "This is an English sentence for testing.\n" +
            "\n" +
            "第二段：包含中英文混排 Mixed content 12345。\n" +
            "姓名    分数\n张三    95\n李四    88\n",
            new UTF8Encoding(false));

        string longTxtPath = Path.Combine(inputDir, "long.txt");
        var longSb = new StringBuilder();
        for (int i = 1; i <= 160; i++)
            longSb.AppendLine($"第 {i} 行：这是用于生成多页 PDF 的长文本内容，包含中文与 English 混排 test line {i}。");
        File.WriteAllText(longTxtPath, longSb.ToString(), new UTF8Encoding(false));

        string mdPath = Path.Combine(inputDir, "sample.md");
        File.WriteAllText(mdPath,
            "# 测试文档标题\n\n" +
            "这是一个 **加粗** 段落，包含 [链接](https://example.com)。\n\n" +
            "## 二级标题\n\n" +
            "- 第一项\n- 第二项\n\n" +
            "1. 有序一\n2. 有序二\n\n" +
            "> 引用内容\n\n" +
            "```csharp\nConsole.WriteLine(\"hello\");\n```\n\n" +
            "---\n\n结尾段落。\n\n" +
            "行内样式：**粗体词**、*斜体词*、`code` 与 [链接文字](https://example.com)。\n\n" +
            "| 项目 | 数量 |\n| --- | --- |\n| 苹果 | 12 |\n| 香蕉 | 30 |\n",
            new UTF8Encoding(false));

        string htmlPath = Path.Combine(inputDir, "sample.html");
        File.WriteAllText(htmlPath,
            "<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\"><title>HTML 测试</title>" +
            "<style>body{font-family:'Microsoft YaHei',sans-serif;padding:30px}h1{color:#0066cc}</style></head>" +
            "<body><h1>HTML 标题</h1><p>这是 HTML 转换测试内容。</p><p>Hello HTML PDF 123</p></body></html>",
            new UTF8Encoding(false));

        string png1 = Path.Combine(inputDir, "image1.png");
        string jpg1 = Path.Combine(inputDir, "image2.jpg");
        CreateImage(png1, 800, 600, SKEncodedImageFormat.Png, "Test Image 1");
        CreateImage(jpg1, 500, 700, SKEncodedImageFormat.Jpeg, "Image 2");

        string docxPath = Path.Combine(inputDir, "sample.docx");
        CreateDocx(docxPath, png1);

        string pptxPath = Path.Combine(inputDir, "sample.pptx");
        PptxTestHelper.CreatePptx(pptxPath, png1, jpg1);

        // ---------------- 单元测试：页码解析 ----------------
        Console.WriteLine();
        Console.WriteLine("== 页码解析 ==");
        Check("PageRange 空=全部", PageRangeParser.Parse("", 3).SequenceEqual(new[] { 1, 2, 3 }));
        Check("PageRange 1-3,5", PageRangeParser.Parse("1-3,5", 5).SequenceEqual(new[] { 1, 2, 3, 5 }));
        Check("PageRange 中文逗号", PageRangeParser.Parse("1，2", 3).SequenceEqual(new[] { 1, 2 }));
        Check("PageRange 越界报错", Throws(() => PageRangeParser.Parse("0", 3)));
        Check("PageRange 逆序报错", Throws(() => PageRangeParser.Parse("3-1", 3)));
        Check("PageRange 非数字报错", Throws(() => PageRangeParser.Parse("abc", 3)));

        // ---------------- 文本 / Markdown → PDF ----------------
        Console.WriteLine();
        Console.WriteLine("== 文本 / Markdown → PDF ==");
        BatchResult rText = RunOp(OperationType.TextToPdf, new[] { txtPath }, Path.Combine(outputRoot, "TextToPdf"));
        Check("文本转PDF成功", rText.SuccessCount == 1 && rText.AllOutputFiles.Count == 1);
        string txtPdf = rText.AllOutputFiles.FirstOrDefault() ?? "";
        Check("文本转PDF输出存在", File.Exists(txtPdf) && new FileInfo(txtPdf).Length > 500);
        string txtPdfText = ExtractPdfText(txtPdf);
        Check("文本转PDF内容含中文", txtPdfText.Contains("第一段") && txtPdfText.Contains("测试文本"), "实际文本片段: " + Truncate(txtPdfText));
        Check("文本转PDF内容含英文", txtPdfText.Contains("English"), "实际文本片段: " + Truncate(txtPdfText));

        BatchResult rLong = RunOp(OperationType.TextToPdf, new[] { longTxtPath }, Path.Combine(outputRoot, "LongText"));
        string multiPagePdf = rLong.AllOutputFiles.FirstOrDefault() ?? "";
        int multiPageCount = string.IsNullOrEmpty(multiPagePdf) ? 0 : PdfRenderService.GetPageCount(multiPagePdf);
        Check("长文本生成多页PDF", multiPageCount >= 2, "页数=" + multiPageCount);
        string longTextFirst = ExtractPdfText(multiPagePdf);
        Check("长文本PDF内容完整", longTextFirst.Contains("第 1 行") && longTextFirst.Contains("第 160 行"));

        BatchResult rMd = RunOp(OperationType.TextToPdf, new[] { mdPath }, Path.Combine(outputRoot, "MdToPdf"));
        string mdPdf = rMd.AllOutputFiles.FirstOrDefault() ?? "";
        Check("Markdown转PDF成功", rMd.SuccessCount == 1 && File.Exists(mdPdf));
        string mdText = ExtractPdfText(mdPdf);
        Check("Markdown转PDF含标题与代码", mdText.Contains("测试文档标题") && mdText.Contains("hello") && mdText.Contains("加粗") && mdText.Contains("example.com"),
            "实际文本片段: " + Truncate(mdText));
        Check("Markdown转PDF支持行内样式与表格", mdText.Contains("粗体词") && mdText.Contains("斜体词") && mdText.Contains("code") && mdText.Contains("苹果") && mdText.Contains("香蕉"), "实际文本片段: " + Truncate(mdText));
        using (SKBitmap? mdBmp = SKBitmap.Decode(PdfRenderService.RenderPagePng(mdPdf, 0, 96)))
            Check("Markdown行内链接颜色渲染", mdBmp != null && PptxTestHelper.HasColorNear(mdBmp, 5, 99, 193, 45));

        // ---------------- 图片 → PDF ----------------
        Console.WriteLine();
        Console.WriteLine("== 图片 → PDF ==");
        BatchResult rImg = RunOp(OperationType.ImagesToPdf, new[] { png1, jpg1 }, Path.Combine(outputRoot, "ImagesToPdf"));
        string imgPdf = rImg.AllOutputFiles.FirstOrDefault() ?? "";
        Check("多图转PDF成功", rImg.SuccessCount == 1 && File.Exists(imgPdf));
        Check("多图转PDF页数为2", PdfRenderService.GetPageCount(imgPdf) == 2, "页数=" + (File.Exists(imgPdf) ? PdfRenderService.GetPageCount(imgPdf) : -1));

        BatchResult rImgSingle = RunOp(OperationType.ImagesToPdf, new[] { png1 }, Path.Combine(outputRoot, "ImageToPdfSingle"));
        string singleImgPdf = rImgSingle.AllOutputFiles.FirstOrDefault() ?? "";
        Check("单图转PDF输出同名", rImgSingle.SuccessCount == 1 && Path.GetFileName(singleImgPdf) == "image1.pdf", "输出: " + Path.GetFileName(singleImgPdf));
        Check("单图转PDF无文字层", ExtractPdfText(singleImgPdf).Trim().Length == 0);

        // ---------------- Word → PDF ----------------
        Console.WriteLine();
        Console.WriteLine("== Word → PDF ==");
        BatchResult rDocx = RunOp(OperationType.WordToPdf, new[] { docxPath }, Path.Combine(outputRoot, "DocxToPdf"));
        string docxPdf = rDocx.AllOutputFiles.FirstOrDefault() ?? "";
        Check("Word转PDF成功", rDocx.SuccessCount == 1 && File.Exists(docxPdf));
        string docxText = ExtractPdfText(docxPdf);
        Check("Word转PDF含标题/正文/表格", docxText.Contains("Word 标题") && docxText.Contains("加粗段落内容") && docxText.Contains("张三") && docxText.Contains("95"),
            "实际文本片段: " + Truncate(docxText));
        Check("Word转PDF含彩色文字", docxText.Contains("彩色文字测试"), "实际文本片段: " + Truncate(docxText));
        using (SKBitmap? docxBmp = SKBitmap.Decode(PdfRenderService.RenderPagePng(docxPdf, 0, 96)))
        {
            Check("Word转PDF保留图片", docxBmp != null && PptxTestHelper.HasColorNear(docxBmp, 70, 130, 180, 30));
            Check("Word转PDF保留文字颜色", docxBmp != null && PptxTestHelper.HasColorNear(docxBmp, 255, 0, 0, 45));
            Check("Word转PDF保留表格单元格底色", docxBmp != null && PptxTestHelper.HasColorNear(docxBmp, 217, 226, 243, 12));
        }

        string fakeDoc = Path.Combine(inputDir, "old.doc");
        File.WriteAllText(fakeDoc, "fake doc");
        BatchResult rDoc = RunOp(OperationType.WordToPdf, new[] { fakeDoc }, Path.Combine(outputRoot, "DocLegacy"));
        Check("旧版.doc给出明确错误", rDoc.FailureCount == 1 && (rDoc.Outcomes[0].Error ?? "").Contains(".doc"), rDoc.Outcomes.FirstOrDefault()?.Error ?? "");

        // ---------------- HTML → PDF ----------------
        Console.WriteLine();
        Console.WriteLine("== HTML → PDF ==");
        BatchResult rHtml = RunOp(OperationType.HtmlToPdf, new[] { htmlPath }, Path.Combine(outputRoot, "HtmlToPdf"));
        string htmlPdf = rHtml.AllOutputFiles.FirstOrDefault() ?? "";
        Check("HTML转PDF成功", rHtml.SuccessCount == 1 && File.Exists(htmlPdf) && new FileInfo(htmlPdf).Length > 500);
        string htmlPdfText = ExtractPdfText(htmlPdf);
        Check("HTML转PDF含内容", htmlPdfText.Contains("HTML") && htmlPdfText.Contains("测试内容"), "实际文本片段: " + Truncate(htmlPdfText));
        Check("HTML转PDF有提示或Edge成功", rHtml.Outcomes.Count == 1, "");

        // ---------------- PDF → 图片 ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → 图片 ==");
        BatchResult rPdfImg = RunOp(OperationType.PdfToImages, new[] { multiPagePdf }, Path.Combine(outputRoot, "PdfToImages"), o =>
        {
            o.PageRange = "1-2";
            o.Dpi = 96;
        });
        Check("PDF转图片输出2张", rPdfImg.SuccessCount == 1 && rPdfImg.AllOutputFiles.Count == 2, "数量=" + rPdfImg.AllOutputFiles.Count + " 错误=" + rPdfImg.Outcomes[0].Error);
        foreach (string imgFile in rPdfImg.AllOutputFiles)
        {
            using SKBitmap? bmp = SKBitmap.Decode(imgFile);
            Check($"PDF转图片有效: {Path.GetFileName(imgFile)}", bmp != null && bmp.Width > 300 && bmp.Height > 300);
        }

        BatchResult rPdfJpg = RunOp(OperationType.PdfToImages, new[] { multiPagePdf }, Path.Combine(outputRoot, "PdfToJpg"), o =>
        {
            o.PageRange = "1";
            o.Dpi = 72;
            o.OutputJpeg = true;
        });
        string jpgOut = rPdfJpg.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PDF转JPG成功", rPdfJpg.SuccessCount == 1 && jpgOut.EndsWith(".jpg") && File.Exists(jpgOut));
        using (SKBitmap? jb = SKBitmap.Decode(jpgOut))
            Check("PDF转JPG可解码", jb != null && jb.Width > 100);

        // ---------------- PDF → Word ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → Word ==");
        BatchResult rPdfWord = RunOp(OperationType.PdfToWord, new[] { txtPdf }, Path.Combine(outputRoot, "PdfToWord"));
        string wordOut = rPdfWord.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PDF转Word成功", rPdfWord.SuccessCount == 1 && File.Exists(wordOut) && wordOut.EndsWith(".docx"));
        string wordText = ReadDocxText(wordOut);
        Check("PDF转Word内容含中文", wordText.Contains("第一段") && wordText.Contains("测试文本"), "实际文本片段: " + Truncate(wordText));
        Check("PDF转Word内容含英文", wordText.Contains("English"));

        BatchResult rPdfWordScan = RunOp(OperationType.PdfToWord, new[] { singleImgPdf }, Path.Combine(outputRoot, "PdfToWordScan"));
        string wordScanOut = rPdfWordScan.AllOutputFiles.FirstOrDefault() ?? "";
        bool hasImage = false;
        string scanWarn = "";
        if (File.Exists(wordScanOut))
        {
            using WordprocessingDocument wd = WordprocessingDocument.Open(wordScanOut, false);
            hasImage = wd.MainDocumentPart?.ImageParts.Any() == true;
        }
        scanWarn = string.Join("；", rPdfWordScan.Outcomes.FirstOrDefault()?.Warnings ?? new List<string>());
        Check("扫描页PDF转Word插入图片并提示", rPdfWordScan.SuccessCount == 1 && hasImage && scanWarn.Contains("没有文字层"), "hasImage=" + hasImage + " 提示=" + scanWarn);
        bool pdfWordHasTable = false;
        if (File.Exists(wordOut))
        {
            using WordprocessingDocument wd = WordprocessingDocument.Open(wordOut, false);
            pdfWordHasTable = wd.MainDocumentPart?.Document?.Body?.Elements<W.Table>().Any() == true;
            var pdfWordValidator = new OpenXmlValidator(FileFormatVersions.Office2019);
            var pdfWordErrors = pdfWordValidator.Validate(wd).ToList();
            Check("PDF转Word通过OpenXML校验", pdfWordErrors.Count == 0, string.Join("; ", pdfWordErrors.Take(3).Select(e => e.Description)));
        }
        Check("PDF转Word重建表格", pdfWordHasTable && wordText.Contains("姓名") && wordText.Contains("张三"), "hasTable=" + pdfWordHasTable);

        string colorPdf = Path.Combine(inputDir, "colored.pdf");
        using (var colorLayout = new PdfLayout("颜色对齐测试"))
        {
            colorLayout.DrawRichParagraph(new[]
            {
                new PdfTextSpan { Text = "红色文字测试", FontSize = 16, Bold = true, Color = PdfSharp.Drawing.XColor.FromArgb(255, 0, 0) },
            }, spaceAfter: 12);
            colorLayout.DrawRichParagraph(new[]
            {
                new PdfTextSpan { Text = "居中标题文字", FontSize = 18, Bold = true, Color = PdfSharp.Drawing.XColor.FromArgb(0, 0, 255) },
            }, spaceAfter: 12, align: PdfTextAlign.Center);
            colorLayout.DrawRichParagraph(new[]
            {
                new PdfTextSpan { Text = "普通正文内容，用于检测颜色与对齐是否保留到 Word。", FontSize = 11 },
            }, spaceAfter: 4);
            colorLayout.Save(colorPdf);
        }
        BatchResult rColorWord = RunOp(OperationType.PdfToWord, new[] { colorPdf }, Path.Combine(outputRoot, "PdfToWordColor"));
        string colorWordOut = rColorWord.AllOutputFiles.FirstOrDefault() ?? "";
        string colorWordXml = "";
        if (File.Exists(colorWordOut))
        {
            using WordprocessingDocument wd = WordprocessingDocument.Open(colorWordOut, false);
            colorWordXml = wd.MainDocumentPart?.Document?.OuterXml ?? "";
        }
        Check("PDF转Word保留文字颜色", colorWordXml.Contains("FF0000") && colorWordXml.Contains("0000FF"), "片段长度=" + colorWordXml.Length);
        Check("PDF转Word保留居中对齐", System.Text.RegularExpressions.Regex.IsMatch(colorWordXml, "w:jc[^>]*w:val=\"center\""));
        string colorWordText = ReadDocxText(colorWordOut);
        Check("PDF转Word彩色文本内容完整", colorWordText.Contains("红色文字测试") && colorWordText.Contains("居中标题文字") && colorWordText.Contains("普通正文内容"));

        // ---------------- PDF → 文本 ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → 文本 ==");
        BatchResult rPdfTxt = RunOp(OperationType.PdfToText, new[] { txtPdf }, Path.Combine(outputRoot, "PdfToText"));
        string txtOut = rPdfTxt.AllOutputFiles.FirstOrDefault() ?? "";
        string txtContent = File.Exists(txtOut) ? File.ReadAllText(txtOut) : "";
        Check("PDF转文本成功且含内容", rPdfTxt.SuccessCount == 1 && txtContent.Contains("第一段") && txtContent.Contains("测试文本"), "实际文本片段: " + Truncate(txtContent));

        BatchResult rPdfTxtScan = RunOp(OperationType.PdfToText, new[] { singleImgPdf }, Path.Combine(outputRoot, "PdfToTextScan"));
        string scanTxtWarn = string.Join("；", rPdfTxtScan.Outcomes.FirstOrDefault()?.Warnings ?? new List<string>());
        Check("扫描版PDF转文本给出无文字层提示", rPdfTxtScan.SuccessCount == 1 && scanTxtWarn.Contains("没有可提取的文字层") || scanTxtWarn.Contains("未检测到可提取的文字层"), "提示=" + scanTxtWarn);

        // ---------------- PDF → Excel ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → Excel ==");
        BatchResult rXlsx = RunOp(OperationType.PdfToExcel, new[] { txtPdf }, Path.Combine(outputRoot, "PdfToExcel"));
        string xlsxOut = rXlsx.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PDF转Excel成功", rXlsx.SuccessCount == 1 && File.Exists(xlsxOut) && xlsxOut.EndsWith(".xlsx"));
        List<string> cells = ReadXlsxCells(xlsxOut);
        string allCells = string.Join("|", cells);
        Check("PDF转Excel单元格含内容", cells.Count > 0 && allCells.Contains("第一段") && allCells.Contains("测试文本"), "单元格数=" + cells.Count + " 片段=" + Truncate(allCells));
        Check("PDF转Excel按间隙分列", cells.Contains("姓名") && cells.Contains("分数") && cells.Contains("张三") && cells.Contains("95"), "单元格=" + string.Join("|", cells));
        Check("PDF转Excel无重复词", !allCells.Contains("ThisThis") && !allCells.Contains("转换功能。转换功能。"), "片段=" + Truncate(allCells));
        Dictionary<string, string> cellMap = ReadXlsxCellMap(xlsxOut);
        int headerRow = cellMap
            .Where(kv => kv.Key.StartsWith("A", StringComparison.OrdinalIgnoreCase) && kv.Value == "姓名")
            .Select(kv => int.TryParse(kv.Key[1..], out int rn) ? rn : 0)
            .FirstOrDefault();
        Check("PDF转Excel列对齐到A/B列",
            headerRow > 0 &&
            cellMap.GetValueOrDefault($"A{headerRow}") == "姓名" &&
            cellMap.GetValueOrDefault($"B{headerRow}") == "分数" &&
            cellMap.GetValueOrDefault($"A{headerRow + 1}") == "张三" &&
            cellMap.GetValueOrDefault($"B{headerRow + 1}") == "95",
            "headerRow=" + headerRow + " A=" + cellMap.GetValueOrDefault($"A{headerRow}") + " B=" + cellMap.GetValueOrDefault($"B{headerRow}") + " A2=" + cellMap.GetValueOrDefault($"A{headerRow + 1}") + " B2=" + cellMap.GetValueOrDefault($"B{headerRow + 1}"));

        // ---------------- PDF → PPT ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → PPT ==");
        BatchResult rPpt = RunOp(OperationType.PdfToPpt, new[] { multiPagePdf }, Path.Combine(outputRoot, "PdfToPpt"), o => o.PageRange = "1-2");
        string pptOut = rPpt.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PDF转PPT成功", rPpt.SuccessCount == 1 && File.Exists(pptOut) && pptOut.EndsWith(".pptx"), rPpt.Outcomes.FirstOrDefault()?.Error ?? "");
        if (File.Exists(pptOut))
        {
            using PresentationDocument pd = PresentationDocument.Open(pptOut, false);
            int slideCount = pd.PresentationPart?.SlideParts.Count() ?? 0;
            Check("PDF转PPT幻灯片数为2", slideCount == 2, "幻灯片数=" + slideCount);
            var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
            List<ValidationErrorInfo> errors = validator.Validate(pd).ToList();
            Check("PPTX通过OpenXML校验", errors.Count == 0, string.Join("; ", errors.Take(3).Select(e => e.Description)));
        }

        // ---------------- PDF → HTML ----------------
        Console.WriteLine();
        Console.WriteLine("== PDF → HTML ==");
        BatchResult rPdfHtml = RunOp(OperationType.PdfToHtml, new[] { txtPdf }, Path.Combine(outputRoot, "PdfToHtml"));
        string pdfHtmlOut = rPdfHtml.AllOutputFiles.FirstOrDefault() ?? "";
        string htmlContent = File.Exists(pdfHtmlOut) ? File.ReadAllText(pdfHtmlOut) : "";
        Check("PDF转HTML成功且嵌入页面图像", rPdfHtml.SuccessCount == 1 && htmlContent.Contains("data:image/png;base64,") && htmlContent.Contains("<section class=\"page\">") && htmlContent.Contains("第 1 页"), "片段=" + Truncate(htmlContent));
        Check("PDF转HTML页面数与PDF一致", System.Text.RegularExpressions.Regex.Matches(htmlContent, "<section class=\"page\">").Count == PdfRenderService.GetPageCount(txtPdf));

        // ---------------- 合并 PDF ----------------
        Console.WriteLine();
        Console.WriteLine("== 合并 / 拆分 / 提取页面 ==");
        int pagesTxt = PdfRenderService.GetPageCount(txtPdf);
        int pagesMd = PdfRenderService.GetPageCount(mdPdf);
        BatchResult rMerge = RunOp(OperationType.MergePdf, new[] { txtPdf, mdPdf }, Path.Combine(outputRoot, "MergePdf"), o => o.MergedFileName = "合并输出.pdf");
        string mergedPdf = rMerge.AllOutputFiles.FirstOrDefault() ?? "";
        Check("合并PDF成功", rMerge.SuccessCount == 1 && File.Exists(mergedPdf) && Path.GetFileName(mergedPdf) == "合并输出.pdf");
        Check("合并PDF页数正确", File.Exists(mergedPdf) && PdfRenderService.GetPageCount(mergedPdf) == pagesTxt + pagesMd,
            $"期望 {pagesTxt + pagesMd}，实际 {(File.Exists(mergedPdf) ? PdfRenderService.GetPageCount(mergedPdf) : -1)}");

        BatchResult rMergeOne = RunOp(OperationType.MergePdf, new[] { txtPdf }, Path.Combine(outputRoot, "MergeOne"));
        Check("合并少于2个文件失败", rMergeOne.FailureCount == 1 && (rMergeOne.Outcomes[0].Error ?? "").Contains("至少需要 2 个"));

        BatchResult rSplit = RunOp(OperationType.SplitPdf, new[] { multiPagePdf }, Path.Combine(outputRoot, "SplitPdf"), o => o.SplitEveryN = 1);
        Check("拆分PDF单页数量正确", rSplit.SuccessCount == 1 && rSplit.AllOutputFiles.Count == multiPageCount, $"期望 {multiPageCount}，实际 {rSplit.AllOutputFiles.Count}");
        Check("拆分PDF每页独立1页", rSplit.AllOutputFiles.All(f => PdfRenderService.GetPageCount(f) == 1));

        BatchResult rSplit2 = RunOp(OperationType.SplitPdf, new[] { multiPagePdf }, Path.Combine(outputRoot, "SplitPdfN2"), o => o.SplitEveryN = 2);
        int expectedChunks = (int)Math.Ceiling(multiPageCount / 2.0);
        Check("拆分PDF每2页数量正确", rSplit2.SuccessCount == 1 && rSplit2.AllOutputFiles.Count == expectedChunks,
            $"期望 {expectedChunks}，实际 {rSplit2.AllOutputFiles.Count}");
        Check("拆分PDF首块为2页", rSplit2.AllOutputFiles.Count > 0 && PdfRenderService.GetPageCount(rSplit2.AllOutputFiles[0]) == Math.Min(2, multiPageCount));

        BatchResult rExtract = RunOp(OperationType.ExtractPages, new[] { multiPagePdf }, Path.Combine(outputRoot, "ExtractPages"), o => o.PageRange = "1-2");
        string extractOut = rExtract.AllOutputFiles.FirstOrDefault() ?? "";
        Check("提取页面1-2成功", rExtract.SuccessCount == 1 && File.Exists(extractOut) && PdfRenderService.GetPageCount(extractOut) == 2,
            rExtract.Outcomes.FirstOrDefault()?.Error ?? "");

        BatchResult rExtractBad = RunOp(OperationType.ExtractPages, new[] { multiPagePdf }, Path.Combine(outputRoot, "ExtractBad"), o => o.PageRange = "abc");
        Check("提取页面无效页码失败并提示", rExtractBad.FailureCount == 1 && (rExtractBad.Outcomes[0].Error ?? "").Contains("页码范围"), rExtractBad.Outcomes.FirstOrDefault()?.Error ?? "");

        // ---------------- PPTX 转换 ----------------
        Console.WriteLine();
        Console.WriteLine("== PPTX → PDF / 图片 / Word / 文本 / HTML ==");
        BatchResult rPptPdf = RunOp(OperationType.PptToPdf, new[] { pptxPath }, Path.Combine(outputRoot, "PptToPdf"));
        string pptPdf = rPptPdf.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PPTX转PDF成功", rPptPdf.SuccessCount == 1 && File.Exists(pptPdf) && pptPdf.EndsWith(".pdf"), rPptPdf.Outcomes.FirstOrDefault()?.Error ?? "");
        Check("PPTX转PDF页数为4", File.Exists(pptPdf) && PdfRenderService.GetPageCount(pptPdf) == 4, "页数=" + (File.Exists(pptPdf) ? PdfRenderService.GetPageCount(pptPdf) : -1));
        string pptPdfText = ExtractPdfText(pptPdf);
        Check("PPTX转PDF含标题/正文/表格文字", pptPdfText.Contains("季度汇报演示文稿") && pptPdfText.Contains("第一点") && pptPdfText.Contains("张三") && pptPdfText.Contains("95"), "片段=" + Truncate(pptPdfText));
        Check("PPTX转PDF含形状色块文字", pptPdfText.Contains("底部色块"), "片段=" + Truncate(pptPdfText));
        Check("PPTX转PDF含样式引用形状文字", pptPdfText.Contains("样式引用形状") && pptPdfText.Contains("主题填充与线条"), "片段=" + Truncate(pptPdfText));
        Check("PPTX转PDF含版式占位符继承内容", pptPdfText.Contains("占位符继承标题") && pptPdfText.Contains("占位符继承正文内容"), "片段=" + Truncate(pptPdfText));

        BatchResult rPptPdfRange = RunOp(OperationType.PptToPdf, new[] { pptxPath }, Path.Combine(outputRoot, "PptToPdfRange"), o => o.PageRange = "2-3");
        string pptPdfRange = rPptPdfRange.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PPTX转PDF页码范围", rPptPdfRange.SuccessCount == 1 && File.Exists(pptPdfRange) && PdfRenderService.GetPageCount(pptPdfRange) == 2);
        string pptPdfRangeText = ExtractPdfText(pptPdfRange);
        Check("PPTX页码范围内容为第2-3页", pptPdfRangeText.Contains("数据表格页") && !pptPdfRangeText.Contains("季度汇报"), "片段=" + Truncate(pptPdfRangeText));

        BatchResult rPptImg = RunOp(OperationType.PptToImages, new[] { pptxPath }, Path.Combine(outputRoot, "PptToImages"), o =>
        {
            o.PageRange = "1-2";
            o.Dpi = 96;
        });
        Check("PPTX转图片输出2张", rPptImg.SuccessCount == 1 && rPptImg.AllOutputFiles.Count == 2, "数量=" + rPptImg.AllOutputFiles.Count + " 错误=" + rPptImg.Outcomes.FirstOrDefault()?.Error);
        Check("PPTX转图片命名含页码", rPptImg.AllOutputFiles.Any(f => f.EndsWith("sample_第1页.png")) && rPptImg.AllOutputFiles.Any(f => f.EndsWith("sample_第2页.png")), "输出=" + string.Join("|", rPptImg.AllOutputFiles.Select(Path.GetFileName)));
        foreach (string imgFile in rPptImg.AllOutputFiles)
        {
            using SKBitmap? bmp = SKBitmap.Decode(imgFile);
            Check($"PPTX转图片有效: {Path.GetFileName(imgFile)}", bmp != null && bmp.Width > 500 && bmp.Height > 280 && PptxTestHelper.HasNonWhitePixels(bmp));
        }
        using (SKBitmap? slide1Bmp = SKBitmap.Decode(rPptImg.AllOutputFiles.FirstOrDefault(f => f.EndsWith("sample_第1页.png")) ?? ""))
            Check("PPTX渲染带主题色与母版装饰", slide1Bmp != null && PptxTestHelper.HasColorNear(slide1Bmp, 0x2E, 0x75, 0xB6, 25));

        BatchResult rPptGradient = RunOp(OperationType.PptToImages, new[] { pptxPath }, Path.Combine(outputRoot, "PptToImagesGradient"), o =>
        {
            o.PageRange = "4";
            o.Dpi = 72;
        });
        using (SKBitmap? slide4Bmp = SKBitmap.Decode(rPptGradient.AllOutputFiles.FirstOrDefault() ?? ""))
            Check("PPTX渐变背景与版式占位符渲染", slide4Bmp != null && PptxTestHelper.TopBottomColorsDiffer(slide4Bmp) && PptxTestHelper.HasNonWhitePixels(slide4Bmp));

        BatchResult rPptJpg = RunOp(OperationType.PptToImages, new[] { pptxPath }, Path.Combine(outputRoot, "PptToJpg"), o =>
        {
            o.PageRange = "1";
            o.Dpi = 72;
            o.OutputJpeg = true;
        });
        string pptJpg = rPptJpg.AllOutputFiles.FirstOrDefault() ?? "";
        Check("PPTX转JPG成功", rPptJpg.SuccessCount == 1 && pptJpg.EndsWith(".jpg") && File.Exists(pptJpg), rPptJpg.Outcomes.FirstOrDefault()?.Error ?? "");
        using (SKBitmap? jb = SKBitmap.Decode(pptJpg))
            Check("PPTX转JPG可解码", jb != null && jb.Width > 400);

        BatchResult rPptTxt = RunOp(OperationType.PptToText, new[] { pptxPath }, Path.Combine(outputRoot, "PptToText"));
        string pptTxtOut = rPptTxt.AllOutputFiles.FirstOrDefault() ?? "";
        string pptTxtContent = File.Exists(pptTxtOut) ? File.ReadAllText(pptTxtOut) : "";
        Check("PPTX转文本成功", rPptTxt.SuccessCount == 1 && pptTxtContent.Contains("季度汇报演示文稿") && pptTxtContent.Contains("第一点") && pptTxtContent.Contains("备注：这是演讲者备注"), "片段=" + Truncate(pptTxtContent));
        Check("PPTX转文本含表格与第2页", pptTxtContent.Contains("数据表格页") && pptTxtContent.Contains("姓名\t分数") && pptTxtContent.Contains("张三\t95"), "片段=" + Truncate(pptTxtContent));
        Check("PPTX转文本含样式形状与继承占位符", pptTxtContent.Contains("样式引用形状") && pptTxtContent.Contains("占位符继承标题"), "片段=" + Truncate(pptTxtContent));

        BatchResult rPptWord = RunOp(OperationType.PptToWord, new[] { pptxPath }, Path.Combine(outputRoot, "PptToWord"));
        string pptWordOut = rPptWord.AllOutputFiles.FirstOrDefault() ?? "";
        string pptWordText = ReadDocxText(pptWordOut);
        Check("PPTX转Word成功", rPptWord.SuccessCount == 1 && File.Exists(pptWordOut) && pptWordOut.EndsWith(".docx"), rPptWord.Outcomes.FirstOrDefault()?.Error ?? "");
        Check("PPTX转Word含标题/正文/表格/备注", pptWordText.Contains("季度汇报演示文稿") && pptWordText.Contains("第一点") && pptWordText.Contains("数据表格页") && pptWordText.Contains("张三") && pptWordText.Contains("备注：这是演讲者备注") && pptWordText.Contains("占位符继承标题"), "片段=" + Truncate(pptWordText));
        bool pptWordHasImage = false;
        int pptWordImageCount = 0;
        if (File.Exists(pptWordOut))
        {
            using WordprocessingDocument wd = WordprocessingDocument.Open(pptWordOut, false);
            pptWordImageCount = wd.MainDocumentPart?.ImageParts.Count() ?? 0;
            pptWordHasImage = pptWordImageCount > 0;
            var wordValidator = new OpenXmlValidator(FileFormatVersions.Office2019);
            var wordErrors = wordValidator.Validate(wd).ToList();
            Check("PPTX转Word通过OpenXML校验", wordErrors.Count == 0, string.Join("; ", wordErrors.Take(3).Select(e => e.Description)));
        }
        string pptWordWarn = string.Join("；", rPptWord.Outcomes.FirstOrDefault()?.Warnings ?? new List<string>());
        Check("PPTX无文字页转Word插入图片并提示", pptWordHasImage && pptWordWarn.Contains("没有文字内容"), "hasImage=" + pptWordHasImage + " 提示=" + pptWordWarn);
        Check("PPTX转Word保留正文页图片", pptWordImageCount >= 2, "图片数=" + pptWordImageCount);

        BatchResult rPptHtml = RunOp(OperationType.PptToHtml, new[] { pptxPath }, Path.Combine(outputRoot, "PptToHtml"));
        string pptHtmlOut = rPptHtml.AllOutputFiles.FirstOrDefault() ?? "";
        string pptHtmlContent = File.Exists(pptHtmlOut) ? File.ReadAllText(pptHtmlOut) : "";
        Check("PPTX转HTML成功且嵌入图片", rPptHtml.SuccessCount == 1 && pptHtmlContent.Contains("data:image/png;base64,") && pptHtmlContent.Contains("第 1 页") && pptHtmlContent.Contains("第 3 页"), rPptHtml.Outcomes.FirstOrDefault()?.Error ?? "");
        Check("PPTX转HTML包含4张幻灯片", System.Text.RegularExpressions.Regex.Matches(pptHtmlContent, "<section class=\"slide\">").Count == 4);
        Check("PPTX转HTML含第4页", pptHtmlContent.Contains("第 4 页"));

        string fakePpt = Path.Combine(inputDir, "old.ppt");
        File.WriteAllText(fakePpt, "fake ppt");
        BatchResult rPptOld = RunOp(OperationType.PptToPdf, new[] { fakePpt }, Path.Combine(outputRoot, "PptLegacy"));
        Check("旧版.ppt给出明确错误", rPptOld.FailureCount == 1 && (rPptOld.Outcomes[0].Error ?? "").Contains(".ppt"), rPptOld.Outcomes.FirstOrDefault()?.Error ?? "");

        // 回归：版式占位符 idx 不匹配/版式填充继承/showMasterSp=0/符号字体项目符号
        string inheritPptx = Path.Combine(inputDir, "inherit.pptx");
        PptxTestHelper.CreateLayoutInheritancePptx(inheritPptx);
        BatchResult rInheritPdf = RunOp(OperationType.PptToPdf, new[] { inheritPptx }, Path.Combine(outputRoot, "PptInheritPdf"));
        string inheritPdfOut = rInheritPdf.AllOutputFiles.FirstOrDefault() ?? "";
        string inheritText = ExtractPdfText(inheritPdfOut);
        Check("PPTX占位符按类别匹配并继承版式",
            rInheritPdf.SuccessCount == 1 && inheritText.Contains("继承红底标题") && inheritText.Contains("版式继承正文第一行") && inheritText.Contains("项目符号正文第二行"),
            "片段=" + Truncate(inheritText));
        Check("PPTX项目符号文本完整", inheritText.Contains("•"), "片段=" + Truncate(inheritText));

        BatchResult rInheritImg = RunOp(OperationType.PptToImages, new[] { inheritPptx }, Path.Combine(outputRoot, "PptInheritImg"), o => o.Dpi = 96);
        using (SKBitmap? inheritBmp = SKBitmap.Decode(rInheritImg.AllOutputFiles.FirstOrDefault() ?? ""))
        {
            Check("PPTX版式标题红底继承渲染", inheritBmp != null && PptxTestHelper.HasColorNear(inheritBmp, 192, 0, 0, 25));
            Check("PPTX版式showMasterSp=0隐藏母版图形", inheritBmp != null && !PptxTestHelper.HasColorNear(inheritBmp, 46, 117, 182, 18));
        }

        BatchResult rPptBadRange = RunOp(OperationType.PptToText, new[] { pptxPath }, Path.Combine(outputRoot, "PptBadRange"), o => o.PageRange = "9");
        Check("PPTX页码范围越界给出提示", rPptBadRange.FailureCount == 1 && (rPptBadRange.Outcomes[0].Error ?? "").Contains("页码范围"), rPptBadRange.Outcomes.FirstOrDefault()?.Error ?? "");

        // ---------------- 其他行为 ----------------
        Console.WriteLine();
        Console.WriteLine("== 其他行为 ==");
        BatchResult rDup = RunOp(OperationType.TextToPdf, new[] { txtPath }, Path.Combine(outputRoot, "TextToPdf"));
        string dupOut = rDup.AllOutputFiles.FirstOrDefault() ?? "";
        Check("同名输出不覆盖已有文件", dupOut != txtPdf && Path.GetFileName(dupOut).Contains("(1)"), "输出: " + Path.GetFileName(dupOut));

        using (var cts = new CancellationTokenSource())
        {
            cts.Cancel();
            var opt = new ConversionOptions { OutputDirectory = Path.Combine(outputRoot, "Canceled"), PageRange = "1" };
            BatchResult rCancel = ConversionDispatcher.Run(OperationType.PdfToImages, new[] { multiPagePdf }, opt, null, cts.Token);
            Check("取消后返回 Canceled 且不产出文件", rCancel.Canceled && rCancel.AllOutputFiles.Count == 0);
        }

        BatchResult rBadExt = RunOp(OperationType.PdfToImages, new[] { htmlPath }, Path.Combine(outputRoot, "BadExt"));
        Check("不支持扩展名给出提示", rBadExt.FailureCount == 1 && (rBadExt.Outcomes[0].Error ?? "").Contains("不支持"));

        BatchResult rMissing = RunOp(OperationType.PdfToImages, new[] { Path.Combine(inputDir, "不存在.pdf") }, Path.Combine(outputRoot, "Missing"));
        Check("不存在的文件给出提示", rMissing.FailureCount == 1 && (rMissing.Outcomes[0].Error ?? "").Contains("找不到"));
    }

    private static bool Throws(Action action)
    {
        try
        {
            action();
            return false;
        }
        catch (ArgumentException)
        {
            return true;
        }
    }

    private static BatchResult RunOp(OperationType op, string[] files, string outDir, Action<ConversionOptions>? configure = null)
    {
        Directory.CreateDirectory(outDir);
        var options = new ConversionOptions { OutputDirectory = outDir, Dpi = 96 };
        configure?.Invoke(options);
        var progress = new SyncProgress(p => { });
        var result = ConversionDispatcher.Run(op, files, options, progress, CancellationToken.None);
        Console.WriteLine($"[{op}] 成功 {result.SuccessCount}，失败 {result.FailureCount}");
        foreach (FileOutcome outcome in result.Outcomes)
        {
            if (!outcome.Success)
                Console.WriteLine("  错误: " + outcome.Error);
            foreach (string warning in outcome.Warnings)
                Console.WriteLine("  提示: " + warning);
        }
        return result;
    }

    private static string ExtractPdfText(string pdfPath)
    {
        if (string.IsNullOrEmpty(pdfPath) || !File.Exists(pdfPath))
            return "";
        try
        {
            using PdfDocument doc = PdfDocument.Open(pdfPath);
            var sb = new StringBuilder();
            foreach (UglyToad.PdfPig.Content.Page page in doc.GetPages())
                sb.AppendLine(page.Text);
            return sb.ToString();
        }
        catch (Exception ex)
        {
            return "<提取失败: " + ex.Message + ">";
        }
    }

    private static string ReadDocxText(string docxPath)
    {
        if (!File.Exists(docxPath))
            return "";
        try
        {
            using WordprocessingDocument doc = WordprocessingDocument.Open(docxPath, false);
            return doc.MainDocumentPart?.Document?.Body?.InnerText ?? "";
        }
        catch (Exception ex)
        {
            return "<读取失败: " + ex.Message + ">";
        }
    }

    private static List<string> ReadXlsxCells(string xlsxPath)
    {
        var result = new List<string>();
        if (!File.Exists(xlsxPath))
            return result;
        try
        {
            using SpreadsheetDocument doc = SpreadsheetDocument.Open(xlsxPath, false);
            WorkbookPart? wb = doc.WorkbookPart;
            WorksheetPart? ws = wb?.WorksheetParts.FirstOrDefault();
            if (ws?.Worksheet is null)
                return result;
            foreach (var cell in ws.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>())
            {
                string text = cell.InlineString?.Text?.Text ?? cell.CellValue?.Text ?? "";
                if (text.Length > 0)
                    result.Add(text);
            }
        }
        catch
        {
            // 读取失败由调用方断言暴露
        }
        return result;
    }

    private static Dictionary<string, string> ReadXlsxCellMap(string xlsxPath)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!File.Exists(xlsxPath))
            return result;
        try
        {
            using SpreadsheetDocument doc = SpreadsheetDocument.Open(xlsxPath, false);
            WorksheetPart? ws = doc.WorkbookPart?.WorksheetParts.FirstOrDefault();
            if (ws?.Worksheet is null)
                return result;
            foreach (var cell in ws.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>())
            {
                if (string.IsNullOrEmpty(cell.CellReference?.Value))
                    continue;
                string text = cell.InlineString?.Text?.Text ?? cell.CellValue?.Text ?? "";
                result[cell.CellReference.Value!] = text;
            }
        }
        catch
        {
            // 读取失败由断言暴露
        }
        return result;
    }

    private static string Truncate(string s) => s.Length <= 100 ? s : s[..100] + "…";

    private static void CreateImage(string path, int width, int height, SKEncodedImageFormat format, string text)
    {
        using var bitmap = new SKBitmap(width, height);
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.SteelBlue);
        using (var paint = new SKPaint { Color = SKColors.White, IsAntialias = true })
        {
            canvas.DrawRect(40, height / 2f - 40, width - 80, 80, paint);
            using var accent = new SKPaint { Color = SKColors.Goldenrod, IsAntialias = true };
            canvas.DrawCircle(width / 2f, height / 2f, Math.Min(width, height) / 5f, accent);
        }
        using SKImage image = SKImage.FromBitmap(bitmap);
        using SKData data = image.Encode(format, 92);
        File.WriteAllBytes(path, data.ToArray());
    }

    private static W.Paragraph CreateDocxImageParagraph(MainDocumentPart mainPart, string imagePath)
    {
        var imagePart = mainPart.AddImagePart(ImagePartType.Png);
        using (FileStream fs = File.OpenRead(imagePath))
            imagePart.FeedData(fs);
        string relId = mainPart.GetIdOfPart(imagePart);
        long cx = 4 * 914400;
        long cy = 3 * 914400;
        var drawing = new W.Drawing(
            new DW.Inline(
                new DW.Extent { Cx = cx, Cy = cy },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = 1U, Name = "DocxImage" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(new A.GraphicData(new A.Picture(
                    new A.NonVisualPictureProperties(
                        new A.NonVisualDrawingProperties { Id = 0U, Name = "image.png" },
                        new A.NonVisualPictureDrawingProperties()),
                    new A.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
                    new A.ShapeProperties(
                        new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = cx, Cy = cy }),
                        new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U,
            });
        return new W.Paragraph(new W.Run(drawing));
    }

    private static void CreateDocx(string path, string imagePath)
    {
        using WordprocessingDocument doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        MainDocumentPart main = doc.AddMainDocumentPart();
        main.Document = new W.Document(new W.Body());
        W.Body body = main.Document.Body!;

        body.Append(new W.Paragraph(
            new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Heading1" }),
            new W.Run(new W.Text("Word 标题"))));

        body.Append(new W.Paragraph(
            new W.Run(new W.RunProperties(new W.Bold()), new W.Text("加粗段落内容")),
            new W.Run(new W.Text("，普通文字部分。"))));

        body.Append(new W.Paragraph(
            new W.Run(
                new W.RunProperties(
                    new W.Color { Val = "FF0000" },
                    new W.FontSize { Val = "28" }),
                new W.Text("彩色文字测试：红色段落，用于验证颜色保留。"))));

        body.Append(CreateDocxImageParagraph(main, imagePath));

        var table = new W.Table(
            new W.TableProperties(new W.TableWidth { Width = "0", Type = W.TableWidthUnitValues.Auto }),
            new W.TableGrid(
                new W.GridColumn { Width = "3000" },
                new W.GridColumn { Width = "3000" }),
            new W.TableRow(
                new W.TableCell(
                    new W.TableCellProperties(new W.Shading { Fill = "D9E2F3" }),
                    new W.Paragraph(new W.Run(new W.Text("姓名")))),
                new W.TableCell(
                    new W.TableCellProperties(new W.Shading { Fill = "D9E2F3" }),
                    new W.Paragraph(new W.Run(new W.Text("分数"))))),
            new W.TableRow(
                new W.TableCell(new W.Paragraph(new W.Run(new W.Text("张三")))),
                new W.TableCell(new W.Paragraph(new W.Run(new W.Text("95"))))));
        body.Append(table);
        main.Document.Save();
    }

    private sealed class SyncProgress : IProgress<ConversionProgress>
    {
        private readonly Action<ConversionProgress> _handler;
        public SyncProgress(Action<ConversionProgress> handler) => _handler = handler;
        public void Report(ConversionProgress value) => _handler(value);
    }
}

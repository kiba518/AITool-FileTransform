using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PdfConverter.Models;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PdfConverter.Services;

/// <summary>PPTX 转 PDF / 图片 / 文本 / Word / HTML 的对外服务。</summary>
public static class PptxService
{
    public static FileOutcome ToPdf(string inputPath, string outputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            var (document, slides) = LoadSelected(inputPath, options.PageRange, ct);
            outcome.Warnings.AddRange(document.Warnings);
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
            PptPdfRenderer.Render(document, slides, outputPath, ct, new InlineProgress(p => percent?.Report(10 + p * 8 / 10)));
            outcome.OutputFiles.Add(outputPath);
            outcome.Success = true;
            percent?.Report(100);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = Describe(ex);
        }
        return outcome;
    }

    public static FileOutcome ToImages(string inputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        string? tempPdf = null;
        try
        {
            var (document, slides) = LoadSelected(inputPath, options.PageRange, ct);
            outcome.Warnings.AddRange(document.Warnings);
            Directory.CreateDirectory(options.OutputDirectory);
            string baseName = Path.GetFileNameWithoutExtension(inputPath);

            tempPdf = Path.Combine(Path.GetTempPath(), "PptConv_" + Guid.NewGuid().ToString("N") + ".pdf");
            PptPdfRenderer.Render(document, slides, tempPdf, ct, null);

            for (int i = 0; i < slides.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                int slideNumber = slides[i].Number;
                string ext = options.OutputJpeg ? ".jpg" : ".png";
                string outPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, $"{baseName}_第{slideNumber}页{ext}");

                using SKBitmap bitmap = PdfRenderService.RenderPageBitmap(tempPdf, i, options.Dpi);
                using SKImage image = SKImage.FromBitmap(bitmap);
                using SKData data = options.OutputJpeg
                    ? image.Encode(SKEncodedImageFormat.Jpeg, 90)
                    : image.Encode(SKEncodedImageFormat.Png, 100);
                using (FileStream fs = File.Create(outPath))
                    data.SaveTo(fs);

                outcome.OutputFiles.Add(outPath);
                percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
            }

            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = Describe(ex);
        }
        finally
        {
            try
            {
                if (tempPdf is not null && File.Exists(tempPdf))
                    File.Delete(tempPdf);
            }
            catch
            {
                // 临时文件清理失败不影响结果
            }
        }
        return outcome;
    }

    public static FileOutcome ToText(string inputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            var (document, slides) = LoadSelected(inputPath, options.PageRange, ct);
            outcome.Warnings.AddRange(document.Warnings);
            var sb = new StringBuilder();
            bool anyText = false;

            for (int i = 0; i < slides.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                PptSlide slide = slides[i];
                var lines = ExtractSlideLines(slide);
                if (lines.Any(l => l.Trim().Length > 0))
                    anyText = true;

                if (sb.Length > 0)
                    sb.AppendLine().AppendLine();
                foreach (string line in lines)
                    sb.AppendLine(line);
                foreach (string note in slide.Notes)
                    sb.AppendLine("备注：" + note.Replace("\r", " ").Replace("\n", " "));

                percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
            }

            if (!anyText)
                outcome.Warnings.Add("未提取到文字内容（幻灯片可能只有图片，可尝试转换为 PDF 或图片）。");

            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + ".txt");
            File.WriteAllText(outPath, sb.ToString(), new UTF8Encoding(false));
            outcome.OutputFiles.Add(outPath);
            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = Describe(ex);
        }
        return outcome;
    }

    public static FileOutcome ToHtml(string inputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        string? tempPdf = null;
        try
        {
            var (document, slides) = LoadSelected(inputPath, options.PageRange, ct);
            outcome.Warnings.AddRange(document.Warnings);
            Directory.CreateDirectory(options.OutputDirectory);

            tempPdf = Path.Combine(Path.GetTempPath(), "PptHtml_" + Guid.NewGuid().ToString("N") + ".pdf");
            PptPdfRenderer.Render(document, slides, tempPdf, ct, null);

            string baseName = Path.GetFileNameWithoutExtension(inputPath);
            var sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html lang=\"zh-CN\">");
            sb.AppendLine("<head>");
            sb.AppendLine("<meta charset=\"utf-8\">");
            sb.AppendLine($"<title>{System.Net.WebUtility.HtmlEncode(baseName)}</title>");
            sb.AppendLine("<style>");
            sb.AppendLine("body{margin:0;padding:24px;background:#eceff1;font-family:'Microsoft YaHei','PingFang SC',Arial,sans-serif;}");
            sb.AppendLine(".slide{max-width:1100px;margin:0 auto 28px;background:#fff;padding:18px 18px 14px;box-shadow:0 2px 12px rgba(0,0,0,.14);border-radius:6px;}");
            sb.AppendLine(".slide .no{color:#90a4ae;font-size:12px;margin-bottom:8px;}");
            sb.AppendLine(".slide img{display:block;width:100%;height:auto;border:1px solid #e0e0e0;}");
            sb.AppendLine("</style>");
            sb.AppendLine("</head>");
            sb.AppendLine("<body>");

            for (int i = 0; i < slides.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                int slideNumber = slides[i].Number;
                using SKBitmap bitmap = PdfRenderService.RenderPageBitmap(tempPdf, i, 120);
                using SKImage image = SKImage.FromBitmap(bitmap);
                using SKData data = image.Encode(SKEncodedImageFormat.Png, 90);
                string base64 = Convert.ToBase64String(data.ToArray());
                sb.AppendLine("<section class=\"slide\">");
                sb.AppendLine($"<div class=\"no\">第 {slideNumber} 页</div>");
                sb.AppendLine($"<img alt=\"第 {slideNumber} 页\" src=\"data:image/png;base64,{base64}\">");
                sb.AppendLine("</section>");
                percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
            }

            sb.AppendLine("</body>");
            sb.AppendLine("</html>");

            string outPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, baseName + ".html");
            File.WriteAllText(outPath, sb.ToString(), new UTF8Encoding(false));
            outcome.OutputFiles.Add(outPath);
            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = Describe(ex);
        }
        finally
        {
            try
            {
                if (tempPdf is not null && File.Exists(tempPdf))
                    File.Delete(tempPdf);
            }
            catch
            {
                // 忽略临时文件清理失败
            }
        }
        return outcome;
    }

    public static FileOutcome ToWord(string inputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            var (document, slides) = LoadSelected(inputPath, options.PageRange, ct);
            outcome.Warnings.AddRange(document.Warnings);
            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + ".docx");

            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(outPath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new W.Document(new W.Body());
                W.Body body = mainPart.Document.Body!;
                int imageCounter = 0;

                for (int i = 0; i < slides.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    PptSlide slide = slides[i];
                    var orderedShapes = OrderedTextShapes(slide).Where(s => s.Kind != PptShapeKind.Picture).ToList();
                    PptShape? titleShape = orderedShapes.FirstOrDefault(s => s.IsTitle && s.Text is not null && s.Text.Paragraphs.Any(p => p.HasText));

                    bool hasRealContent = orderedShapes.Any(s =>
                        (s.Kind == PptShapeKind.Table && s.Rows is { Count: > 0 }) ||
                        (s.Text is not null && s.Text.Paragraphs.Any(p => p.HasText)));

                    if (!hasRealContent)
                    {
                        byte[] png = RenderSlidePng(document, slide, 150, ct);
                        using SKBitmap? bmp = SKBitmap.Decode(png);
                        if (bmp is not null)
                        {
                            imageCounter++;
                            PdfTextService.AddImageParagraph(body, mainPart, png, bmp.Width, bmp.Height, imageCounter);
                            outcome.Warnings.Add($"第 {slide.Number} 页没有文字内容，已作为图片插入 Word。");
                        }
                        if (i < slides.Count - 1)
                            body.Append(new W.Paragraph(new W.Run(new W.Text(""))));
                        percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
                        continue;
                    }

                    bool hasContent = false;
                    if (titleShape is null)
                    {
                        body.Append(MakeWordParagraph($"第 {slide.Number} 页", 15, true, false, 200, 80));
                        hasContent = true;
                    }

                    bool titleEmitted = false;
                    foreach (PptShape shape in orderedShapes)
                    {
                        ct.ThrowIfCancellationRequested();
                        if (shape.Kind == PptShapeKind.Table && shape.Rows is { Count: > 0 })
                        {
                            AppendWordTable(body, shape);
                            hasContent = true;
                            continue;
                        }
                        if (shape.Text is null)
                            continue;

                        foreach (PptParagraph paragraph in shape.Text.Paragraphs)
                        {
                            string text = paragraph.Text.Trim();
                            if (text.Length == 0)
                            {
                                body.Append(new W.Paragraph(new W.Run(new W.Text(""))));
                                continue;
                            }
                            PptRun? firstRun = paragraph.Runs.FirstOrDefault(r => r.Text.Length > 0 && r.Text != "\n");
                            bool heading = ReferenceEquals(shape, titleShape) && !titleEmitted;
                            double fontSize = Math.Clamp(firstRun?.FontSize ?? shape.Text.DefaultFontSize, 9, 30);
                            if (heading)
                            {
                                fontSize = Math.Clamp(Math.Max(fontSize, 18), 18, 30);
                                titleEmitted = true;
                            }
                            bool bold = heading || (firstRun?.Bold ?? false);
                            bool italic = firstRun?.Italic ?? false;
                            string textOut = (paragraph.IsBullet ? (paragraph.BulletChar ?? "•") + "  " : "") + text;
                            body.Append(MakeWordParagraph(
                                textOut,
                                fontSize,
                                bold,
                                italic,
                                heading ? 200 : 0,
                                heading ? 100 : 60));
                            hasContent = true;
                        }
                    }

                    foreach (PptShape pictureShape in slide.Shapes.Where(s => s.Kind == PptShapeKind.Picture && s.ImageBytes is { Length: > 0 }))
                    {
                        using SKBitmap? bmp = SKBitmap.Decode(pictureShape.ImageBytes);
                        if (bmp is null)
                            continue;
                        imageCounter++;
                        PdfTextService.AddImageParagraph(body, mainPart, pictureShape.ImageBytes!, bmp.Width, bmp.Height, imageCounter);
                        hasContent = true;
                    }

                    if (slide.Notes.Count > 0)
                    {
                        string notes = string.Join(" ", slide.Notes).Replace("\r", " ").Replace("\n", " ");
                        body.Append(MakeWordParagraph("备注：" + notes, 9.5, false, true, 120, 80, color: "666666"));
                        hasContent = true;
                    }

                    if (i < slides.Count - 1)
                        body.Append(new W.Paragraph(new W.Run(new W.Text(""))));

                    percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
                }
            }

            outcome.OutputFiles.Add(outPath);
            outcome.Success = true;
            percent?.Report(100);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = Describe(ex);
        }
        return outcome;
    }

    private static (PptDocument Document, List<PptSlide> Slides) LoadSelected(string inputPath, string? pageRange, CancellationToken ct)
    {
        EnsureSupported(inputPath);
        PptDocument document = PptxReader.Read(inputPath, ct);
        var selectedNumbers = PageRangeParser.Parse(pageRange, document.Slides.Count);
        return (document, selectedNumbers.Select(n => document.Slides[n - 1]).ToList());
    }

    private static void EnsureSupported(string path)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext == ".ppt")
            throw new NotSupportedException("不支持 .ppt 旧格式，请先用 PowerPoint 或 WPS 将文件另存为 .pptx 后再转换。");
        if (ext != ".pptx")
            throw new ArgumentException("当前功能仅支持 .pptx 文件（.ppt 旧格式请先另存为 .pptx）。");
    }

    private static IEnumerable<PptShape> OrderedTextShapes(PptSlide slide)
    {
        return slide.Shapes.Where(s => s.IsTitle).Concat(slide.Shapes.Where(s => !s.IsTitle));
    }

    private static List<string> ExtractSlideLines(PptSlide slide)
    {
        var lines = new List<string>();
        foreach (PptShape shape in OrderedTextShapes(slide))
        {
            if (shape.Kind == PptShapeKind.Table && shape.Rows is not null)
            {
                foreach (PptTableRow row in shape.Rows)
                {
                    var cells = row.Cells
                        .Select(c => c.Text.Replace("\r", " ").Replace("\n", " ").Trim())
                        .Where(t => t.Length > 0)
                        .ToList();
                    if (cells.Count > 0)
                        lines.Add(string.Join("\t", cells));
                }
                continue;
            }
            if (shape.Text is null)
                continue;
            foreach (PptParagraph paragraph in shape.Text.Paragraphs)
            {
                string text = paragraph.Text;
                if (text.Length == 0)
                {
                    lines.Add("");
                    continue;
                }
                string prefix = paragraph.IsBullet ? (paragraph.BulletChar ?? "•") + " " : "";
                lines.Add(prefix + text);
            }
        }
        while (lines.Count > 0 && lines[^1].Length == 0)
            lines.RemoveAt(lines.Count - 1);
        return lines;
    }

    private static W.Paragraph MakeWordParagraph(
        string text,
        double fontSizePt,
        bool bold,
        bool italic,
        int spaceBeforeTwips = 0,
        int spaceAfterTwips = 60,
        string? color = null)
    {
        var pPr = new W.ParagraphProperties();
        if (spaceBeforeTwips > 0 || spaceAfterTwips > 0)
        {
            pPr.Append(new W.SpacingBetweenLines
            {
                Before = spaceBeforeTwips.ToString(),
                After = spaceAfterTwips.ToString(),
                Line = "320",
                LineRule = W.LineSpacingRuleValues.Auto,
            });
        }

        var rPr = new W.RunProperties();
        rPr.Append(new W.RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", EastAsia = "Microsoft YaHei" });
        if (bold)
            rPr.Append(new W.Bold());
        if (italic)
            rPr.Append(new W.Italic());
        if (!string.IsNullOrEmpty(color))
            rPr.Append(new W.Color { Val = color });
        rPr.Append(new W.FontSize { Val = ((int)Math.Round(fontSizePt * 2)).ToString() });

        var run = new W.Run(rPr, new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return new W.Paragraph(pPr, run);
    }

    private static void AppendWordTable(W.Body body, PptShape shape)
    {
        if (shape.Rows is null || shape.Rows.Count == 0)
            return;
        int maxColumns = shape.Rows.Max(r => r.Cells.Sum(c => c.GridSpan));
        if (maxColumns <= 0)
            return;

        var table = new W.Table();
        var tableProperties = new W.TableProperties(
            new W.TableWidth { Width = "0", Type = W.TableWidthUnitValues.Auto },
            new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" },
                new W.RightBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4, Color = "999999" }));

        var grid = new W.TableGrid();
        for (int c = 0; c < maxColumns; c++)
            grid.Append(new W.GridColumn { Width = "2400" });
        table.Append(tableProperties, grid);

        foreach (PptTableRow row in shape.Rows)
        {
            var tableRow = new W.TableRow();
            foreach (PptTableCell cell in row.Cells)
            {
                var tableCell = new W.TableCell(new W.TableCellProperties(
                    new W.TableCellWidth { Width = (2400 * Math.Max(1, cell.GridSpan)).ToString(), Type = W.TableWidthUnitValues.Dxa }));

                string[] cellLines = cell.Text.Replace("\r", "").Split('\n');
                if (cellLines.Length == 0 || cellLines.All(l => l.Length == 0))
                    cellLines = new[] { "" };
                foreach (string line in cellLines)
                {
                    string? color = cell.TextColor is PptColor c ? $"{c.R:X2}{c.G:X2}{c.B:X2}" : null;
                    tableCell.Append(MakeWordParagraph(line, Math.Clamp(cell.FontSize, 9, 16), cell.Bold, false, 0, 20, color));
                }
                tableRow.Append(tableCell);
            }
            table.Append(tableRow);
        }

        body.Append(table);
        body.Append(new W.Paragraph());
    }

    private static byte[] RenderSlidePng(PptDocument document, PptSlide slide, int dpi, CancellationToken ct)
    {
        string tempPdf = Path.Combine(Path.GetTempPath(), "PptSlide_" + Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            PptPdfRenderer.Render(document, new[] { slide }, tempPdf, ct, null);
            return PdfRenderService.RenderPagePng(tempPdf, 0, dpi);
        }
        finally
        {
            try
            {
                if (File.Exists(tempPdf))
                    File.Delete(tempPdf);
            }
            catch
            {
                // 忽略临时文件清理失败
            }
        }
    }

    private sealed class InlineProgress : IProgress<int>
    {
        private readonly Action<int> _handler;
        public InlineProgress(Action<int> handler) => _handler = handler;
        public void Report(int value) => _handler(value);
    }

    private static string Describe(Exception ex) => ex switch
    {
        NotSupportedException => ex.Message,
        ArgumentException => ex.Message,
        InvalidOperationException => ex.Message,
        UnauthorizedAccessException => "没有权限读写文件：" + ex.Message,
        FileNotFoundException fnf => "找不到文件：" + fnf.FileName,
        IOException => "文件读写失败：" + ex.Message,
        _ => "处理 PPTX 文件失败：" + ex.Message,
    };
}

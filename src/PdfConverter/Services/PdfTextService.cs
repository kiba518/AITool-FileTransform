using System.Net;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PdfConverter.Models;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PdfConverter.Services;

public static class PdfTextService
{
    public static bool IsCjk(char c) =>
        (c >= 0x2E80 && c <= 0x9FFF) ||
        (c >= 0xF900 && c <= 0xFAFF) ||
        (c >= 0xFF00 && c <= 0xFFEF) ||
        (c >= 0x3000 && c <= 0x303F);

    /// <summary>按文字行与坐标提取指定页面；pageRange 为空表示全部页面。</summary>
    public static List<TextPage> ExtractPages(string pdfPath, string? pageRange, CancellationToken ct)
    {
        using UglyToad.PdfPig.PdfDocument document = UglyToad.PdfPig.PdfDocument.Open(pdfPath);
        var pageNumbers = PageRangeParser.Parse(pageRange, document.NumberOfPages);
        var result = new List<TextPage>(pageNumbers.Count);

        foreach (int number in pageNumbers)
        {
            ct.ThrowIfCancellationRequested();
            Page page = document.GetPage(number);
            result.Add(ExtractPage(page, number));
        }
        return result;
    }

    private static TextPage ExtractPage(Page page, int number)
    {
        var textPage = new TextPage { PageNumber = number, Width = page.Width, Height = page.Height };
        var words = new List<TextWord>();

        foreach (Word word in page.GetWords())
        {
            string wordText = CleanText(word.Text);
            if (string.IsNullOrWhiteSpace(wordText))
                continue;

            var box = word.BoundingBox;
            double fontSizeSum = 0;
            int fontSizeCount = 0;
            int boldCount = 0;
            int letterCount = 0;
            double colorR = 0, colorG = 0, colorB = 0;
            int colorCount = 0;

            foreach (Letter letter in word.Letters)
            {
                letterCount++;
                double size = letter.PointSize > 0.5 ? letter.PointSize : letter.FontSize;
                if (size > 0.5)
                {
                    fontSizeSum += size;
                    fontSizeCount++;
                }
                string fontName = letter.FontName ?? "";
                if (fontName.Contains("Bold", StringComparison.OrdinalIgnoreCase) ||
                    fontName.Contains("Black", StringComparison.OrdinalIgnoreCase) ||
                    fontName.Contains("Heavy", StringComparison.OrdinalIgnoreCase))
                {
                    boldCount++;
                }
                try
                {
                    if (letter.Color is not null)
                    {
                        var (r, g, b) = letter.Color.ToRGBValues();
                        colorR += Math.Clamp(r, 0, 1);
                        colorG += Math.Clamp(g, 0, 1);
                        colorB += Math.Clamp(b, 0, 1);
                        colorCount++;
                    }
                }
                catch
                {
                    // 忽略无法解析的颜色
                }
            }

            double fontSize = fontSizeCount > 0 ? fontSizeSum / fontSizeCount : Math.Max(6, box.Height * 0.8);
            if (fontSize < 2)
                fontSize = Math.Max(6, box.Height * 0.8);

            RgbColor wordColor = colorCount > 0
                ? new RgbColor(
                    (byte)Math.Clamp(Math.Round(colorR / colorCount * 255), 0, 255),
                    (byte)Math.Clamp(Math.Round(colorG / colorCount * 255), 0, 255),
                    (byte)Math.Clamp(Math.Round(colorB / colorCount * 255), 0, 255))
                : RgbColor.Black;

            words.Add(new TextWord
            {
                Text = wordText,
                Left = box.Left,
                Right = box.Right,
                Bottom = box.Bottom,
                Top = box.Top,
                FontSize = fontSize,
                IsBold = letterCount > 0 && boldCount * 2 >= letterCount,
                Color = wordColor,
            });
        }

        // PDF 坐标 Y 轴向上：CenterY 越大越靠上，先按 CenterY 降序排列
        var sorted = words
            .OrderByDescending(w => (w.Bottom + w.Top) / 2)
            .ThenBy(w => w.Left)
            .ToList();

        var lines = new List<TextLine>();
        foreach (TextWord word in sorted)
        {
            double center = (word.Bottom + word.Top) / 2;
            double height = Math.Max(1, word.Top - word.Bottom);

            TextLine? best = null;
            double bestDistance = double.MaxValue;
            for (int i = lines.Count - 1; i >= Math.Max(0, lines.Count - 6); i--)
            {
                TextLine candidate = lines[i];
                double tolerance = Math.Max(2.0, 0.55 * Math.Max(candidate.FontSize, height));
                double distance = Math.Abs(candidate.CenterY - center);
                if (distance <= tolerance && distance < bestDistance)
                {
                    best = candidate;
                    bestDistance = distance;
                }
            }

            if (best is null)
            {
                best = new TextLine { CenterY = center };
                lines.Add(best);
            }
            else
            {
                int count = best.Words.Count;
                best.CenterY = (best.CenterY * count + center) / (count + 1);
            }
            best.Words.Add(word);
        }

        foreach (TextLine line in lines.OrderByDescending(l => l.CenterY))
        {
            var ordered = line.Words.OrderBy(w => w.Left).ToList();
            var sb = new StringBuilder();
            TextWord? previous = null;
            double weightedSize = 0;
            int sizeWeight = 0;
            int boldWeight = 0;
            int totalWeight = 0;
            double colorWeightR = 0, colorWeightG = 0, colorWeightB = 0;

            foreach (TextWord word in ordered)
            {
                if (previous is not null)
                {
                    double gap = word.Left - previous.Right;
                    double fontSize = Math.Max(6, Math.Min(previous.FontSize, word.FontSize));
                    bool cjk = IsCjk(sb[^1]) || IsCjk(word.Text[0]);
                    if (cjk)
                    {
                        if (gap > fontSize * 0.8)
                            sb.Append(' ');
                    }
                    else if (gap > fontSize * 0.15)
                    {
                        sb.Append(' ');
                    }
                }
                sb.Append(word.Text);

                int weight = Math.Max(1, word.Text.Length);
                weightedSize += word.FontSize * weight;
                sizeWeight += weight;
                totalWeight += weight;
                if (word.IsBold)
                    boldWeight += weight;
                colorWeightR += word.Color.R * weight;
                colorWeightG += word.Color.G * weight;
                colorWeightB += word.Color.B * weight;
                previous = word;
            }

            string text = CleanText(sb.ToString()).Trim();
            if (text.Length == 0)
                continue;

            line.Text = text;
            line.Left = ordered[0].Left;
            line.Right = ordered[^1].Right;
            line.Bottom = ordered.Min(w => w.Bottom);
            line.Top = ordered.Max(w => w.Top);
            line.FontSize = sizeWeight > 0 ? weightedSize / sizeWeight : 11;
            line.IsBold = totalWeight > 0 && boldWeight * 2 >= totalWeight;
            line.Color = totalWeight > 0
                ? new RgbColor(
                    (byte)Math.Clamp(Math.Round(colorWeightR / totalWeight), 0, 255),
                    (byte)Math.Clamp(Math.Round(colorWeightG / totalWeight), 0, 255),
                    (byte)Math.Clamp(Math.Round(colorWeightB / totalWeight), 0, 255))
                : RgbColor.Black;
            line.Words.Clear();
            line.Words.AddRange(ordered);
            textPage.Lines.Add(line);
        }

        if (textPage.Lines.Count > 0)
        {
            double contentLeft = textPage.Lines.Min(l => l.Left);
            double contentRight = textPage.Lines.Max(l => l.Right);
            double pageWidth = textPage.Width > 10 ? textPage.Width : 595;
            foreach (TextLine line in textPage.Lines)
            {
                double width = line.Right - line.Left;
                double center = (line.Left + line.Right) / 2;
                if (width < pageWidth * 0.78 && Math.Abs(center - pageWidth / 2) < 14 && line.Left > contentLeft + 12)
                    line.Align = PdfLineAlign.Center;
                else if (Math.Abs(line.Right - contentRight) < 6 && line.Left > contentLeft + pageWidth * 0.22 && width < pageWidth * 0.85)
                    line.Align = PdfLineAlign.Right;
                else
                    line.Align = PdfLineAlign.Left;
            }
        }

        return textPage;
    }

    /// <summary>清除 XML 1.0 不允许的控制字符（如 NUL），避免写入 docx/xlsx 时失败。</summary>
    public static string CleanText(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return "";
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c == (char)9 || c == (char)10 || c == (char)13)
                sb.Append(c);
            else if (!char.IsControl(c) && c != (char)0xFFFE && c != (char)0xFFFF)
                sb.Append(c);
        }
        return sb.ToString();
    }

    private static double ComputeBodyFontSize(IEnumerable<TextPage> pages)
    {
        var samples = new List<(double size, int weight)>();
        foreach (TextPage page in pages)
        {
            foreach (TextLine line in page.Lines)
                samples.Add((Math.Round(line.FontSize, 1), Math.Max(1, line.Text.Length)));
        }
        if (samples.Count == 0)
            return 11.0;

        var grouped = samples
            .GroupBy(s => s.size)
            .Select(g => (size: g.Key, weight: g.Sum(x => x.weight)))
            .OrderBy(x => x.size)
            .ToList();

        int total = grouped.Sum(x => x.weight);
        int half = total / 2;
        int running = 0;
        foreach (var item in grouped)
        {
            running += item.weight;
            if (running >= half)
                return item.size;
        }
        return grouped[^1].size;
    }

    // ------------------------------------------------------------------ 文本

    public static FileOutcome ConvertToText(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            List<TextPage> pages = ExtractPages(pdfPath, options.PageRange, ct);
            var sb = new StringBuilder();
            bool anyText = false;
            for (int i = 0; i < pages.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                TextPage page = pages[i];
                if (page.HasText)
                    anyText = true;
                if (sb.Length > 0)
                    sb.AppendLine().AppendLine();
                foreach (TextLine line in page.Lines)
                    sb.AppendLine(line.Text);
                percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
            }

            if (!anyText)
                outcome.Warnings.Add("未检测到可提取的文字层（可能是扫描版 PDF，本工具不含 OCR）。");

            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(pdfPath) + ".txt");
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
            outcome.Error = PdfRenderService.DescribeError(ex);
        }
        return outcome;
    }

    // ------------------------------------------------------------------ HTML

    public static FileOutcome ConvertToHtml(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            int totalPages = PdfRenderService.GetPageCount(pdfPath);
            var pages = PageRangeParser.Parse(options.PageRange, totalPages);
            Directory.CreateDirectory(options.OutputDirectory);

            string baseName = Path.GetFileNameWithoutExtension(pdfPath);
            var sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html lang=\"zh-CN\">");
            sb.AppendLine("<head>");
            sb.AppendLine("<meta charset=\"utf-8\">");
            sb.AppendLine($"<title>{WebUtility.HtmlEncode(baseName)}</title>");
            sb.AppendLine("<style>");
            sb.AppendLine("body{margin:0;padding:24px;background:#eceff1;font-family:'Microsoft YaHei','PingFang SC',Arial,sans-serif;}");
            sb.AppendLine(".page{max-width:900px;margin:0 auto 28px;background:#fff;padding:18px 18px 14px;box-shadow:0 2px 12px rgba(0,0,0,.14);border-radius:6px;}");
            sb.AppendLine(".page .no{color:#90a4ae;font-size:12px;margin-bottom:8px;}");
            sb.AppendLine(".page img{display:block;width:100%;height:auto;border:1px solid #e0e0e0;}");
            sb.AppendLine("</style>");
            sb.AppendLine("</head>");
            sb.AppendLine("<body>");

            for (int i = 0; i < pages.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                int pageNumber = pages[i];
                byte[] png = PdfRenderService.RenderPagePng(pdfPath, pageNumber - 1, 144);
                string base64 = Convert.ToBase64String(png);
                sb.AppendLine("<section class=\"page\">");
                sb.AppendLine($"<div class=\"no\">第 {pageNumber} 页</div>");
                sb.AppendLine($"<img alt=\"第 {pageNumber} 页\" src=\"data:image/png;base64,{base64}\">");
                sb.AppendLine("</section>");
                percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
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
            outcome.Error = PdfRenderService.DescribeError(ex);
        }
        return outcome;
    }

    // ------------------------------------------------------------------ Word

    public static FileOutcome ConvertToWord(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            List<TextPage> pages = ExtractPages(pdfPath, options.PageRange, ct);
            double bodyFontSize = ComputeBodyFontSize(pages);

            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(pdfPath) + ".docx");

            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(outPath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new W.Document(new W.Body());
                W.Body body = mainPart.Document.Body!;

                int imageCounter = 0;
                for (int i = 0; i < pages.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    TextPage page = pages[i];

                    if (!page.HasText)
                    {
                        int pageNumber = page.PageNumber;
                        byte[] png = PdfRenderService.RenderPagePng(pdfPath, pageNumber - 1, 150);
                        using var bmp = SkiaSharp.SKBitmap.Decode(png);
                        if (bmp is null)
                            continue;
                        imageCounter++;
                        AddImageParagraph(body, mainPart, png, bmp.Width, bmp.Height, imageCounter);
                        outcome.Warnings.Add($"第 {pageNumber} 页没有文字层，已作为图片插入 Word。");
                        percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
                        continue;
                    }

                    var paragraphText = new StringBuilder();
                    TextLine? previousLine = null;
                    double paragraphFontSize = bodyFontSize;
                    bool paragraphBold = false;
                    RgbColor paragraphColor = RgbColor.Black;
                    PdfLineAlign paragraphAlign = PdfLineAlign.Left;

                    void FlushParagraph()
                    {
                        if (paragraphText.Length == 0)
                            return;
                        double size = paragraphFontSize;
                        bool bold = paragraphBold;
                        bool heading = size >= bodyFontSize * 1.35;
                        if (heading)
                            size = Math.Clamp(size * 1.05, 14, 28);
                        body.Append(MakeWordParagraph(
                            paragraphText.ToString(),
                            size,
                            bold,
                            false,
                            paragraphColor,
                            paragraphAlign,
                            heading));
                        paragraphText.Clear();
                    }

                    var lines = page.Lines;
                    int index = 0;
                    while (index < lines.Count)
                    {
                        TextLine line = lines[index];
                        var cells = SplitLineIntoCellPositions(line);
                        if (cells.Count >= 2)
                        {
                            var groupRows = new List<(List<PdfCellPos> Cells, bool Bold)> { (cells, line.IsBold) };
                            int j = index + 1;
                            while (j < lines.Count)
                            {
                                var nextCells = SplitLineIntoCellPositions(lines[j]);
                                if (nextCells.Count != cells.Count)
                                    break;
                                bool aligned = true;
                                for (int c = 0; c < cells.Count; c++)
                                {
                                    if (Math.Abs(nextCells[c].X - cells[c].X) > 35)
                                    {
                                        aligned = false;
                                        break;
                                    }
                                }
                                if (!aligned)
                                    break;
                                groupRows.Add((nextCells, lines[j].IsBold));
                                j++;
                            }
                            if (groupRows.Count >= 2)
                            {
                                FlushParagraph();
                                previousLine = null;
                                var tableRows = groupRows.Select(g => g.Cells.Select(c => c.Text).ToList()).ToList();
                                AppendWordTable(body, tableRows, groupRows[0].Bold);
                                index = j;
                                continue;
                            }
                        }

                        bool heading = line.FontSize >= bodyFontSize * 1.35;
                        bool startNew = previousLine is null;
                        if (!startNew)
                        {
                            if (heading || paragraphBold)
                            {
                                startNew = true;
                            }
                            else
                            {
                                double gap = previousLine!.Bottom - line.Top;
                                double tolerance = Math.Max(1.0, line.FontSize * 1.15);
                                if (gap > tolerance ||
                                    Math.Abs(line.FontSize - previousLine.FontSize) > Math.Max(1.5, line.FontSize * 0.25) ||
                                    line.IsBold != previousLine.IsBold ||
                                    line.Align != paragraphAlign ||
                                    ColorDistance(line.Color, paragraphColor) > 90 ||
                                    line.Left - previousLine.Left > Math.Max(8, line.FontSize * 1.2))
                                {
                                    startNew = true;
                                }
                            }
                        }

                        if (startNew)
                        {
                            FlushParagraph();
                            paragraphFontSize = line.FontSize;
                            paragraphBold = line.IsBold;
                            paragraphColor = line.Color;
                            paragraphAlign = line.Align;
                        }

                        if (paragraphText.Length > 0)
                            AppendJoined(paragraphText, line.Text);
                        else
                            paragraphText.Append(line.Text);

                        previousLine = line;

                        if (heading)
                        {
                            FlushParagraph();
                            previousLine = null;
                        }
                        index++;
                    }
                    FlushParagraph();

                    if (i < pages.Count - 1)
                        body.Append(new W.Paragraph(new W.Run(new W.Text(""))));

                    percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
                }

                if (pages.Count == 0)
                    body.Append(new W.Paragraph(new W.Run(new W.Text(""))));
            }

            outcome.OutputFiles.Add(outPath);
            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = PdfRenderService.DescribeError(ex);
        }
        return outcome;
    }

    private static int ColorDistance(RgbColor a, RgbColor b) =>
        Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B);

    private static W.Paragraph MakeWordParagraph(
        string text,
        double fontSizePt,
        bool bold,
        bool italic,
        RgbColor color,
        PdfLineAlign align,
        bool heading)
    {
        var pPr = new W.ParagraphProperties();
        pPr.Append(new W.SpacingBetweenLines
        {
            Before = heading ? "240" : "0",
            After = heading ? "120" : "80",
            Line = heading ? "320" : "340",
            LineRule = W.LineSpacingRuleValues.Auto,
        });
        if (align == PdfLineAlign.Center)
            pPr.Append(new W.Justification { Val = W.JustificationValues.Center });
        else if (align == PdfLineAlign.Right)
            pPr.Append(new W.Justification { Val = W.JustificationValues.Right });

        var rPr = new W.RunProperties();
        rPr.Append(new W.RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", EastAsia = "Microsoft YaHei" });
        if (bold)
            rPr.Append(new W.Bold());
        if (italic)
            rPr.Append(new W.Italic());
        string colorHex = $"{color.R:X2}{color.G:X2}{color.B:X2}";
        if (!colorHex.Equals("000000", StringComparison.OrdinalIgnoreCase))
            rPr.Append(new W.Color { Val = colorHex });
        rPr.Append(new W.FontSize { Val = ((int)Math.Round(fontSizePt * 2)).ToString() });

        var run = new W.Run(rPr, new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return new W.Paragraph(pPr, run);
    }

    private static void AppendWordTable(W.Body body, List<List<string>> rows, bool boldFirstRow)
    {
        if (rows.Count == 0)
            return;
        int maxColumns = rows.Max(r => r.Count);
        if (maxColumns == 0)
            return;

        int cellWidthDxa = Math.Max(1200, 9000 / maxColumns);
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
            grid.Append(new W.GridColumn { Width = cellWidthDxa.ToString() });
        table.Append(tableProperties, grid);

        for (int r = 0; r < rows.Count; r++)
        {
            var row = new W.TableRow();
            bool bold = boldFirstRow && r == 0;
            for (int c = 0; c < maxColumns; c++)
            {
                string cellText = c < rows[r].Count ? rows[r][c] : "";
                var cell = new W.TableCell(new W.TableCellProperties(
                    new W.TableCellWidth { Width = cellWidthDxa.ToString(), Type = W.TableWidthUnitValues.Dxa }));
                string[] cellLines = cellText.Replace("\r", "").Split('\n');
                if (cellLines.Length == 0)
                    cellLines = new[] { "" };
                foreach (string lineText in cellLines)
                {
                    cell.Append(MakeWordParagraph(lineText, 10, bold, false, RgbColor.Black, PdfLineAlign.Left, false));
                }
                row.Append(cell);
            }
            table.Append(row);
        }

        body.Append(table);
        body.Append(new W.Paragraph());
    }

    private sealed record PdfCellPos(string Text, double X, double Right, bool Bold);

    private static List<PdfCellPos> SplitLineIntoCellPositions(TextLine line)
    {
        var cells = new List<PdfCellPos>();
        var sb = new StringBuilder();
        TextWord? previous = null;
        double cellStart = 0;
        double cellRight = 0;
        int boldWeight = 0;
        int totalWeight = 0;
        double threshold = Math.Max(6.0, line.FontSize * 0.8);

        void Flush()
        {
            string text = sb.ToString().Trim();
            if (text.Length > 0)
                cells.Add(new PdfCellPos(text, cellStart, cellRight, totalWeight > 0 && boldWeight * 2 >= totalWeight));
            sb.Clear();
            boldWeight = 0;
            totalWeight = 0;
        }

        foreach (TextWord word in line.Words.OrderBy(w => w.Left))
        {
            if (previous is not null)
            {
                double gap = word.Left - previous.Right;
                if (gap > threshold)
                {
                    Flush();
                    cellStart = word.Left;
                }
                else if (gap > Math.Max(1.0, line.FontSize * 0.15))
                {
                    char last = sb.Length > 0 ? sb[^1] : ' ';
                    char first = word.Text.Length > 0 ? word.Text[0] : ' ';
                    if (!IsCjk(last) && !IsCjk(first))
                        sb.Append(' ');
                }
            }
            else
            {
                cellStart = word.Left;
            }
            sb.Append(word.Text);
            int weight = Math.Max(1, word.Text.Length);
            totalWeight += weight;
            if (word.IsBold)
                boldWeight += weight;
            cellRight = word.Right;
            previous = word;
        }
        Flush();
        return cells;
    }

    private static void AppendJoined(StringBuilder sb, string next)
    {
        if (sb.Length == 0)
        {
            sb.Append(next);
            return;
        }
        char last = sb[^1];
        char first = next[0];
        if (last == '-' && next.Length > 0 && char.IsLetter(first))
        {
            sb.Length--;
            sb.Append(next);
        }
        else if (IsCjk(last) || IsCjk(first))
        {
            sb.Append(next);
        }
        else
        {
            sb.Append(' ').Append(next);
        }
    }

    internal static void AddImageParagraph(W.Body body, MainDocumentPart mainPart, byte[] png, int pixelWidth, int pixelHeight, int index)
    {
        var imagePart = mainPart.AddImagePart(ImagePartType.Png);
        using (var ms = new MemoryStream(png))
            imagePart.FeedData(ms);
        string relationshipId = mainPart.GetIdOfPart(imagePart);

        const double maxWidthInches = 6.0;
        const double maxHeightInches = 8.5;
        double widthInches = maxWidthInches;
        double heightInches = widthInches * pixelHeight / Math.Max(1, pixelWidth);
        if (heightInches > maxHeightInches)
        {
            heightInches = maxHeightInches;
            widthInches = heightInches * pixelWidth / Math.Max(1, pixelHeight);
        }
        long cx = (long)Math.Round(widthInches * 914400);
        long cy = (long)Math.Round(heightInches * 914400);

        var drawing = new W.Drawing(
            new DW.Inline(
                new DW.Extent { Cx = cx, Cy = cy },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = (uint)index, Name = $"PageImage{index}" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new A.Picture(
                            new A.NonVisualPictureProperties(
                                new A.NonVisualDrawingProperties { Id = (uint)(index + 100), Name = $"PageImage{index}.png" },
                                new A.NonVisualPictureDrawingProperties()),
                            new A.BlipFill(
                                new A.Blip { Embed = relationshipId },
                                new A.Stretch(new A.FillRectangle())),
                            new A.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset { X = 0L, Y = 0L },
                                    new A.Extents { Cx = cx, Cy = cy }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U,
            });

        var paragraph = new W.Paragraph(new W.Run(drawing));
        paragraph.ParagraphProperties = new W.ParagraphProperties(new W.Justification { Val = W.JustificationValues.Center });
        body.Append(paragraph);
    }

    // ------------------------------------------------------------------ Excel

    public static FileOutcome ConvertToExcel(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            List<TextPage> pages = ExtractPages(pdfPath, options.PageRange, ct);
            bool anyText = pages.Any(p => p.HasText);
            if (!anyText)
                outcome.Warnings.Add("未检测到可提取的文字层（可能是扫描版 PDF，本工具不含 OCR）。");

            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(pdfPath) + ".xlsx");

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Create(outPath, SpreadsheetDocumentType.Workbook))
            {
                WorkbookPart workbookPart = spreadsheet.AddWorkbookPart();
                workbookPart.Workbook = new S.Workbook();
                WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();

                var columns = new S.Columns();
                for (uint c = 1; c <= 20; c++)
                    columns.Append(new S.Column { Min = c, Max = c, Width = 22, CustomWidth = true });

                var sheetData = new S.SheetData();
                worksheetPart.Worksheet = new S.Worksheet(columns, sheetData);

                // 先按页面内所有单元格的横向起点聚类出列位置，再对齐输出到同一列
                var perLineCells = new List<List<PdfCellPos>>();
                foreach (TextPage page in pages)
                {
                    foreach (TextLine line in page.Lines)
                    {
                        ct.ThrowIfCancellationRequested();
                        perLineCells.Add(SplitLineIntoCellPositions(line));
                    }
                }
                var allStarts = perLineCells.SelectMany(c => c).Select(c => c.X).OrderBy(x => x).ToList();
                var columnCenters = new List<double>();
                foreach (double x in allStarts)
                {
                    if (columnCenters.Count == 0 || x - columnCenters[^1] > 18)
                        columnCenters.Add(x);
                }

                uint rowIndex = 1;
                int processed = 0;
                int totalLines = Math.Max(1, perLineCells.Count);
                foreach (List<PdfCellPos> cells in perLineCells)
                {
                    ct.ThrowIfCancellationRequested();
                    var row = new S.Row { RowIndex = rowIndex };
                    var perColumn = new Dictionary<int, string>();
                    foreach (PdfCellPos cell in cells)
                    {
                        if (string.IsNullOrEmpty(cell.Text))
                            continue;
                        int bestColumn = 0;
                        double bestDistance = double.MaxValue;
                        for (int c = 0; c < columnCenters.Count; c++)
                        {
                            double distance = Math.Abs(cell.X - columnCenters[c]);
                            if (distance < bestDistance)
                            {
                                bestDistance = distance;
                                bestColumn = c;
                            }
                        }
                        if (perColumn.TryGetValue(bestColumn, out string? existing))
                            perColumn[bestColumn] = existing + " " + cell.Text;
                        else
                            perColumn[bestColumn] = cell.Text;
                    }

                    foreach (var pair in perColumn.OrderBy(p => p.Key))
                    {
                        var text = new S.Text(pair.Value) { Space = SpaceProcessingModeValues.Preserve };
                        row.Append(new S.Cell
                        {
                            CellReference = ColumnLetter(pair.Key + 1) + rowIndex,
                            DataType = S.CellValues.InlineString,
                            InlineString = new S.InlineString(text),
                        });
                    }
                    sheetData.Append(row);
                    rowIndex++;
                    processed++;
                    if (processed % 20 == 0)
                        percent?.Report((int)Math.Round(processed * 100.0 / totalLines));
                }

                var sheets = new S.Sheets();
                var sheet = new S.Sheet
                {
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                    SheetId = 1,
                    Name = "PDF内容",
                };
                sheets.Append(sheet);
                workbookPart.Workbook.Append(sheets);
                workbookPart.Workbook.Save();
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
            outcome.Error = PdfRenderService.DescribeError(ex);
        }
        return outcome;
    }

    private static List<string> SplitLineIntoColumns(TextLine line)
    {
        var columns = new List<string>();
        var sb = new StringBuilder();
        TextWord? previous = null;
        double threshold = Math.Max(5.0, line.FontSize * 0.8);

        foreach (TextWord word in line.Words.OrderBy(w => w.Left))
        {
            if (previous is not null)
            {
                double gap = word.Left - previous.Right;
                if (gap > threshold)
                {
                    columns.Add(sb.ToString().Trim());
                    sb.Clear();
                }
                else if (gap > Math.Max(1.0, line.FontSize * 0.15))
                {
                    char last = sb.Length > 0 ? sb[^1] : ' ';
                    char first = word.Text.Length > 0 ? word.Text[0] : ' ';
                    if (!IsCjk(last) && !IsCjk(first))
                        sb.Append(' ');
                }
            }
            sb.Append(word.Text);
            previous = word;
        }
        columns.Add(sb.ToString().Trim());
        return columns;
    }

    private static string ColumnLetter(int column)
    {
        var sb = new StringBuilder();
        while (column > 0)
        {
            int remainder = (column - 1) % 26;
            sb.Insert(0, (char)('A' + remainder));
            column = (column - 1) / 26;
        }
        return sb.ToString();
    }
}

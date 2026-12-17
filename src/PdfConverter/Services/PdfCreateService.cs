using System.Diagnostics;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfConverter.Models;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using SkiaSharp;

namespace PdfConverter.Services;

public enum PdfTextAlign
{
    Left,
    Center,
    Right,
}

/// <summary>基于 PDFsharp 的简易 A4 排版器，支持换行、分页、表格与代码块。</summary>
public sealed class PdfLayout : IDisposable
{
    public const double PageWidthPt = 595.28;
    public const double PageHeightPt = 841.89;
    private const double Margin = 56;

    private readonly PdfDocument _document = new();
    private readonly Dictionary<(double, XFontStyleEx, bool), XFont> _fontCache = new();
    private PdfPage _page = null!;
    private XGraphics _graphics = null!;
    private double _y;
    private bool _disposed;

    internal static readonly string BodyFamily = ResolveFamily("DengXian", "等线", "SimHei", "黑体", "Noto Sans SC", "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "Arial");
    internal static readonly string MonoFamily = ResolveFamily("Consolas", "Courier New", "SimHei", "黑体", "Arial");

    public double ContentWidth => PageWidthPt - Margin * 2;
    public double ContentLeft => Margin;
    public double ContentBottom => PageHeightPt - Margin;

    public PdfLayout(string title)
    {
        _document.Info.Title = title;
        _document.Info.Creator = "PDF 转换工具";
        NewPage();
    }

    private static string ResolveFamily(params string[] candidates)
    {
        try
        {
            var installed = System.Drawing.FontFamily.Families
                .Select(f => f.Name)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (string candidate in candidates)
            {
                if (installed.Contains(candidate))
                    return candidate;
            }
        }
        catch
        {
            // 字体枚举失败时退回默认字体名
        }
        return candidates[0];
    }

    private XFont GetFont(double size, XFontStyleEx style, bool mono)
    {
        size = Math.Round(size, 1);
        var key = (size, style, mono);
        if (!_fontCache.TryGetValue(key, out XFont? font))
        {
            font = new XFont(mono ? MonoFamily : BodyFamily, size, style, new XPdfFontOptions(PdfFontEncoding.Unicode));
            _fontCache[key] = font;
        }
        return font;
    }

    private void NewPage()
    {
        _graphics?.Dispose();
        _page = _document.AddPage();
        _page.Size = PdfSharp.PageSize.A4;
        _graphics = XGraphics.FromPdfPage(_page);
        _y = Margin;
    }

    private bool EnsureSpace(double needed)
    {
        if (_y + needed > ContentBottom)
        {
            NewPage();
            return false;
        }
        return true;
    }

    public void AddSpace(double points)
    {
        _y += points;
    }

    public void NewPageIfNeeded(double needed) => EnsureSpace(needed);

    public void DrawHorizontalLine()
    {
        EnsureSpace(12);
        _graphics.DrawLine(new XPen(XColor.FromArgb(190, 190, 190), 0.8), Margin, _y + 4, PageWidthPt - Margin, _y + 4);
        _y += 12;
    }

    public void DrawParagraph(
        string text,
        double fontSize = 11,
        bool bold = false,
        bool italic = false,
        bool mono = false,
        double indent = 0,
        double spaceBefore = 0,
        double spaceAfter = 4,
        double lineHeight = 1.55,
        XBrush? brush = null,
        PdfTextAlign align = PdfTextAlign.Left)
    {
        XFontStyleEx style = XFontStyleEx.Regular;
        if (bold && italic) style = XFontStyleEx.BoldItalic;
        else if (bold) style = XFontStyleEx.Bold;
        else if (italic) style = XFontStyleEx.Italic;

        XFont font = GetFont(fontSize, style, mono);
        double lineSpacing = fontSize * lineHeight;
        _y += spaceBefore;

        if (string.IsNullOrEmpty(text))
        {
            _y += lineSpacing * 0.8;
            return;
        }

        double maxWidth = Math.Max(40, ContentWidth - indent);
        List<string> lines = WrapText(text, font, maxWidth);
        foreach (string line in lines)
        {
            EnsureSpace(lineSpacing);
            double x = Margin + indent;
            if (align != PdfTextAlign.Left && line.Length > 0)
            {
                double lineWidth = _graphics.MeasureString(line, font).Width;
                if (align == PdfTextAlign.Center)
                    x += Math.Max(0, (maxWidth - lineWidth) / 2);
                else
                    x += Math.Max(0, maxWidth - lineWidth);
            }
            _graphics.DrawString(line, font, brush ?? XBrushes.Black, new XPoint(x, _y), XStringFormats.TopLeft);
            _y += lineSpacing;
        }
        _y += spaceAfter;
    }

    public void DrawCodeBlock(IReadOnlyList<string> codeLines, double fontSize = 9.5)
    {
        if (codeLines.Count == 0)
            return;

        XFont font = GetFont(fontSize, XFontStyleEx.Regular, mono: true);
        double lineSpacing = fontSize * 1.45;
        var wrapped = new List<string>();
        foreach (string source in codeLines)
            wrapped.AddRange(WrapText(source, font, ContentWidth - 24));
        if (wrapped.Count == 0)
            wrapped.Add("");

        const double padding = 6;
        double blockHeight = wrapped.Count * lineSpacing + padding * 2;

        // 跨页时按页切分绘制
        int index = 0;
        while (index < wrapped.Count)
        {
            int linesPerPage = Math.Max(1, (int)Math.Floor((ContentBottom - _y - padding * 2) / lineSpacing));
            if (linesPerPage < 2 && _y > Margin + 0.1)
            {
                NewPage();
                linesPerPage = Math.Max(1, (int)Math.Floor((ContentBottom - _y - padding * 2) / lineSpacing));
            }
            int take = Math.Min(linesPerPage, wrapped.Count - index);
            double height = take * lineSpacing + padding * 2;
            _graphics.DrawRectangle(new XSolidBrush(XColor.FromArgb(245, 246, 248)), Margin, _y, ContentWidth, height);
            _graphics.DrawRectangle(new XPen(XColor.FromArgb(225, 228, 232), 0.6), Margin, _y, ContentWidth, height);
            _y += padding;
            for (int i = 0; i < take; i++)
            {
                _graphics.DrawString(wrapped[index + i], font, XBrushes.Black, new XPoint(Margin + 12, _y), XStringFormats.TopLeft);
                _y += lineSpacing;
            }
            _y += padding + 2;
            index += take;
            if (index < wrapped.Count)
                NewPage();
        }
        _y += 6;
    }

    public void DrawTable(IReadOnlyList<IReadOnlyList<string>> rows, double fontSize = 10, bool boldFirstRow = false)
    {
        if (rows.Count == 0)
            return;
        int columnCount = rows.Max(r => r.Count);
        if (columnCount == 0)
            return;

        var weights = new double[columnCount];
        for (int c = 0; c < columnCount; c++)
        {
            int maxLength = 4;
            foreach (var row in rows)
            {
                if (c < row.Count)
                    maxLength = Math.Max(maxLength, row[c].Replace("\n", " ").Length);
            }
            weights[c] = Math.Clamp(maxLength, 6, 40);
        }
        double weightSum = weights.Sum();
        var widths = weights.Select(w => ContentWidth * w / weightSum).ToArray();

        XFont normalFont = GetFont(fontSize, XFontStyleEx.Regular, false);
        XFont boldFont = GetFont(fontSize, XFontStyleEx.Bold, false);
        double lineSpacing = fontSize * 1.45;
        const double padding = 4;

        var borderPen = new XPen(XColor.FromArgb(120, 120, 120), 0.7);

        for (int r = 0; r < rows.Count; r++)
        {
            bool bold = boldFirstRow && r == 0;
            XFont font = bold ? boldFont : normalFont;
            var cellLines = new List<List<string>>();
            int maxLines = 1;
            for (int c = 0; c < columnCount; c++)
            {
                string cell = c < rows[r].Count ? rows[r][c] : "";
                List<string> lines = WrapText(cell, font, Math.Max(20, widths[c] - padding * 2));
                cellLines.Add(lines);
                maxLines = Math.Max(maxLines, lines.Count);
            }
            double rowHeight = maxLines * lineSpacing + padding * 2;
            if (!EnsureSpace(rowHeight))
            {
                // 换页后重新计算一次位置
            }

            double x = Margin;
            for (int c = 0; c < columnCount; c++)
            {
                double w = widths[c];
                if (bold)
                    _graphics.DrawRectangle(new XSolidBrush(XColor.FromArgb(238, 241, 245)), x, _y, w, rowHeight);
                _graphics.DrawRectangle(borderPen, x, _y, w, rowHeight);
                double ty = _y + padding;
                foreach (string line in cellLines[c])
                {
                    if (line.Length > 0)
                        _graphics.DrawString(line, font, XBrushes.Black, new XPoint(x + padding, ty), XStringFormats.TopLeft);
                    ty += lineSpacing;
                }
                x += w;
            }
            _y += rowHeight;
        }
        _y += 8;
    }

    private List<string> WrapText(string text, XFont font, double maxWidth)
    {
        var result = new List<string>();
        foreach (string rawLine in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
        {
            if (rawLine.Length == 0)
            {
                result.Add("");
                continue;
            }

            var current = new StringBuilder();
            double currentWidth = 0;
            foreach (char ch in rawLine)
            {
                double charWidth = _graphics.MeasureString(ch.ToString(), font).Width;
                if (currentWidth + charWidth > maxWidth && current.Length > 0)
                {
                    if (ch == ' ')
                    {
                        result.Add(current.ToString());
                        current.Clear();
                        currentWidth = 0;
                        continue;
                    }
                    int keep = FindBreakIndex(current);
                    if (keep > 0)
                    {
                        string carry = current.ToString(keep, current.Length - keep).TrimStart();
                        result.Add(current.ToString(0, keep).TrimEnd());
                        current.Clear();
                        current.Append(carry);
                        currentWidth = _graphics.MeasureString(current.ToString(), font).Width;
                    }
                    else
                    {
                        result.Add(current.ToString());
                        current.Clear();
                        currentWidth = 0;
                    }
                }
                current.Append(ch);
                currentWidth += charWidth;
            }
            if (current.Length > 0)
                result.Add(current.ToString().TrimEnd());
        }
        if (result.Count == 0)
            result.Add("");
        return result;
    }

    private static int FindBreakIndex(StringBuilder sb)
    {
        for (int i = sb.Length - 1; i > 0; i--)
        {
            if (sb[i] == ' ')
                return i;
        }
        for (int i = sb.Length - 1; i > 0; i--)
        {
            if (PdfTextService.IsCjk(sb[i]) || PdfTextService.IsCjk(sb[i - 1]))
                return i;
        }
        return -1;
    }

    public void Save(string outputPath)
    {
        _graphics?.Dispose();
        _document.Save(outputPath);
        _document.Close();
        _disposed = true;
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _graphics?.Dispose();
        _document.Close();
        _disposed = true;
    }
}

public static class PdfCreateService
{
    // ------------------------------------------------------------------ 图片 → PDF

    public static FileOutcome ImagesToPdf(
        IReadOnlyList<string> imagePaths,
        string outputPath,
        CancellationToken ct,
        IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = string.Join("; ", imagePaths) };
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
            var streams = new List<MemoryStream>();
            using (var document = new PdfDocument())
            {
                document.Info.Creator = "PDF 转换工具";
                for (int i = 0; i < imagePaths.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    EncodeImageForPdf(imagePaths[i], out byte[] bytes, out int width, out int height);
                    var ms = new MemoryStream(bytes);
                    streams.Add(ms);
                    using XImage image = XImage.FromStream(ms);

                    PdfPage page = document.AddPage();
                    page.Size = PdfSharp.PageSize.A4;
                    if (width > height)
                        page.Orientation = PageOrientation.Landscape;

                    using XGraphics gfx = XGraphics.FromPdfPage(page);
                    double pageWidth = page.Width.Point;
                    double pageHeight = page.Height.Point;
                    const double margin = 24;
                    double availW = pageWidth - margin * 2;
                    double availH = pageHeight - margin * 2;
                    double scale = Math.Min(availW / Math.Max(1, width), availH / Math.Max(1, height));
                    double drawW = width * scale;
                    double drawH = height * scale;
                    double x = (pageWidth - drawW) / 2;
                    double y = (pageHeight - drawH) / 2;
                    gfx.DrawImage(image, x, y, drawW, drawH);

                    percent?.Report((int)Math.Round((i + 1) * 100.0 / imagePaths.Count));
                }
                document.Save(outputPath);
            }
            foreach (MemoryStream ms in streams)
                ms.Dispose();

            outcome.OutputFiles.Add(outputPath);
            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = DescribeError(ex);
        }
        return outcome;
    }

    private static void EncodeImageForPdf(string imagePath, out byte[] bytes, out int width, out int height)
    {
        try
        {
            using SKBitmap? bitmap = SKBitmap.Decode(imagePath);
            if (bitmap is not null)
            {
                width = bitmap.Width;
                height = bitmap.Height;
                using SKImage image = SKImage.FromBitmap(bitmap);
                bool opaque = bitmap.AlphaType == SKAlphaType.Opaque;
                using SKData data = opaque
                    ? image.Encode(SKEncodedImageFormat.Jpeg, 88)
                    : image.Encode(SKEncodedImageFormat.Png, 100);
                bytes = data.ToArray();
                return;
            }
        }
        catch
        {
            // 交给 GDI+ 回退处理（例如 TIFF）
        }

        try
        {
            using System.Drawing.Image image = System.Drawing.Image.FromFile(imagePath);
            width = image.Width;
            height = image.Height;
            using var ms = new MemoryStream();
            image.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            bytes = ms.ToArray();
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException($"无法读取图片 {Path.GetFileName(imagePath)}：{ex.Message}", ex);
        }
    }

    // ------------------------------------------------------------------ 文本 / Markdown → PDF

    public static FileOutcome TextToPdf(string inputPath, string outputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
            string text = File.ReadAllText(inputPath);
            using (var layout = new PdfLayout(Path.GetFileNameWithoutExtension(inputPath)))
            {
                string ext = Path.GetExtension(inputPath).ToLowerInvariant();
                if (ext is ".md" or ".markdown")
                    RenderMarkdown(layout, text, ct, percent);
                else
                    RenderPlainText(layout, text, ct, percent);
                layout.Save(outputPath);
            }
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
            outcome.Error = DescribeError(ex);
        }
        return outcome;
    }

    internal static void RenderPlainText(PdfLayout layout, string text, CancellationToken ct, IProgress<int>? percent)
    {
        string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
        string[] lines = normalized.Split('\n');
        int total = Math.Max(1, lines.Length);
        for (int i = 0; i < lines.Length; i++)
        {
            if (i % 20 == 0)
            {
                ct.ThrowIfCancellationRequested();
                percent?.Report(10 + (int)Math.Round(i * 80.0 / total));
            }
            string line = lines[i].Replace("\t", "    ");
            if (line.Trim().Length == 0)
            {
                layout.AddSpace(10);
            }
            else
            {
                layout.DrawParagraph(line, 11, spaceAfter: 4, lineHeight: 1.6);
            }
        }
        percent?.Report(95);
    }

    internal static void RenderMarkdown(PdfLayout layout, string markdown, CancellationToken ct, IProgress<int>? percent)
    {
        string normalized = markdown.Replace("\r\n", "\n").Replace('\r', '\n');
        string[] lines = normalized.Split('\n');
        bool inCode = false;
        var codeLines = new List<string>();
        var paragraph = new StringBuilder();

        void FlushParagraph()
        {
            if (paragraph.Length == 0)
                return;
            layout.DrawParagraph(StripInlineMarkdown(paragraph.ToString().Trim()), 11, spaceAfter: 8, lineHeight: 1.65);
            paragraph.Clear();
        }

        for (int i = 0; i < lines.Length; i++)
        {
            if (i % 20 == 0)
            {
                ct.ThrowIfCancellationRequested();
                percent?.Report(10 + (int)Math.Round(i * 80.0 / Math.Max(1, lines.Length)));
            }

            string line = lines[i];
            string trimmed = line.Trim();

            if (trimmed.StartsWith("```"))
            {
                FlushParagraph();
                if (!inCode)
                {
                    inCode = true;
                    codeLines.Clear();
                }
                else
                {
                    inCode = false;
                    layout.DrawCodeBlock(codeLines);
                    codeLines.Clear();
                }
                continue;
            }
            if (inCode)
            {
                codeLines.Add(line.Replace("\t", "    "));
                continue;
            }

            if (trimmed.Length == 0)
            {
                FlushParagraph();
                continue;
            }

            if (trimmed is "---" or "***" or "___")
            {
                FlushParagraph();
                layout.DrawHorizontalLine();
                continue;
            }

            int level = 0;
            while (level < trimmed.Length && trimmed[level] == '#')
                level++;
            if (level is >= 1 and <= 6 && level < trimmed.Length && trimmed[level] == ' ')
            {
                FlushParagraph();
                double size = level switch
                {
                    1 => 22,
                    2 => 18,
                    3 => 15,
                    4 => 13,
                    _ => 12,
                };
                layout.DrawParagraph(
                    StripInlineMarkdown(trimmed[(level + 1)..].Trim()),
                    size,
                    bold: true,
                    spaceBefore: level <= 2 ? 12 : 8,
                    spaceAfter: level <= 2 ? 8 : 5,
                    lineHeight: 1.4);
                continue;
            }

            if (trimmed.StartsWith(">"))
            {
                FlushParagraph();
                string quote = StripInlineMarkdown(trimmed.TrimStart('>').Trim());
                layout.DrawParagraph(quote, 11, italic: true, indent: 16, spaceAfter: 6, brush: XBrushes.DimGray);
                continue;
            }

            if (trimmed.StartsWith("- ") || trimmed.StartsWith("* ") || trimmed.StartsWith("+ "))
            {
                FlushParagraph();
                string item = StripInlineMarkdown(trimmed[2..].Trim());
                layout.DrawParagraph("•  " + item, 11, indent: 18, spaceAfter: 4, lineHeight: 1.55);
                continue;
            }

            Match numbered = Regex.Match(trimmed, @"^(\d+)[.)]\s+(.*)$");
            if (numbered.Success)
            {
                FlushParagraph();
                string item = StripInlineMarkdown(numbered.Groups[2].Value.Trim());
                layout.DrawParagraph($"{numbered.Groups[1].Value}.  {item}", 11, indent: 18, spaceAfter: 4, lineHeight: 1.55);
                continue;
            }

            if (paragraph.Length == 0)
                paragraph.Append(trimmed);
            else
                paragraph.Append(JoinWrap(paragraph.ToString(), trimmed));
        }

        if (inCode && codeLines.Count > 0)
            layout.DrawCodeBlock(codeLines);
        FlushParagraph();
        percent?.Report(95);
    }

    private static string JoinWrap(string previous, string next)
    {
        if (previous.Length == 0)
            return next;
        char last = previous[^1];
        char first = next[0];
        if (PdfTextService.IsCjk(last) || PdfTextService.IsCjk(first))
            return next;
        return " " + next;
    }

    private static string StripInlineMarkdown(string text)
    {
        if (string.IsNullOrEmpty(text))
            return text;
        // 图片 ![alt](url) -> [图片: alt]
        text = Regex.Replace(text, @"!\[([^\]]*)\]\(([^)]*)\)", m =>
            string.IsNullOrWhiteSpace(m.Groups[1].Value) ? "[图片]" : $"[图片: {m.Groups[1].Value}]");
        // 链接 [text](url) -> text (url)
        text = Regex.Replace(text, @"\[([^\]]+)\]\(([^)]+)\)", "$1 ($2)");
        // 行内代码、粗体、斜体、删除线
        text = Regex.Replace(text, @"`([^`]*)`", "$1");
        text = Regex.Replace(text, @"\*\*([^*]+)\*\*", "$1");
        text = Regex.Replace(text, @"__([^_]+)__", "$1");
        text = Regex.Replace(text, @"(?<!\*)\*([^*\n]+)\*(?!\*)", "$1");
        text = Regex.Replace(text, @"~~([^~]+)~~", "$1");
        return text;
    }

    // ------------------------------------------------------------------ Word (.docx) → PDF

    public static FileOutcome DocxToPdf(string inputPath, string outputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            if (Path.GetExtension(inputPath).Equals(".doc", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("不支持 .doc 旧格式，请先用 Word 将其另存为 .docx 后再转换。");

            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);

            using (WordprocessingDocument wordDocument = WordprocessingDocument.Open(inputPath, false))
            {
                Body? body = wordDocument.MainDocumentPart?.Document?.Body;
                if (body is null)
                    throw new InvalidOperationException("无法读取 Word 文档内容，文件可能已损坏或不是有效的 .docx 文件。");

                if (body.Descendants<Drawing>().Any())
                    outcome.Warnings.Add("Word 文档中的图片未还原，仅转换了文字与表格。");

                using var layout = new PdfLayout(Path.GetFileNameWithoutExtension(inputPath));
                var children = body.ChildElements.ToList();
                int total = Math.Max(1, children.Count);
                for (int i = 0; i < children.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    OpenXmlElement child = children[i];
                    if (child is Paragraph paragraph)
                    {
                        RenderWordParagraph(layout, paragraph);
                    }
                    else if (child is Table table)
                    {
                        RenderWordTable(layout, table);
                    }
                    if (i % 5 == 0)
                        percent?.Report(10 + (int)Math.Round(i * 80.0 / total));
                }
                layout.Save(outputPath);
            }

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
            outcome.Error = DescribeError(ex);
        }
        return outcome;
    }

    private static string CollectParagraphText(Paragraph paragraph)
    {
        var sb = new StringBuilder();
        foreach (OpenXmlElement element in paragraph.Descendants())
        {
            switch (element)
            {
                case Text text:
                    sb.Append(text.Text);
                    break;
                case TabChar:
                    sb.Append("    ");
                    break;
                case Break:
                    sb.Append('\n');
                    break;
            }
        }
        return sb.ToString();
    }

    private static bool IsOn(OpenXmlElement? element)
    {
        if (element is null)
            return false;
        string xml = element.OuterXml;
        return !xml.Contains("w:val=\"0\"", StringComparison.OrdinalIgnoreCase) &&
               !xml.Contains("w:val=\"false\"", StringComparison.OrdinalIgnoreCase);
    }

    private static void RenderWordParagraph(PdfLayout layout, Paragraph paragraph)
    {
        string text = CollectParagraphText(paragraph).Trim();
        ParagraphProperties? pPr = paragraph.ParagraphProperties;
        string styleId = pPr?.ParagraphStyleId?.Val?.ToString() ?? "";

        bool isHeadingStyle = styleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) || styleId.Equals("Title", StringComparison.OrdinalIgnoreCase);
        int headingLevel = 0;
        if (isHeadingStyle && styleId.Length > 7 && char.IsDigit(styleId[^1]))
            headingLevel = styleId[^1] - '0';
        else if (styleId.Equals("Title", StringComparison.OrdinalIgnoreCase))
            headingLevel = 1;

        if (text.Length == 0)
        {
            layout.AddSpace(10);
            return;
        }

        // 去掉多余换行，仅保留一个空格
        text = text.Replace("\n", " ").Trim();

        Run? firstRun = paragraph.Elements<Run>().FirstOrDefault(r => r.Elements<Text>().Any());
        RunProperties? rPr = firstRun?.RunProperties;
        bool bold = isHeadingStyle || IsOn(rPr?.Bold);
        bool italic = IsOn(rPr?.Italic);

        double fontSize = 11;
        string sizeAttr = rPr?.FontSize?.Val?.ToString() ?? "";
        if (double.TryParse(sizeAttr, out double halfPoints) && halfPoints > 0)
            fontSize = Math.Clamp(halfPoints / 2.0, 6, 72);

        if (isHeadingStyle)
        {
            fontSize = headingLevel switch
            {
                1 => 20,
                2 => 17,
                3 => 15,
                4 => 13.5,
                _ => 12.5,
            };
            bold = true;
        }

        PdfTextAlign align = PdfTextAlign.Left;
        string justification = pPr?.Justification?.Val?.ToString() ?? "";
        if (justification.Equals("center", StringComparison.OrdinalIgnoreCase))
            align = PdfTextAlign.Center;
        else if (justification.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                 justification.Equals("end", StringComparison.OrdinalIgnoreCase))
            align = PdfTextAlign.Right;

        bool isList = pPr?.NumberingProperties is not null;
        double indent = 0;
        if (isList)
        {
            indent = 18;
            text = "•  " + text;
        }

        double spaceBefore = isHeadingStyle ? 10 : (isList ? 0 : 4);
        double spaceAfter = isHeadingStyle ? 6 : 5;
        double lineHeight = isHeadingStyle ? 1.4 : 1.55;

        layout.DrawParagraph(text, fontSize, bold, italic, false, indent, spaceBefore, spaceAfter, lineHeight, align: align);
    }

    private static void RenderWordTable(PdfLayout layout, Table table)
    {
        var rows = new List<List<string>>();
        foreach (TableRow row in table.Elements<TableRow>())
        {
            var cells = new List<string>();
            foreach (TableCell cell in row.Elements<TableCell>())
            {
                var cellTexts = new List<string>();
                foreach (Paragraph paragraph in cell.Elements<Paragraph>())
                {
                    string text = CollectParagraphText(paragraph).Trim();
                    if (text.Length > 0)
                        cellTexts.Add(text);
                }
                cells.Add(string.Join("\n", cellTexts));
            }
            rows.Add(cells);
        }
        if (rows.Count > 0)
            layout.DrawTable(rows, 10, boldFirstRow: false);
    }

    // ------------------------------------------------------------------ HTML → PDF

    public static FileOutcome HtmlToPdf(string inputPath, string outputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
            string? edge = FindEdge();
            bool printed = false;

            if (edge is not null)
            {
                string tempDir = Path.Combine(Path.GetTempPath(), "PdfConverterEdge_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDir);
                try
                {
                    string uri = new Uri(Path.GetFullPath(inputPath)).AbsoluteUri;
                    var psi = new ProcessStartInfo
                    {
                        FileName = edge,
                        UseShellExecute = false,
                        CreateNoWindow = true,
                    };
                    psi.ArgumentList.Add("--headless=new");
                    psi.ArgumentList.Add("--disable-gpu");
                    psi.ArgumentList.Add("--no-first-run");
                    psi.ArgumentList.Add("--no-default-browser-check");
                    psi.ArgumentList.Add("--disable-extensions");
                    psi.ArgumentList.Add("--no-pdf-header-footer");
                    psi.ArgumentList.Add("--user-data-dir=" + tempDir);
                    psi.ArgumentList.Add("--print-to-pdf=" + Path.GetFullPath(outputPath));
                    psi.ArgumentList.Add(uri);

                    using Process? process = Process.Start(psi);
                    if (process is not null)
                    {
                        int elapsed = 0;
                        while (true)
                        {
                            if (process.WaitForExit(200))
                                break;
                            if (ct.IsCancellationRequested)
                            {
                                try { process.Kill(entireProcessTree: true); } catch { }
                                throw new OperationCanceledException(ct);
                            }
                            elapsed += 200;
                            if (elapsed >= 60000)
                            {
                                try { process.Kill(entireProcessTree: true); } catch { }
                                break;
                            }
                        }
                        if (process.HasExited && process.ExitCode == 0 &&
                            File.Exists(outputPath) && new FileInfo(outputPath).Length > 0)
                        {
                            printed = true;
                        }
                    }
                }
                finally
                {
                    try { Directory.Delete(tempDir, recursive: true); } catch { }
                }
            }

            if (printed)
            {
                outcome.OutputFiles.Add(outputPath);
                outcome.Success = true;
                percent?.Report(100);
                return outcome;
            }

            if (File.Exists(outputPath))
            {
                try { File.Delete(outputPath); } catch { }
            }

            outcome.Warnings.Add(edge is null
                ? "未找到 Microsoft Edge 浏览器，已回退为纯文本排版的 PDF。"
                : "Edge 打印失败，已回退为纯文本排版的 PDF。");

            string html = File.ReadAllText(inputPath);
            string plain = StripHtml(html);
            using (var layout = new PdfLayout(Path.GetFileNameWithoutExtension(inputPath)))
            {
                RenderPlainText(layout, plain, ct, percent);
                layout.Save(outputPath);
            }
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
            outcome.Error = DescribeError(ex);
        }
        return outcome;
    }

    private static string? FindEdge()
    {
        var candidates = new List<string>();
        string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

        if (!string.IsNullOrEmpty(programFilesX86))
            candidates.Add(Path.Combine(programFilesX86, "Microsoft", "Edge", "Application", "msedge.exe"));
        if (!string.IsNullOrEmpty(programFiles))
            candidates.Add(Path.Combine(programFiles, "Microsoft", "Edge", "Application", "msedge.exe"));
        if (!string.IsNullOrEmpty(localAppData))
            candidates.Add(Path.Combine(localAppData, "Microsoft", "Edge", "Application", "msedge.exe"));

        return candidates.FirstOrDefault(File.Exists);
    }

    private static string StripHtml(string html)
    {
        html = Regex.Replace(html, @"<script[\s\S]*?</script>", " ", RegexOptions.IgnoreCase);
        html = Regex.Replace(html, @"<style[\s\S]*?</style>", " ", RegexOptions.IgnoreCase);
        html = Regex.Replace(html, @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
        html = Regex.Replace(html, @"</(p|div|h[1-6]|li|tr|section|article|header|footer)>", "\n", RegexOptions.IgnoreCase);
        html = Regex.Replace(html, @"<[^>]+>", " ");
        html = WebUtility.HtmlDecode(html);
        var lines = html.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var result = new StringBuilder();
        foreach (string line in lines)
        {
            string cleaned = Regex.Replace(line, @"[ \t]+", " ").Trim();
            if (cleaned.Length > 0)
                result.AppendLine(cleaned);
            else
                result.AppendLine();
        }
        return result.ToString();
    }

    private static string DescribeError(Exception ex) => ex switch
    {
        NotSupportedException => ex.Message,
        ArgumentException => ex.Message,
        InvalidOperationException => ex.Message,
        UnauthorizedAccessException => "没有权限读写文件：" + ex.Message,
        FileNotFoundException fnf => "找不到文件：" + fnf.FileName,
        IOException => "文件读写失败：" + ex.Message,
        _ => ex.Message,
    };
}

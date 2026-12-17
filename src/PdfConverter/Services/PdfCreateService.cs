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

public sealed class PdfTextSpan
{
    public string Text { get; set; } = "";
    public double FontSize { get; set; } = 11;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Mono { get; set; }
    public XColor Color { get; set; } = XColor.FromArgb(0, 0, 0);
    public string? FontFamily { get; set; }
}

public sealed class PdfCell
{
    public string Text { get; set; } = "";
    public int ColSpan { get; set; } = 1;
    public XColor? Fill { get; set; }
    public bool Bold { get; set; }
    public double FontSize { get; set; } = 10;
    public XColor Color { get; set; } = XColor.FromArgb(0, 0, 0);
    public string? FontFamily { get; set; }
    public PdfTextAlign Align { get; set; } = PdfTextAlign.Left;
}

/// <summary>基于 PDFsharp 的简易 A4 排版器，支持换行、分页、表格与代码块。</summary>
public sealed class PdfLayout : IDisposable
{
    public const double PageWidthPt = 595.28;
    public const double PageHeightPt = 841.89;
    private const double Margin = 56;

    private readonly PdfDocument _document = new();
    private readonly Dictionary<(double, XFontStyleEx, bool, string?), XFont> _fontCache = new();
    private PdfPage _page = null!;
    private XGraphics _graphics = null!;
    private double _y;
    private bool _disposed;

    internal static readonly string BodyFamily = ResolveFamily("DengXian", "等线", "SimHei", "黑体", "Noto Sans SC", "Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "Arial");
    internal static readonly string MonoFamily = ResolveFamily("Consolas", "Courier New", "SimHei", "黑体", "Arial");

    public double ContentWidth => PageWidthPt - Margin * 2;
    public double ContentLeft => Margin;
    public double ContentBottom => PageHeightPt - Margin;
    public double ContentHeight => PageHeightPt - Margin * 2;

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

    private XFont GetFont(double size, XFontStyleEx style, bool mono) => GetFont(size, style, mono, null);

    private static readonly HashSet<string> RequestableFamilies = new(StringComparer.OrdinalIgnoreCase)
    {
        "Arial", "Arial Black", "Calibri", "Calibri Light", "Times New Roman", "Segoe UI",
        "Georgia", "Verdana", "Consolas", "Courier New", "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC",
        "楷体", "KaiTi", "仿宋", "FangSong",
    };

    private static readonly HashSet<string> CjkCapableFamilies = new(StringComparer.OrdinalIgnoreCase)
    {
        "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC", "楷体", "KaiTi", "仿宋", "FangSong",
    };

    private static bool IsCjkCapableFamily(string? family) =>
        !string.IsNullOrWhiteSpace(family) && CjkCapableFamilies.Contains(family.Trim());

    private static string ResolveRequestedFamily(string? requested, bool mono)
    {
        if (mono)
            return MonoFamily;
        if (string.IsNullOrWhiteSpace(requested))
            return BodyFamily;
        string family = requested.Trim();
        return RequestableFamilies.Contains(family) ? family : BodyFamily;
    }

    private XFont GetFont(double size, XFontStyleEx style, bool mono, string? requestedFamily)
    {
        size = Math.Round(size, 1);
        string family = ResolveRequestedFamily(requestedFamily, mono);
        var key = (size, style, mono, family);
        if (!_fontCache.TryGetValue(key, out XFont? font))
        {
            try
            {
                font = new XFont(family, size, style, new XPdfFontOptions(PdfFontEncoding.Unicode));
            }
            catch
            {
                font = new XFont(mono ? MonoFamily : BodyFamily, size, style, new XPdfFontOptions(PdfFontEncoding.Unicode));
            }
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
        var cells = new List<IReadOnlyList<PdfCell>>();
        for (int r = 0; r < rows.Count; r++)
        {
            var row = new List<PdfCell>();
            foreach (string text in rows[r])
                row.Add(new PdfCell { Text = text, FontSize = fontSize, Bold = boldFirstRow && r == 0 });
            cells.Add(row);
        }
        DrawTable(cells, null, fontSize);
    }

    public void DrawTable(IReadOnlyList<IReadOnlyList<PdfCell>> rows, IReadOnlyList<double>? columnWeights = null, double defaultFontSize = 10)
    {
        if (rows.Count == 0)
            return;
        int columnCount = rows.Max(r => r.Sum(c => Math.Max(1, c.ColSpan)));
        if (columnCount == 0)
            return;

        var weights = new double[columnCount];
        if (columnWeights is not null && columnWeights.Count > 0)
        {
            for (int c = 0; c < columnCount; c++)
                weights[c] = c < columnWeights.Count ? Math.Max(columnWeights[c], 1) : 1;
        }
        else
        {
            for (int c = 0; c < columnCount; c++)
            {
                int maxLength = 4;
                foreach (var row in rows)
                {
                    int col = 0;
                    foreach (PdfCell cell in row)
                    {
                        int span = Math.Max(1, cell.ColSpan);
                        if (c >= col && c < col + span)
                            maxLength = Math.Max(maxLength, cell.Text.Replace("\n", " ").Length / span);
                        col += span;
                    }
                }
                weights[c] = Math.Clamp(maxLength, 6, 40);
            }
        }

        double weightSum = weights.Sum();
        if (weightSum <= 0)
            weightSum = columnCount;
        var widths = weights.Select(w => ContentWidth * w / weightSum).ToArray();
        const double padding = 4;
        var borderPen = new XPen(XColor.FromArgb(140, 140, 140), 0.7);

        foreach (var row in rows)
        {
            var prepared = new List<(PdfCell Cell, double Width, List<string> Lines, XFont Font, double FontSize, double LineHeight)>();
            int maxLines = 1;
            double rowFontMax = defaultFontSize;
            int col = 0;
            foreach (PdfCell cell in row)
            {
                int span = Math.Min(Math.Max(1, cell.ColSpan), Math.Max(1, columnCount - col));
                double cellWidth = 0;
                for (int k = 0; k < span && col + k < columnCount; k++)
                    cellWidth += widths[col + k];
                double fontSize = cell.FontSize > 0 ? cell.FontSize : defaultFontSize;
                XFont font = GetFont(fontSize, cell.Bold ? XFontStyleEx.Bold : XFontStyleEx.Regular, false, cell.FontFamily);
                List<string> lines = WrapText(cell.Text, font, Math.Max(20, cellWidth - padding * 2));
                prepared.Add((cell, cellWidth, lines, font, fontSize, fontSize * 1.45));
                maxLines = Math.Max(maxLines, lines.Count);
                rowFontMax = Math.Max(rowFontMax, fontSize);
                col += span;
            }

            double rowHeight = maxLines * (rowFontMax * 1.45) + padding * 2;
            EnsureSpace(rowHeight);
            double maxRowHeight = ContentBottom - Margin;
            if (rowHeight > maxRowHeight)
                rowHeight = maxRowHeight;

            double x = Margin;
            foreach (var item in prepared)
            {
                if (item.Cell.Fill.HasValue)
                    _graphics.DrawRectangle(new XSolidBrush(item.Cell.Fill.Value), x, _y, item.Width, rowHeight);
                _graphics.DrawRectangle(borderPen, x, _y, item.Width, rowHeight);
                double ty = _y + padding;
                double avail = Math.Max(8, item.Width - padding * 2);
                foreach (string line in item.Lines)
                {
                    if (line.Length > 0)
                    {
                        double lineWidth = _graphics.MeasureString(line, item.Font).Width;
                        double tx = x + padding;
                        if (item.Cell.Align == PdfTextAlign.Center)
                            tx += Math.Max(0, (avail - lineWidth) / 2);
                        else if (item.Cell.Align == PdfTextAlign.Right)
                            tx += Math.Max(0, avail - lineWidth);
                        _graphics.DrawString(line, item.Font, new XSolidBrush(item.Cell.Color), new XPoint(tx, ty), XStringFormats.TopLeft);
                    }
                    ty += item.LineHeight;
                }
                x += item.Width;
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

    public void PageBreak()
    {
        if (_y > Margin + 1)
            NewPage();
    }

    public void DrawImage(byte[] imageBytes, double desiredWidthPt = 0, double maxHeightPt = 620, PdfTextAlign align = PdfTextAlign.Left)
    {
        if (imageBytes.Length == 0)
            return;
        using var ms = new MemoryStream(imageBytes);
        using XImage image = XImage.FromStream(ms);
        double pxW = Math.Max(1, image.PixelWidth);
        double pxH = Math.Max(1, image.PixelHeight);
        double width = desiredWidthPt > 1 ? Math.Min(desiredWidthPt, ContentWidth) : ContentWidth;
        double height = width * pxH / pxW;
        double maxHeight = Math.Min(maxHeightPt, ContentHeight);
        if (height > maxHeight)
        {
            height = maxHeight;
            width = height * pxW / pxH;
        }
        if (_y + height > ContentBottom && _y > Margin + 1)
            NewPage();
        double remaining = ContentBottom - _y;
        if (height > remaining && remaining > 20)
        {
            height = remaining;
            width = height * pxW / pxH;
        }
        double x = Margin;
        if (align == PdfTextAlign.Center)
            x = Margin + (ContentWidth - width) / 2;
        else if (align == PdfTextAlign.Right)
            x = Margin + ContentWidth - width;
        _graphics.DrawImage(image, x, _y, width, height);
        _y += height + 8;
    }

    private sealed class InlineToken
    {
        public string Text { get; init; } = "";
        public XFont Font { get; init; } = null!;
        public XBrush Brush { get; init; } = null!;
        public double Width { get; init; }
        public double FontSize { get; init; }
        public bool IsSpace { get; init; }
        public bool IsBreak { get; init; }
    }

    /// <summary>绘制带多种样式（粗体/斜体/颜色/字号/字体）的富文本段落，支持中文/英文换行与对齐。</summary>
    public void DrawRichParagraph(
        IReadOnlyList<PdfTextSpan> spans,
        double spaceBefore = 0,
        double spaceAfter = 4,
        double lineHeight = 1.55,
        double indent = 0,
        PdfTextAlign align = PdfTextAlign.Left)
    {
        _y += spaceBefore;
        if (spans.Count == 0 || spans.All(p => p.Text.Length == 0))
        {
            _y += 11 * lineHeight * 0.8;
            return;
        }

        var tokens = new List<InlineToken>();
        foreach (PdfTextSpan span in spans)
        {
            if (span.Text.Length == 0)
                continue;
            double fontSize = Math.Clamp(span.FontSize <= 0 ? 11 : span.FontSize, 4, 200);
            bool hasCjk = span.Text.Any(PdfTextService.IsCjk);
            string? family = span.FontFamily;
            if (hasCjk && !IsCjkCapableFamily(family))
                family = null;
            XFontStyleEx style = span.Bold && span.Italic ? XFontStyleEx.BoldItalic
                : span.Bold ? XFontStyleEx.Bold
                : span.Italic ? XFontStyleEx.Italic
                : XFontStyleEx.Regular;
            XFont font = GetFont(fontSize, style, span.Mono, family);
            var brush = new XSolidBrush(span.Color);

            var buffer = new StringBuilder();
            void Flush()
            {
                if (buffer.Length == 0)
                    return;
                string text = buffer.ToString();
                tokens.Add(new InlineToken
                {
                    Text = text,
                    Font = font,
                    Brush = brush,
                    FontSize = fontSize,
                    Width = _graphics.MeasureString(text, font).Width,
                });
                buffer.Clear();
            }

            foreach (char ch in span.Text)
            {
                if (ch == '\n')
                {
                    Flush();
                    tokens.Add(new InlineToken { Text = "\n", Font = font, Brush = brush, FontSize = fontSize, IsBreak = true });
                }
                else if (ch == ' ' || ch == '\t')
                {
                    Flush();
                    string spaces = ch == '\t' ? "    " : " ";
                    tokens.Add(new InlineToken
                    {
                        Text = spaces,
                        Font = font,
                        Brush = brush,
                        FontSize = fontSize,
                        IsSpace = true,
                        Width = _graphics.MeasureString(spaces, font).Width,
                    });
                }
                else if (PdfTextService.IsCjk(ch))
                {
                    Flush();
                    string single = ch.ToString();
                    tokens.Add(new InlineToken
                    {
                        Text = single,
                        Font = font,
                        Brush = brush,
                        FontSize = fontSize,
                        Width = _graphics.MeasureString(single, font).Width,
                    });
                }
                else
                {
                    buffer.Append(ch);
                }
            }
            Flush();
        }

        double available = Math.Max(20, ContentWidth - indent);
        var line = new List<InlineToken>();
        double lineWidth = 0;
        double maxFontSize = 0;
        bool hasContent = false;
        double defaultFontSize = Math.Max(11, spans[0].FontSize <= 0 ? 11 : spans[0].FontSize);

        void DrawLine()
        {
            while (line.Count > 0 && line[^1].IsSpace)
            {
                lineWidth -= line[^1].Width;
                line.RemoveAt(line.Count - 1);
            }
            double size = maxFontSize > 0 ? maxFontSize : defaultFontSize;
            double lh = size * lineHeight;
            EnsureSpace(lh);
            double offset = 0;
            if (align == PdfTextAlign.Center)
                offset = Math.Max(0, (available - lineWidth) / 2);
            else if (align == PdfTextAlign.Right)
                offset = Math.Max(0, available - lineWidth);
            double x = Margin + indent + offset;
            foreach (InlineToken token in line)
            {
                if (!token.IsBreak && token.Text.Length > 0)
                    _graphics.DrawString(token.Text, token.Font, token.Brush, new XPoint(x, _y), XStringFormats.TopLeft);
                x += token.Width;
            }
            _y += lh;
            line.Clear();
            lineWidth = 0;
            maxFontSize = 0;
            hasContent = false;
        }

        foreach (InlineToken token in tokens)
        {
            if (token.IsBreak)
            {
                DrawLine();
                continue;
            }
            if (token.IsSpace)
            {
                if (!hasContent)
                    continue;
                if (lineWidth + token.Width > available)
                {
                    DrawLine();
                    continue;
                }
                line.Add(token);
                lineWidth += token.Width;
                continue;
            }
            if (hasContent && lineWidth + token.Width > available)
                DrawLine();
            if (token.Width > available && token.Text.Length > 1)
            {
                foreach (char ch in token.Text)
                {
                    string single = ch.ToString();
                    double cw = _graphics.MeasureString(single, token.Font).Width;
                    if (hasContent && lineWidth + cw > available)
                        DrawLine();
                    line.Add(new InlineToken { Text = single, Font = token.Font, Brush = token.Brush, FontSize = token.FontSize, Width = cw });
                    lineWidth += cw;
                    maxFontSize = Math.Max(maxFontSize, token.FontSize);
                    hasContent = true;
                }
                continue;
            }
            line.Add(token);
            lineWidth += token.Width;
            maxFontSize = Math.Max(maxFontSize, token.FontSize);
            hasContent = true;
        }
        if (line.Count > 0 || hasContent)
            DrawLine();
        _y += spaceAfter;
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
            var frames = new List<(byte[] Bytes, int Width, int Height)>();
            foreach (string imagePath in imagePaths)
            {
                ct.ThrowIfCancellationRequested();
                frames.AddRange(LoadImageFrames(imagePath));
            }
            if (frames.Count == 0)
                throw new InvalidOperationException("没有可转换的图片内容。");

            var streams = new List<MemoryStream>();
            try
            {
                using var document = new PdfDocument();
                document.Info.Creator = "PDF 转换工具";
                for (int i = 0; i < frames.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var (bytes, width, height) = frames[i];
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

                    percent?.Report((int)Math.Round((i + 1) * 100.0 / frames.Count));
                }
                document.Save(outputPath);
            }
            finally
            {
                foreach (MemoryStream ms in streams)
                    ms.Dispose();
            }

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

    private static List<(byte[] Bytes, int Width, int Height)> LoadImageFrames(string imagePath)
    {
        string ext = Path.GetExtension(imagePath).ToLowerInvariant();
        var frames = new List<(byte[] Bytes, int Width, int Height)>();

        // JPEG 原图直嵌，避免二次压缩损失画质
        if (ext is ".jpg" or ".jpeg")
        {
            try
            {
                byte[] raw = File.ReadAllBytes(imagePath);
                using SKBitmap? probe = SKBitmap.Decode(imagePath);
                if (probe is not null && raw.Length > 0)
                {
                    frames.Add((raw, probe.Width, probe.Height));
                    return frames;
                }
            }
            catch
            {
                frames.Clear();
            }
        }

        // 多帧 TIFF / GIF 逐帧读取
        if (ext is ".tif" or ".tiff" or ".gif")
        {
            try
            {
                using System.Drawing.Image image = System.Drawing.Image.FromFile(imagePath);
                if (image.FrameDimensionsList.Length > 0)
                {
                    var dimension = new System.Drawing.Imaging.FrameDimension(image.FrameDimensionsList[0]);
                    int frameCount = image.GetFrameCount(dimension);
                    for (int frame = 0; frame < frameCount; frame++)
                    {
                        image.SelectActiveFrame(dimension, frame);
                        using var frameStream = new MemoryStream();
                        image.Save(frameStream, System.Drawing.Imaging.ImageFormat.Png);
                        frames.Add((frameStream.ToArray(), image.Width, image.Height));
                    }
                    if (frames.Count > 0)
                        return frames;
                }
            }
            catch
            {
                frames.Clear();
            }
        }

        try
        {
            using SKBitmap? bitmap = SKBitmap.Decode(imagePath);
            if (bitmap is not null)
            {
                using SKImage image = SKImage.FromBitmap(bitmap);
                bool opaque = bitmap.AlphaType == SKAlphaType.Opaque;
                using SKData data = opaque
                    ? image.Encode(SKEncodedImageFormat.Jpeg, 92)
                    : image.Encode(SKEncodedImageFormat.Png, 100);
                frames.Add((data.ToArray(), bitmap.Width, bitmap.Height));
                return frames;
            }
        }
        catch
        {
            // 交给 GDI+ 回退处理
        }

        try
        {
            using System.Drawing.Image image = System.Drawing.Image.FromFile(imagePath);
            using var ms = new MemoryStream();
            image.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            frames.Add((ms.ToArray(), image.Width, image.Height));
            return frames;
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
            var spans = ParseMarkdownSpans(paragraph.ToString().Trim(), 11);
            layout.DrawRichParagraph(spans, spaceAfter: 8, lineHeight: 1.65);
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
                var headingSpans = ParseMarkdownSpans(trimmed[(level + 1)..].Trim(), size, bold: true);
                layout.DrawRichParagraph(
                    headingSpans,
                    spaceBefore: level <= 2 ? 12 : 8,
                    spaceAfter: level <= 2 ? 8 : 5,
                    lineHeight: 1.4);
                continue;
            }

            // Markdown 管道表格
            if (trimmed.Contains('|') && i + 1 < lines.Length && IsMarkdownTableSeparator(lines[i + 1]))
            {
                FlushParagraph();
                var rows = new List<IReadOnlyList<string>>();
                rows.Add(ParseMarkdownTableRow(trimmed));
                int j = i + 2;
                while (j < lines.Length && lines[j].Trim().Length > 0 && lines[j].Contains('|'))
                {
                    rows.Add(ParseMarkdownTableRow(lines[j]));
                    j++;
                }
                if (rows.Count > 0)
                    layout.DrawTable(rows, 10, boldFirstRow: true);
                i = j - 1;
                continue;
            }

            if (trimmed.StartsWith(">"))
            {
                FlushParagraph();
                string quote = trimmed.TrimStart('>').Trim();
                var quoteSpans = ParseMarkdownSpans(quote, 11, italic: true, color: XColor.FromArgb(110, 110, 110));
                layout.DrawRichParagraph(quoteSpans, spaceAfter: 6, lineHeight: 1.55, indent: 16);
                continue;
            }

            if (trimmed.StartsWith("- ") || trimmed.StartsWith("* ") || trimmed.StartsWith("+ "))
            {
                FlushParagraph();
                string item = trimmed[2..].Trim();
                var spans = ParseMarkdownSpans(item, 11);
                spans.Insert(0, new PdfTextSpan { Text = "•  ", FontSize = 11 });
                layout.DrawRichParagraph(spans, spaceAfter: 4, lineHeight: 1.55, indent: 18);
                continue;
            }

            Match numbered = Regex.Match(trimmed, @"^(\d+)[.)]\s+(.*)$");
            if (numbered.Success)
            {
                FlushParagraph();
                string item = numbered.Groups[2].Value.Trim();
                var spans = ParseMarkdownSpans(item, 11);
                spans.Insert(0, new PdfTextSpan { Text = $"{numbered.Groups[1].Value}.  ", FontSize = 11 });
                layout.DrawRichParagraph(spans, spaceAfter: 4, lineHeight: 1.55, indent: 18);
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

    private static bool IsMarkdownTableSeparator(string line)
    {
        string t = line.Trim();
        if (!t.Contains('-') || !t.Contains('|') && !Regex.IsMatch(t, @"^:?-{2,}:?$"))
            return false;
        return Regex.IsMatch(t, @"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?$");
    }

    private static List<string> ParseMarkdownTableRow(string row)
    {
        string t = row.Trim();
        if (t.StartsWith('|'))
            t = t[1..];
        if (t.EndsWith('|'))
            t = t[..^1];
        return t.Split('|').Select(c => StripInlineMarkdown(c.Trim())).ToList();
    }

    private static List<PdfTextSpan> ParseMarkdownSpans(string text, double fontSize, bool bold = false, bool italic = false, XColor? color = null)
    {
        var spans = new List<PdfTextSpan>();
        if (string.IsNullOrEmpty(text))
            return spans;
        XColor baseColor = color ?? XColor.FromArgb(0, 0, 0);

        void Add(string t, bool b, bool i, bool mono, XColor c, double size)
        {
            if (t.Length == 0)
                return;
            if (spans.Count > 0 &&
                spans[^1].Bold == b && spans[^1].Italic == i && spans[^1].Mono == mono &&
                spans[^1].Color == c && Math.Abs(spans[^1].FontSize - size) < 0.01)
            {
                spans[^1].Text += t;
            }
            else
            {
                spans.Add(new PdfTextSpan
                {
                    Text = t,
                    FontSize = size,
                    Bold = b,
                    Italic = i,
                    Mono = mono,
                    Color = c,
                });
            }
        }

        var pattern = new Regex(@"\*\*(.+?)\*\*|__(.+?)__|`([^`]+)`|\[([^\]]+)\]\(([^)]+)\)|(?<!\*)\*([^*\n]+)\*(?!\*)|(?<!_)_([^_\n]+)_(?!_)");
        int pos = 0;
        foreach (Match match in pattern.Matches(text))
        {
            if (match.Index > pos)
                Add(text[pos..match.Index], bold, italic, false, baseColor, fontSize);
            if (match.Groups[1].Success || match.Groups[2].Success)
            {
                Add(match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value, true, italic, false, baseColor, fontSize);
            }
            else if (match.Groups[3].Success)
            {
                Add(match.Groups[3].Value, bold, italic, true, XColor.FromArgb(0x8B, 0x1A, 0x1A), fontSize * 0.95);
            }
            else if (match.Groups[4].Success)
            {
                Add(match.Groups[4].Value, bold, italic, false, XColor.FromArgb(0x05, 0x63, 0xC1), fontSize);
                Add($" ({match.Groups[5].Value})", false, false, false, XColor.FromArgb(0x60, 0x7D, 0x8B), fontSize * 0.9);
            }
            else if (match.Groups[6].Success || match.Groups[7].Success)
            {
                Add(match.Groups[6].Success ? match.Groups[6].Value : match.Groups[7].Value, bold, true, false, baseColor, fontSize);
            }
            pos = match.Index + match.Length;
        }
        if (pos < text.Length)
            Add(text[pos..], bold, italic, false, baseColor, fontSize);
        return spans;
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

                MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
                var numbering = new WordNumbering(mainPart);
                bool hasUnsupportedPict = body.Descendants().Any(d => d.LocalName == "pict");
                if (hasUnsupportedPict)
                    outcome.Warnings.Add("Word 文档中的旧版 VML 图形/文本框未还原。");

                using var layout = new PdfLayout(Path.GetFileNameWithoutExtension(inputPath));
                var children = body.ChildElements.ToList();
                int total = Math.Max(1, children.Count);
                for (int i = 0; i < children.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    OpenXmlElement child = children[i];
                    if (child is Paragraph paragraph)
                    {
                        RenderWordParagraph(layout, paragraph, mainPart, numbering);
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

    private static string WordAttr(OpenXmlElement? element, string localName)
    {
        if (element is null)
            return "";
        foreach (OpenXmlAttribute attribute in element.GetAttributes())
        {
            if (attribute.LocalName == localName)
                return attribute.Value ?? "";
        }
        return "";
    }

    private static bool WordOn(OpenXmlElement? element)
    {
        if (element is null)
            return false;
        string val = WordAttr(element, "val");
        return !val.Equals("0", StringComparison.OrdinalIgnoreCase) &&
               !val.Equals("false", StringComparison.OrdinalIgnoreCase) &&
               !val.Equals("off", StringComparison.OrdinalIgnoreCase);
    }

    private static XColor? ParseHexColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex))
            return null;
        hex = hex.Trim().TrimStart('#');
        if (hex.Length != 6)
            return null;
        try
        {
            return XColor.FromArgb(
                Convert.ToByte(hex[..2], 16),
                Convert.ToByte(hex.Substring(2, 2), 16),
                Convert.ToByte(hex.Substring(4, 2), 16));
        }
        catch
        {
            return null;
        }
    }

    private static void RenderWordParagraph(PdfLayout layout, Paragraph paragraph, MainDocumentPart mainPart, WordNumbering numbering)
    {
        ParagraphProperties? pPr = paragraph.ParagraphProperties;
        string styleId = WordAttr(pPr?.ParagraphStyleId, "val");
        bool isHeadingStyle = styleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) || styleId.Equals("Title", StringComparison.OrdinalIgnoreCase);
        int headingLevel = 0;
        if (isHeadingStyle && styleId.Length > 7 && char.IsDigit(styleId[^1]))
            headingLevel = styleId[^1] - '0';
        else if (styleId.Equals("Title", StringComparison.OrdinalIgnoreCase))
            headingLevel = 1;

        PdfTextAlign align = PdfTextAlign.Left;
        string justification = pPr?.Justification?.Val?.ToString() ?? "";
        if (justification.Equals("center", StringComparison.OrdinalIgnoreCase))
            align = PdfTextAlign.Center;
        else if (justification.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                 justification.Equals("end", StringComparison.OrdinalIgnoreCase))
            align = PdfTextAlign.Right;

        double headingSize = headingLevel switch
        {
            1 => 20,
            2 => 17,
            3 => 15,
            4 => 13.5,
            _ => 12.5,
        };
        double baseFontSize = isHeadingStyle ? headingSize : 11;
        double spaceBefore = isHeadingStyle ? 10 : 4;
        double spaceAfter = isHeadingStyle ? 6 : 5;
        double lineHeight = isHeadingStyle ? 1.4 : 1.55;
        bool isList = pPr?.NumberingProperties is not null;
        double indent = isList ? 18 : 0;

        var spans = new List<PdfTextSpan>();
        bool hasContent = false;
        bool pendingLastSpacing = true;
        double defaultSpacingBefore = spaceBefore;

        void FlushSpans(bool lastSegment)
        {
            if (spans.Count == 0 || spans.All(x => string.IsNullOrWhiteSpace(x.Text)))
            {
                spans.Clear();
                return;
            }
            layout.DrawRichParagraph(spans, defaultSpacingBefore, lastSegment ? spaceAfter : 0, lineHeight, indent, align);
            defaultSpacingBefore = 0;
            spans.Clear();
        }

        var runs = paragraph.Descendants<Run>().ToList();
        foreach (Run run in runs)
        {
            var drawings = run.Descendants<Drawing>().ToList();
            if (drawings.Count > 0)
            {
                bool drewImage = false;
                foreach (Drawing drawing in drawings)
                {
                    OpenXmlElement? blipElement = drawing.Descendants().FirstOrDefault(d => d.LocalName == "blip");
                    string relId = "";
                    if (blipElement is not null)
                    {
                        foreach (OpenXmlAttribute attribute in blipElement.GetAttributes())
                        {
                            if (attribute.LocalName == "embed")
                            {
                                relId = attribute.Value ?? "";
                                break;
                            }
                        }
                    }
                    byte[]? bytes = null;
                    if (relId.Length > 0)
                    {
                        try
                        {
                            if (mainPart.GetPartById(relId) is ImagePart imagePart)
                            {
                                using Stream stream = imagePart.GetStream();
                                using var imageStream = new MemoryStream();
                                stream.CopyTo(imageStream);
                                bytes = imageStream.ToArray();
                            }
                        }
                        catch
                        {
                            bytes = null;
                        }
                    }
                    if (bytes is null)
                        continue;
                    double widthPt = 0;
                    OpenXmlElement? extentElement = drawing.Descendants().FirstOrDefault(d => d.LocalName == "extent");
                    if (extentElement is not null)
                    {
                        foreach (OpenXmlAttribute attribute in extentElement.GetAttributes())
                        {
                            if (attribute.LocalName == "cx" && double.TryParse(attribute.Value, out double cx) && cx > 0)
                            {
                                widthPt = cx / 12700.0;
                                break;
                            }
                        }
                    }
                    FlushSpans(false);
                    layout.DrawImage(bytes, widthPt, 620, align);
                    defaultSpacingBefore = 0;
                    hasContent = true;
                    drewImage = true;
                }
                if (drewImage)
                    continue;
            }

            RunProperties? rPr = run.RunProperties;
            bool bold = isHeadingStyle || WordOn(rPr?.Bold);
            bool italic = WordOn(rPr?.Italic);
            double fontSize = baseFontSize;
            string sizeAttr = WordAttr(rPr?.FontSize, "val");
            if (!isHeadingStyle && double.TryParse(sizeAttr, out double halfPoints) && halfPoints > 0)
                fontSize = Math.Clamp(halfPoints / 2.0, 6, 72);

            XColor color = XColor.FromArgb(0, 0, 0);
            XColor? parsedColor = ParseHexColor(WordAttr(rPr?.Color, "val"));
            if (parsedColor.HasValue)
                color = parsedColor.Value;

            string family = "";
            RunFonts? runFonts = rPr?.RunFonts;
            if (runFonts is not null)
            {
                string probe = string.Concat(run.Descendants<Text>().Select(t => t.Text));
                family = probe.Any(PdfTextService.IsCjk) ? WordAttr(runFonts, "eastAsia") : WordAttr(runFonts, "ascii");
            }
            bool mono = family.Equals("Consolas", StringComparison.OrdinalIgnoreCase) ||
                        family.Equals("Courier New", StringComparison.OrdinalIgnoreCase);

            var sb = new StringBuilder();
            foreach (OpenXmlElement el in run.ChildElements)
            {
                switch (el.LocalName)
                {
                    case "t":
                        sb.Append(el.InnerText);
                        break;
                    case "tab":
                        sb.Append("    ");
                        break;
                    case "br":
                        if (WordAttr(el, "type").Equals("page", StringComparison.OrdinalIgnoreCase))
                        {
                            FlushSpans(false);
                            layout.PageBreak();
                            defaultSpacingBefore = 0;
                        }
                        else
                        {
                            sb.Append('\n');
                        }
                        break;
                    case "cr":
                        sb.Append('\n');
                        break;
                    case "noBreakHyphen":
                        sb.Append('-');
                        break;
                }
            }

            string text = sb.ToString();
            if (text.Length == 0)
                continue;
            if (text.Any(c => !char.IsWhiteSpace(c)))
                hasContent = true;

            var span = new PdfTextSpan
            {
                Text = text,
                FontSize = fontSize,
                Bold = bold,
                Italic = italic,
                Mono = mono,
                Color = color,
                FontFamily = family.Length > 0 ? family : null,
            };
            if (spans.Count > 0 && SameSpanStyle(spans[^1], span))
                spans[^1].Text += span.Text;
            else
                spans.Add(span);
        }

        if (isList && pPr?.NumberingProperties is not null)
        {
            string label = numbering.GetLabel(pPr.NumberingProperties);
            if (label.Length > 0)
            {
                var prefix = new PdfTextSpan { Text = label + "  ", FontSize = baseFontSize, Bold = isHeadingStyle };
                if (spans.Count > 0)
                {
                    prefix.FontSize = spans[0].FontSize;
                    prefix.Bold = spans[0].Bold;
                    prefix.Italic = spans[0].Italic;
                    prefix.Color = spans[0].Color;
                    prefix.FontFamily = spans[0].FontFamily;
                    prefix.Mono = spans[0].Mono;
                }
                spans.Insert(0, prefix);
                hasContent = true;
            }
        }

        if (!hasContent)
        {
            if (spans.Count > 0)
                FlushSpans(true);
            else
                layout.AddSpace(10);
            return;
        }

        FlushSpans(pendingLastSpacing);
    }

    private static bool SameSpanStyle(PdfTextSpan a, PdfTextSpan b) =>
        Math.Abs(a.FontSize - b.FontSize) < 0.01 &&
        a.Bold == b.Bold &&
        a.Italic == b.Italic &&
        a.Mono == b.Mono &&
        a.Color == b.Color &&
        string.Equals(a.FontFamily, b.FontFamily, StringComparison.OrdinalIgnoreCase);

    private static void RenderWordTable(PdfLayout layout, Table table)
    {
        var weights = new List<double>();
        OpenXmlElement? grid = table.ChildElements.FirstOrDefault(c => c.LocalName == "tblGrid");
        if (grid is not null)
        {
            foreach (OpenXmlElement gridCol in grid.ChildElements.Where(c => c.LocalName == "gridCol"))
            {
                double w = double.TryParse(WordAttr(gridCol, "w"), out double parsed) && parsed > 0 ? parsed : 2400;
                weights.Add(w);
            }
        }

        var rows = new List<IReadOnlyList<PdfCell>>();
        foreach (TableRow row in table.Elements<TableRow>())
        {
            var cells = new List<PdfCell>();
            foreach (TableCell cell in row.Elements<TableCell>())
            {
                var cellTexts = new List<string>();
                foreach (Paragraph paragraph in cell.Elements<Paragraph>())
                {
                    string text = CollectParagraphText(paragraph).Replace("\r", "").Trim();
                    if (text.Length > 0)
                        cellTexts.Add(text);
                }

                OpenXmlElement? tcPr = cell.ChildElements.FirstOrDefault(c => c.LocalName == "tcPr");
                int colSpan = 1;
                OpenXmlElement? gridSpanEl = tcPr?.ChildElements.FirstOrDefault(c => c.LocalName == "gridSpan");
                if (gridSpanEl is not null && int.TryParse(WordAttr(gridSpanEl, "val"), out int parsedSpan) && parsedSpan > 0)
                    colSpan = parsedSpan;

                XColor? fill = null;
                OpenXmlElement? shd = tcPr?.ChildElements.FirstOrDefault(c => c.LocalName == "shd");
                if (shd is not null)
                    fill = ParseHexColor(WordAttr(shd, "fill"));

                cells.Add(new PdfCell
                {
                    Text = string.Join("\n", cellTexts),
                    ColSpan = colSpan,
                    Fill = fill,
                    FontSize = 10,
                });
            }
            rows.Add(cells);
        }

        if (rows.Count > 0)
            layout.DrawTable(rows, weights.Count > 0 ? weights : null, 10);
    }

    private sealed class WordNumbering
    {
        private readonly Dictionary<string, Dictionary<int, (string Format, string Text, int Start)>> _levels = new();
        private readonly Dictionary<string, string> _numToAbstract = new();
        private readonly Dictionary<(string NumId, int Level), int> _counters = new();

        public WordNumbering(MainDocumentPart mainPart)
        {
            OpenXmlElement? numbering = mainPart.NumberingDefinitionsPart?.Numbering;
            if (numbering is null)
                return;

            foreach (OpenXmlElement abstractNum in numbering.ChildElements.Where(c => c.LocalName == "abstractNum"))
            {
                string id = WordAttr(abstractNum, "abstractNumId");
                if (id.Length == 0)
                    continue;
                var levels = new Dictionary<int, (string, string, int)>();
                foreach (OpenXmlElement lvl in abstractNum.ChildElements.Where(c => c.LocalName == "lvl"))
                {
                    int ilvl = int.TryParse(WordAttr(lvl, "ilvl"), out int parsedLv) ? parsedLv : 0;
                    string fmt = WordAttr(lvl.ChildElements.FirstOrDefault(c => c.LocalName == "numFmt"), "val");
                    string txt = WordAttr(lvl.ChildElements.FirstOrDefault(c => c.LocalName == "lvlText"), "val");
                    int start = int.TryParse(WordAttr(lvl.ChildElements.FirstOrDefault(c => c.LocalName == "start"), "val"), out int parsedStart) ? parsedStart : 1;
                    levels[ilvl] = (fmt.Length == 0 ? "decimal" : fmt, txt, start);
                }
                _levels[id] = levels;
            }

            foreach (OpenXmlElement num in numbering.ChildElements.Where(c => c.LocalName == "num"))
            {
                string numId = WordAttr(num, "numId");
                string absId = WordAttr(num.ChildElements.FirstOrDefault(c => c.LocalName == "abstractNumId"), "val");
                if (numId.Length > 0 && absId.Length > 0)
                    _numToAbstract[numId] = absId;
            }
        }

        public string GetLabel(OpenXmlElement? numberingProperties)
        {
            if (numberingProperties is null)
                return "";
            string numId = WordAttr(numberingProperties.ChildElements.FirstOrDefault(c => c.LocalName == "numId"), "val");
            int level = int.TryParse(WordAttr(numberingProperties.ChildElements.FirstOrDefault(c => c.LocalName == "ilvl"), "val"), out int lv) ? lv : 0;
            return GetLabel(numId, level);
        }

        public string GetLabel(string numId, int level)
        {
            if (numId.Length == 0 || !_numToAbstract.TryGetValue(numId, out string? absId) || !_levels.TryGetValue(absId, out var levels))
                return "•";
            if (!levels.TryGetValue(level, out var info))
                info = ("bullet", "•", 1);
            if (info.Format.Equals("bullet", StringComparison.OrdinalIgnoreCase))
                return "•";

            var key = (numId, level);
            _counters.TryGetValue(key, out int current);
            current++;
            _counters[key] = current;
            foreach (var k in _counters.Keys.Where(x => x.NumId == numId && x.Level > level).ToList())
                _counters.Remove(k);

            int number = current + Math.Max(1, info.Start) - 1;
            string value = FormatNumber(info.Format, number);
            string text = info.Text.Length > 0 ? info.Text : "%1.";
            for (int i = 0; i < 9; i++)
            {
                string token = "%" + (i + 1);
                if (!text.Contains(token))
                    continue;
                if (i == level)
                {
                    text = text.Replace(token, value);
                }
                else
                {
                    _counters.TryGetValue((numId, i), out int c);
                    if (c <= 0)
                        c = 1;
                    text = text.Replace(token, c.ToString());
                }
            }
            return text;
        }

        private static string FormatNumber(string format, int number)
        {
            return format.ToLowerInvariant() switch
            {
                "lowerletter" => ToLetters(number).ToLowerInvariant(),
                "upperletter" => ToLetters(number),
                "lowerroman" => ToRoman(number).ToLowerInvariant(),
                "upperroman" => ToRoman(number),
                "decimalzero" => number.ToString("00"),
                _ => number.ToString(),
            };
        }

        private static string ToLetters(int number)
        {
            var sb = new StringBuilder();
            while (number > 0)
            {
                number--;
                sb.Insert(0, (char)('A' + number % 26));
                number /= 26;
            }
            return sb.ToString();
        }

        private static string ToRoman(int number)
        {
            int[] values = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
            string[] symbols = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
            var sb = new StringBuilder();
            for (int i = 0; i < values.Length; i++)
            {
                while (number >= values[i])
                {
                    sb.Append(symbols[i]);
                    number -= values[i];
                }
            }
            return sb.ToString();
        }
    }

    // ------------------------------------------------------------------ HTML → PDF

    public static FileOutcome HtmlToPdf(string inputPath, string outputPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = inputPath };
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
            bool printed = false;
            string? renderError = null;
            try
            {
                if (WebView2HtmlPrinter.TryConvert(inputPath, outputPath, 30000, ct, out string? webViewError))
                {
                    printed = true;
                }
                else
                {
                    renderError = webViewError;
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                renderError = ex.Message;
            }

            string? edge = printed ? null : FindEdge();

            if (!printed && edge is not null)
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

            outcome.Warnings.Add(renderError is not null && edge is null
                ? "浏览器高保真渲染不可用，已回退为纯文本排版的 PDF。"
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

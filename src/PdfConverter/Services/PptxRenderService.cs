using System.Text;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

namespace PdfConverter.Services;

/// <summary>把幻灯片模型绘制为 PDF：支持纯色/图片背景、文字、图片、表格、矩形/圆角矩形/椭圆/线条。</summary>
public static class PptPdfRenderer
{
    public static void Render(
        PptDocument document,
        IReadOnlyList<PptSlide> slides,
        string outputPath,
        CancellationToken ct,
        IProgress<int>? percent)
    {
        using var pdf = new PdfDocument();
        pdf.Info.Creator = "PDF 转换工具";
        var fonts = new FontProvider();

        for (int i = 0; i < slides.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            PptSlide slide = slides[i];

            PdfPage page = pdf.AddPage();
            page.Width = XUnit.FromPoint(document.WidthPt);
            page.Height = XUnit.FromPoint(document.HeightPt);
            using XGraphics gfx = XGraphics.FromPdfPage(page);

            gfx.DrawRectangle(XBrushes.White, 0, 0, document.WidthPt, document.HeightPt);

            if (slide.BackgroundImage is { Length: > 0 } bgBytes)
            {
                try
                {
                    using var ms = new MemoryStream(bgBytes);
                    using XImage bg = XImage.FromStream(ms);
                    gfx.DrawImage(bg, 0, 0, document.WidthPt, document.HeightPt);
                }
                catch
                {
                    if (slide.BackgroundColor.HasValue)
                        gfx.DrawRectangle(new XSolidBrush(ToXColor(slide.BackgroundColor.Value)), 0, 0, document.WidthPt, document.HeightPt);
                }
            }
            else if (slide.BackgroundColor.HasValue)
            {
                gfx.DrawRectangle(new XSolidBrush(ToXColor(slide.BackgroundColor.Value)), 0, 0, document.WidthPt, document.HeightPt);
            }

            foreach (PptShape shape in slide.Shapes)
                DrawShape(gfx, shape, fonts);

            percent?.Report((int)Math.Round((i + 1) * 100.0 / slides.Count));
        }

        pdf.Save(outputPath);
    }

    private static void DrawShape(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        if (shape.Width <= 0.1 || shape.Height <= 0.1)
            return;

        gfx.Save();
        if (Math.Abs(shape.Rotation) > 0.01)
        {
            double cx = shape.X + shape.Width / 2;
            double cy = shape.Y + shape.Height / 2;
            gfx.RotateAtTransform(shape.Rotation, new XPoint(cx, cy));
        }

        switch (shape.Kind)
        {
            case PptShapeKind.Picture when shape.ImageBytes is { Length: > 0 }:
                try
                {
                    using var ms = new MemoryStream(shape.ImageBytes);
                    using XImage image = XImage.FromStream(ms);
                    gfx.DrawImage(image, shape.X, shape.Y, shape.Width, shape.Height);
                }
                catch
                {
                    // 无法解析的图片跳过
                }
                break;

            case PptShapeKind.Table:
                DrawTable(gfx, shape, fonts);
                break;

            case PptShapeKind.Line when shape.LineColor.HasValue:
            {
                var pen = new XPen(ToXColor(shape.LineColor.Value), Math.Max(0.5, shape.LineWidthPt));
                gfx.DrawLine(pen, shape.X, shape.Y, shape.X + shape.Width, shape.Y + shape.Height);
                break;
            }

            case PptShapeKind.Text:
                if (shape.Text is not null)
                    DrawTextBody(gfx, shape, fonts);
                break;

            default:
            {
                XBrush? brush = shape.Fill.HasValue ? new XSolidBrush(ToXColor(shape.Fill.Value)) : null;
                XPen? pen = shape.LineColor.HasValue
                    ? new XPen(ToXColor(shape.LineColor.Value), Math.Max(0.5, shape.LineWidthPt))
                    : null;

                if (shape.Kind == PptShapeKind.Ellipse)
                {
                    if (brush is not null && pen is not null)
                        gfx.DrawEllipse(pen, brush, shape.X, shape.Y, shape.Width, shape.Height);
                    else if (brush is not null)
                        gfx.DrawEllipse(brush, shape.X, shape.Y, shape.Width, shape.Height);
                    else if (pen is not null)
                        gfx.DrawEllipse(pen, shape.X, shape.Y, shape.Width, shape.Height);
                }
                else
                {
                    if (brush is not null && pen is not null)
                        gfx.DrawRectangle(pen, brush, shape.X, shape.Y, shape.Width, shape.Height);
                    else if (brush is not null)
                        gfx.DrawRectangle(brush, shape.X, shape.Y, shape.Width, shape.Height);
                    else if (pen is not null)
                        gfx.DrawRectangle(pen, shape.X, shape.Y, shape.Width, shape.Height);
                }

                if (shape.Text is not null)
                    DrawTextBody(gfx, shape, fonts);
                break;
            }
        }

        gfx.Restore();
    }

    private static void DrawTextBody(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        PptTextBody body = shape.Text!;
        if (body.Paragraphs.Count == 0)
            return;

        double boxX = shape.X + body.LeftInsetPt;
        double boxWidth = Math.Max(12, shape.Width - body.LeftInsetPt - body.RightInsetPt);
        double boxY = shape.Y + body.TopInsetPt;
        double boxHeight = Math.Max(8, shape.Height - body.TopInsetPt - body.BottomInsetPt);

        var lines = new List<LayoutLine>();
        double cursorY = 0;

        foreach (PptParagraph paragraph in body.Paragraphs)
        {
            string fullText = paragraph.Text;
            PptRun? styleRun = paragraph.Runs.FirstOrDefault(r => r.Text.Length > 0 && r.Text != "\n");
            double fontSize = Math.Clamp(styleRun?.FontSize ?? body.DefaultFontSize, 4, 200);
            bool bold = styleRun?.Bold ?? false;
            bool italic = styleRun?.Italic ?? false;
            string? family = styleRun?.FontFamily ?? body.DefaultFontFamily;
            PptColor color = styleRun?.Color ?? PptColor.Black;
            bool hasCjk = fullText.Any(PdfTextService.IsCjk);
            XFont font = fonts.Get(family, fontSize, bold, italic, hasCjk);
            XBrush brush = new XSolidBrush(ToXColor(color));
            double lineHeight = fontSize * 1.3;
            double indent = paragraph.Level * 16;
            double available = Math.Max(12, boxWidth - indent);

            string display = fullText.Length == 0
                ? ""
                : (paragraph.IsBullet ? (paragraph.BulletChar ?? "•") + " " + fullText : fullText);

            List<string> wrapped = display.Length == 0
                ? new List<string> { "" }
                : (body.WordWrap ? WrapText(gfx, display, font, available) : display.Split('\n').ToList());

            foreach (string line in wrapped)
            {
                double lineWidth = line.Length > 0 ? gfx.MeasureString(line, font).Width : 0;
                lines.Add(new LayoutLine
                {
                    Indent = indent,
                    Y = cursorY,
                    Text = line,
                    Font = font,
                    Brush = brush,
                    LineHeight = lineHeight,
                    Width = lineWidth,
                    Align = paragraph.Align,
                    AvailableWidth = available,
                });
                cursorY += lineHeight;
            }
            cursorY += fontSize * 0.22;
        }

        double startY = boxY;
        if (body.Anchor == PptVerticalAnchor.Middle)
            startY = boxY + Math.Max(0, (boxHeight - cursorY) / 2);
        else if (body.Anchor == PptVerticalAnchor.Bottom)
            startY = boxY + Math.Max(0, boxHeight - cursorY);

        gfx.Save();
        gfx.IntersectClip(new XRect(shape.X, shape.Y, shape.Width, shape.Height));
        foreach (LayoutLine line in lines)
        {
            if (line.Text.Length == 0)
                continue;
            double x = boxX + line.Indent;
            if (line.Align == PptTextAlign.Center)
                x += Math.Max(0, (line.AvailableWidth - line.Width) / 2);
            else if (line.Align == PptTextAlign.Right)
                x += Math.Max(0, line.AvailableWidth - line.Width);
            gfx.DrawString(line.Text, line.Font, line.Brush, new XPoint(x, startY + line.Y), XStringFormats.TopLeft);
        }
        gfx.Restore();
    }

    private static void DrawTable(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        if (shape.Rows is null || shape.ColumnWidthsPt is null || shape.ColumnWidthsPt.Count == 0)
            return;

        int columnCount = shape.ColumnWidthsPt.Count;
        double totalWidth = shape.ColumnWidthsPt.Sum();
        double scale = totalWidth > 0 ? shape.Width / totalWidth : 1;
        double[] columnWidths = shape.ColumnWidthsPt.Select(w => w * scale).ToArray();

        var borderPen = new XPen(XColor.FromArgb(150, 150, 150), 0.6);
        double y = shape.Y;
        double remainingHeight = shape.Height > 0 ? shape.Height : double.MaxValue;

        foreach (PptTableRow row in shape.Rows)
        {
            double rowHeight = row.HeightPt > 0 ? row.HeightPt : 24;
            if (shape.Height > 0)
                rowHeight = Math.Min(rowHeight, Math.Max(8, remainingHeight));

            double x = shape.X;
            int column = 0;
            foreach (PptTableCell cell in row.Cells)
            {
                if (column >= columnCount)
                    break;
                int span = Math.Clamp(cell.GridSpan, 1, columnCount - column);
                double cellWidth = 0;
                for (int k = 0; k < span; k++)
                    cellWidth += columnWidths[column + k];

                var rect = new XRect(x, y, cellWidth, rowHeight);
                if (cell.Fill.HasValue)
                    gfx.DrawRectangle(new XSolidBrush(ToXColor(cell.Fill.Value)), rect);
                gfx.DrawRectangle(borderPen, rect);

                if (cell.Text.Length > 0)
                {
                    bool hasCjk = cell.Text.Any(PdfTextService.IsCjk);
                    double fontSize = Math.Clamp(cell.FontSize, 5, 100);
                    XFont font = fonts.Get(null, fontSize, cell.Bold, false, hasCjk);
                    XBrush brush = new XSolidBrush(ToXColor(cell.TextColor ?? PptColor.Black));
                    double lineHeight = fontSize * 1.3;
                    const double padding = 4;
                    double available = Math.Max(8, cellWidth - padding * 2);
                    List<string> lines = WrapText(gfx, cell.Text, font, available);
                    double totalTextHeight = lines.Count * lineHeight;
                    double textY = y + Math.Max(padding, (rowHeight - totalTextHeight) / 2);

                    gfx.Save();
                    gfx.IntersectClip(rect);
                    foreach (string line in lines)
                    {
                        if (line.Length > 0)
                        {
                            double lineWidth = gfx.MeasureString(line, font).Width;
                            double textX = x + padding;
                            if (cell.Align == PptTextAlign.Center)
                                textX += Math.Max(0, (available - lineWidth) / 2);
                            else if (cell.Align == PptTextAlign.Right)
                                textX += Math.Max(0, available - lineWidth);
                            gfx.DrawString(line, font, brush, new XPoint(textX, textY), XStringFormats.TopLeft);
                        }
                        textY += lineHeight;
                    }
                    gfx.Restore();
                }

                x += cellWidth;
                column += span;
            }

            y += rowHeight;
            remainingHeight -= rowHeight;
        }
    }

    private static List<string> WrapText(XGraphics gfx, string text, XFont font, double maxWidth)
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
                double charWidth = gfx.MeasureString(ch.ToString(), font).Width;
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
                        currentWidth = gfx.MeasureString(current.ToString(), font).Width;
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

    private static XColor ToXColor(PptColor color) => XColor.FromArgb(color.R, color.G, color.B);

    private sealed class LayoutLine
    {
        public double Indent { get; init; }
        public double Y { get; init; }
        public string Text { get; init; } = "";
        public XFont Font { get; init; } = null!;
        public XBrush Brush { get; init; } = null!;
        public double LineHeight { get; init; }
        public double Width { get; init; }
        public PptTextAlign Align { get; init; }
        public double AvailableWidth { get; init; }
    }

    private sealed class FontProvider
    {
        private readonly Dictionary<(string, double, XFontStyleEx), XFont> _cache = new();
        private readonly Dictionary<string, string> _resolved = new(StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> AllowedLatinFamilies = new(StringComparer.OrdinalIgnoreCase)
        {
            "Arial", "Arial Black", "Calibri", "Calibri Light", "Times New Roman", "Segoe UI",
            "Georgia", "Verdana", "Consolas", "Courier New", "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC",
        };

        private static readonly string[] CjkCapableFamilies = { "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC" };

        public XFont Get(string? requested, double size, bool bold, bool italic, bool hasCjk)
        {
            size = Math.Clamp(Math.Round(size, 1), 4, 200);
            string family = Resolve(requested, hasCjk);
            XFontStyleEx style = bold && italic ? XFontStyleEx.BoldItalic
                : bold ? XFontStyleEx.Bold
                : italic ? XFontStyleEx.Italic
                : XFontStyleEx.Regular;
            var key = (family, size, style);
            if (!_cache.TryGetValue(key, out XFont? font))
            {
                try
                {
                    font = new XFont(family, size, style, new XPdfFontOptions(PdfFontEncoding.Unicode));
                }
                catch
                {
                    font = new XFont(PdfLayout.BodyFamily, size, style, new XPdfFontOptions(PdfFontEncoding.Unicode));
                }
                _cache[key] = font;
            }
            return font;
        }

        private string Resolve(string? requested, bool hasCjk)
        {
            if (hasCjk)
            {
                if (!string.IsNullOrWhiteSpace(requested) && CjkCapableFamilies.Contains(requested, StringComparer.OrdinalIgnoreCase))
                    return requested;
                return PdfLayout.BodyFamily;
            }

            if (string.IsNullOrWhiteSpace(requested) || !AllowedLatinFamilies.Contains(requested))
                return "Arial";

            if (_resolved.TryGetValue(requested, out string? resolved))
                return resolved;

            try
            {
                _ = new XFont(requested, 10, XFontStyleEx.Regular, new XPdfFontOptions(PdfFontEncoding.Unicode));
                resolved = requested;
            }
            catch
            {
                resolved = "Arial";
            }
            _resolved[requested] = resolved;
            return resolved;
        }
    }
}

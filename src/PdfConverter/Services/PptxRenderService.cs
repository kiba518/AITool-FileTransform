using System.Text;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

namespace PdfConverter.Services;

/// <summary>把幻灯片模型绘制为 PDF：支持渐变/图片背景、富文本（多 run 混合样式）、图片裁剪/翻转、表格样式与预设形状。</summary>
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

            var fullRect = new XRect(0, 0, document.WidthPt, document.HeightPt);
            gfx.DrawRectangle(XBrushes.White, fullRect);

            if (slide.BackgroundImage is { Length: > 0 } bgBytes)
            {
                try
                {
                    using var ms = new MemoryStream(bgBytes);
                    using XImage bg = XImage.FromStream(ms);
                    gfx.DrawImage(bg, fullRect);
                }
                catch
                {
                    if (slide.BackgroundFill is not null)
                        DrawFill(gfx, fullRect, null, slide.BackgroundFill);
                }
            }
            else if (slide.BackgroundFill is not null)
            {
                DrawFill(gfx, fullRect, null, slide.BackgroundFill);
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
        if (shape.FlipH || shape.FlipV)
        {
            double cx = shape.X + shape.Width / 2;
            double cy = shape.Y + shape.Height / 2;
            gfx.TranslateTransform(cx, cy);
            gfx.ScaleTransform(shape.FlipH ? -1 : 1, shape.FlipV ? -1 : 1);
            gfx.TranslateTransform(-cx, -cy);
        }
        if (Math.Abs(shape.Rotation) > 0.01)
        {
            double cx = shape.X + shape.Width / 2;
            double cy = shape.Y + shape.Height / 2;
            gfx.RotateAtTransform(shape.Rotation, new XPoint(cx, cy));
        }

        switch (shape.Kind)
        {
            case PptShapeKind.Picture:
                DrawPicture(gfx, shape);
                break;

            case PptShapeKind.Table:
                DrawTable(gfx, shape, fonts);
                break;

            case PptShapeKind.Line:
                DrawLine(gfx, shape);
                break;

            case PptShapeKind.Text:
                if (shape.Text is not null)
                    DrawTextBody(gfx, shape, fonts);
                break;

            default:
                DrawBox(gfx, shape, fonts);
                break;
        }

        gfx.Restore();
    }

    private static void DrawPicture(XGraphics gfx, PptShape shape)
    {
        if (shape.ImageBytes is not { Length: > 0 })
            return;
        try
        {
            using var ms = new MemoryStream(shape.ImageBytes);
            using XImage image = XImage.FromStream(ms);
            double cropL = Math.Clamp(shape.CropLeft, 0, 0.98);
            double cropT = Math.Clamp(shape.CropTop, 0, 0.98);
            double cropR = Math.Clamp(shape.CropRight, 0, 0.98);
            double cropB = Math.Clamp(shape.CropBottom, 0, 0.98);
            var dest = new XRect(shape.X, shape.Y, shape.Width, shape.Height);
            if (cropL > 0 || cropT > 0 || cropR > 0 || cropB > 0)
            {
                double visibleW = Math.Max(0.02, 1 - cropL - cropR);
                double visibleH = Math.Max(0.02, 1 - cropT - cropB);
                double fullW = shape.Width / visibleW;
                double fullH = shape.Height / visibleH;
                double fx = shape.X - cropL * fullW;
                double fy = shape.Y - cropT * fullH;
                gfx.Save();
                gfx.IntersectClip(dest);
                gfx.DrawImage(image, fx, fy, fullW, fullH);
                gfx.Restore();
            }
            else
            {
                gfx.DrawImage(image, dest);
            }
        }
        catch
        {
            // 无法解析的图片跳过
        }
    }

    private static void DrawLine(XGraphics gfx, PptShape shape)
    {
        if (!shape.LineColor.HasValue)
            return;
        var pen = new XPen(ToXColor(shape.LineColor.Value), Math.Max(0.25, shape.LineWidthPt));
        if (shape.LineDash)
            pen.DashStyle = XDashStyle.Dash;
        gfx.DrawLine(pen, shape.X, shape.Y, shape.X + shape.Width, shape.Y + shape.Height);
    }

    private static void DrawBox(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        var rect = new XRect(shape.X, shape.Y, shape.Width, shape.Height);
        XGraphicsPath? path = BuildShapePath(shape, rect);

        // 形状内图片填充（blipFill）或普通填充
        if (shape.ImageBytes is { Length: > 0 } imageBytes)
        {
            try
            {
                using var ms = new MemoryStream(imageBytes);
                using XImage image = XImage.FromStream(ms);
                gfx.Save();
                if (path is not null)
                    gfx.IntersectClip(path);
                else
                    gfx.IntersectClip(rect);
                gfx.DrawImage(image, rect);
                gfx.Restore();
            }
            catch
            {
                // 图片填充失败时回退到纯色填充
                if (shape.Fill is not null)
                    DrawFill(gfx, rect, path, shape.Fill);
            }
        }
        else if (shape.Fill is not null)
        {
            DrawFill(gfx, rect, path, shape.Fill);
        }

        if (shape.LineColor.HasValue)
        {
            var pen = new XPen(ToXColor(shape.LineColor.Value), Math.Max(0.25, shape.LineWidthPt));
            if (shape.LineDash)
                pen.DashStyle = XDashStyle.Dash;
            if (path is not null)
                gfx.DrawPath(pen, path);
            else
                gfx.DrawRectangle(pen, rect);
        }

        if (shape.Text is not null)
            DrawTextBody(gfx, shape, fonts);
    }

    private static XGraphicsPath? BuildShapePath(PptShape shape, XRect rect)
    {
        switch (shape.Kind)
        {
            case PptShapeKind.Rectangle:
            case PptShapeKind.Text:
                return null;

            case PptShapeKind.Ellipse:
            {
                var path = new XGraphicsPath();
                path.AddEllipse(rect);
                return path;
            }

            case PptShapeKind.Polygon when shape.PolygonPoints is { Count: >= 3 }:
            {
                var path = new XGraphicsPath();
                var points = shape.PolygonPoints
                    .Select(p => new XPoint(rect.X + p.X * rect.Width, rect.Y + p.Y * rect.Height))
                    .ToArray();
                path.AddPolygon(points);
                return path;
            }

            case PptShapeKind.RoundRectangle:
            {
                double radius = Math.Clamp(shape.CornerRadiusPt, 0, Math.Min(rect.Width, rect.Height) / 2);
                var path = new XGraphicsPath();
                if (radius < 0.5)
                {
                    path.AddRectangle(rect);
                    return path;
                }
                var points = new List<XPoint>();
                void Arc(double cx, double cy, double startDeg, double endDeg)
                {
                    const int steps = 6;
                    for (int i = 0; i <= steps; i++)
                    {
                        double angle = (startDeg + (endDeg - startDeg) * i / steps) * Math.PI / 180.0;
                        points.Add(new XPoint(cx + Math.Cos(angle) * radius, cy + Math.Sin(angle) * radius));
                    }
                }
                Arc(rect.X + radius, rect.Y + radius, 180, 270);
                Arc(rect.Right - radius, rect.Y + radius, 270, 360);
                Arc(rect.Right - radius, rect.Bottom - radius, 0, 90);
                Arc(rect.X + radius, rect.Bottom - radius, 90, 180);
                path.AddPolygon(points.ToArray());
                return path;
            }

            default:
                return null;
        }
    }

    private static void DrawFill(XGraphics gfx, XRect rect, XGraphicsPath? path, PptFill fill)
    {
        if (fill.IsGradient && fill.GradientStops is { Count: >= 2 })
        {
            DrawGradientFill(gfx, rect, path, fill);
            return;
        }
        PptColor color = fill.Color ?? fill.GradientStops?[0].Color ?? PptColor.White;
        var brush = new XSolidBrush(ToXColor(color));
        if (path is not null)
            gfx.DrawPath(brush, path);
        else
            gfx.DrawRectangle(brush, rect);
    }

    private static void DrawGradientFill(XGraphics gfx, XRect rect, XGraphicsPath? path, PptFill fill)
    {
        var stops = fill.GradientStops!;
        double angleRad = fill.GradientAngleDeg * Math.PI / 180.0;
        double dx = Math.Cos(angleRad);
        double dy = Math.Sin(angleRad);
        double cx = rect.X + rect.Width / 2;
        double cy = rect.Y + rect.Height / 2;
        double length = Math.Abs(rect.Width * dx) + Math.Abs(rect.Height * dy);
        if (length < 0.01)
            length = rect.Width;

        gfx.Save();
        if (path is not null)
            gfx.IntersectClip(path);
        else
            gfx.IntersectClip(rect);

        if (stops.Count == 2)
        {
            var start = new XPoint(cx - dx * length / 2, cy - dy * length / 2);
            var end = new XPoint(cx + dx * length / 2, cy + dy * length / 2);
            var brush = new XLinearGradientBrush(start, end, ToXColor(stops[0].Color), ToXColor(stops[^1].Color));
            gfx.DrawRectangle(brush, rect);
        }
        else
        {
            // 多色标渐变：按主方向分带绘制
            bool vertical = Math.Abs(dy) >= Math.Abs(dx);
            const int bands = 64;
            for (int i = 0; i < bands; i++)
            {
                double t0 = i / (double)bands;
                double t1 = (i + 1) / (double)bands;
                PptColor color = SampleGradient(stops, (t0 + t1) / 2);
                var brush = new XSolidBrush(ToXColor(color));
                if (vertical)
                {
                    bool reverse = dy < 0;
                    double y0 = rect.Y + (reverse ? 1 - t1 : t0) * rect.Height;
                    double h = (t1 - t0) * rect.Height;
                    gfx.DrawRectangle(brush, new XRect(rect.X, y0, rect.Width, h + 0.6));
                }
                else
                {
                    bool reverse = dx < 0;
                    double x0 = rect.X + (reverse ? 1 - t1 : t0) * rect.Width;
                    double w = (t1 - t0) * rect.Width;
                    gfx.DrawRectangle(brush, new XRect(x0, rect.Y, w + 0.6, rect.Height));
                }
            }
        }
        gfx.Restore();
    }

    private static PptColor SampleGradient(List<PptGradientStop> stops, double t)
    {
        t = Math.Clamp(t, 0, 1);
        if (t <= stops[0].Position)
            return stops[0].Color;
        if (t >= stops[^1].Position)
            return stops[^1].Color;
        for (int i = 0; i < stops.Count - 1; i++)
        {
            PptGradientStop a = stops[i];
            PptGradientStop b = stops[i + 1];
            if (t >= a.Position && t <= b.Position)
            {
                double span = b.Position - a.Position;
                double f = span <= 1e-9 ? 0 : (t - a.Position) / span;
                return new PptColor(
                    (byte)Math.Round(a.Color.R + (b.Color.R - a.Color.R) * f),
                    (byte)Math.Round(a.Color.G + (b.Color.G - a.Color.G) * f),
                    (byte)Math.Round(a.Color.B + (b.Color.B - a.Color.B) * f));
            }
        }
        return stops[^1].Color;
    }

    // ------------------------------------------------------------------ 文字

    private sealed class TextToken
    {
        public string Text { get; init; } = "";
        public XFont Font { get; init; } = null!;
        public XBrush Brush { get; init; } = null!;
        public double Width { get; set; }
        public double FontSize { get; init; }
        public bool IsSpace { get; init; }
        public bool IsBreak { get; init; }
    }

    private sealed class RichLine
    {
        public List<(TextToken Token, double Offset)> Items { get; } = new();
        public double Width { get; set; }
        public double MaxFontSize { get; set; }
        public double Height { get; set; }
        public double TextStartOffset { get; set; }
        public double AvailableWidth { get; set; }
        public PptTextAlign Align { get; set; }
        public bool IsBullet { get; set; }
        public double BulletXOffset { get; set; }
        public XFont? BulletFont { get; set; }
        public XBrush? BulletBrush { get; set; }
        public string? BulletText { get; set; }
    }

    private static void DrawTextBody(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        PptTextBody body = shape.Text!;
        if (body.Paragraphs.Count == 0)
            return;

        double contentX = shape.X + body.LeftInsetPt;
        double contentY = shape.Y + body.TopInsetPt;
        double contentW = Math.Max(8, shape.Width - body.LeftInsetPt - body.RightInsetPt);
        double contentH = Math.Max(8, shape.Height - body.TopInsetPt - body.BottomInsetPt);

        var lines = new List<RichLine>();
        double cursorY = 0;
        double defaultSize = body.DefaultFontSize;
        XFont defaultFont = fonts.Get(body.DefaultFontFamily, defaultSize, body.DefaultBold, body.DefaultItalic, false);

        foreach (PptParagraph para in body.Paragraphs)
        {
            cursorY += para.SpaceBeforePt;
            bool hasBullet = para.IsBullet && !string.IsNullOrEmpty(para.BulletChar);
            double marL = para.MarginLeftPt;
            double indent = para.IndentPt;
            double firstLineOffset = hasBullet ? marL : marL + indent;
            double otherLineOffset = marL;
            if (firstLineOffset < 0)
                firstLineOffset = 0;
            if (otherLineOffset < 0)
                otherLineOffset = 0;
            double firstAvail = Math.Max(10, contentW - firstLineOffset);
            double otherAvail = Math.Max(10, contentW - otherLineOffset);

            List<TextToken> tokens = TokenizeParagraph(para, body, fonts);
            var paraLines = LayoutParagraphLines(gfx, tokens, para, firstAvail, otherAvail, defaultSize, body.WordWrap);

            bool first = true;
            foreach (RichLine line in paraLines)
            {
                line.TextStartOffset = first ? firstLineOffset : otherLineOffset;
                line.AvailableWidth = first ? firstAvail : otherAvail;
                line.Align = para.Align;
                if (first && hasBullet)
                {
                    line.IsBullet = true;
                    line.BulletText = para.BulletChar;
                    line.BulletXOffset = marL + indent;
                    PptRun? styleRun = para.Runs.FirstOrDefault(r => r.Text.Length > 0 && r.Text != "\n");
                    double bulletSize = styleRun?.FontSize ?? defaultSize;
                    bool bulletCjk = (para.BulletChar ?? "•").Any(PdfTextService.IsCjk);
                    line.BulletFont = bulletCjk && styleRun is not null
                        ? fonts.Get(styleRun.FontFamily, bulletSize, styleRun.Bold, styleRun.Italic, true)
                        : fonts.Get("Arial", bulletSize, styleRun?.Bold ?? false, false, false);
                    line.BulletBrush = new XSolidBrush(ToXColor(styleRun?.Color ?? body.DefaultColor));
                }
                first = false;
                lines.Add(line);
                cursorY += line.Height;
            }

            if (paraLines.Count == 0)
            {
                double emptyHeight = defaultSize * 1.22 * para.LineSpacing;
                lines.Add(new RichLine
                {
                    TextStartOffset = otherLineOffset,
                    AvailableWidth = otherAvail,
                    Align = para.Align,
                    MaxFontSize = defaultSize,
                    Height = emptyHeight,
                });
                cursorY += emptyHeight;
            }

            cursorY += para.SpaceAfterPt;
        }

        double totalHeight = cursorY;
        double startY = contentY;
        if (body.Anchor == PptVerticalAnchor.Middle)
            startY = contentY + Math.Max(0, (contentH - totalHeight) / 2);
        else if (body.Anchor == PptVerticalAnchor.Bottom)
            startY = contentY + Math.Max(0, contentH - totalHeight);

        gfx.Save();
        gfx.IntersectClip(new XRect(shape.X, shape.Y, shape.Width, shape.Height));
        double y = startY;
        foreach (RichLine line in lines)
        {
            double alignOffset = 0;
            if (line.TextStartOffset >= 0 && line.Width > 0)
            {
                if (line.Align == PptTextAlign.Center)
                    alignOffset = Math.Max(0, (line.AvailableWidth - line.Width) / 2);
                else if (line.Align == PptTextAlign.Right)
                    alignOffset = Math.Max(0, line.AvailableWidth - line.Width);
            }

            if (line.IsBullet && line.BulletFont is not null && line.BulletBrush is not null && !string.IsNullOrEmpty(line.BulletText))
            {
                double bulletX = contentX + line.BulletXOffset;
                gfx.DrawString(line.BulletText, line.BulletFont, line.BulletBrush, new XPoint(bulletX, y), XStringFormats.TopLeft);
            }

            foreach (var (token, offset) in line.Items)
            {
                if (token.IsBreak || token.Text.Length == 0)
                    continue;
                double x = contentX + line.TextStartOffset + alignOffset + offset;
                gfx.DrawString(token.Text, token.Font, token.Brush, new XPoint(x, y), XStringFormats.TopLeft);
            }
            y += line.Height;
        }
        gfx.Restore();
    }

    private static List<TextToken> TokenizeParagraph(PptParagraph para, PptTextBody body, FontProvider fonts)
    {
        var tokens = new List<TextToken>();
        foreach (PptRun run in para.Runs)
        {
            if (run.Text.Length == 0)
                continue;
            double fontSize = Math.Clamp(run.FontSize, 4, 400);
            bool hasCjk = run.Text.Any(PdfTextService.IsCjk);
            XFont font = fonts.Get(run.FontFamily ?? body.DefaultFontFamily, fontSize, run.Bold, run.Italic, hasCjk);
            var brush = new XSolidBrush(ToXColor(run.Color));

            var buffer = new StringBuilder();
            void FlushWord()
            {
                if (buffer.Length == 0)
                    return;
                tokens.Add(new TextToken { Text = buffer.ToString(), Font = font, Brush = brush, FontSize = fontSize, IsSpace = false });
                buffer.Clear();
            }

            foreach (char ch in run.Text)
            {
                if (ch == '\n')
                {
                    FlushWord();
                    tokens.Add(new TextToken { Text = "\n", Font = font, Brush = brush, FontSize = fontSize, IsBreak = true });
                }
                else if (ch == ' ' || ch == '\t' || ch == '\u00A0')
                {
                    FlushWord();
                    string space = ch == '\t' ? "    " : " ";
                    tokens.Add(new TextToken { Text = space, Font = font, Brush = brush, FontSize = fontSize, IsSpace = true });
                }
                else if (PdfTextService.IsCjk(ch))
                {
                    FlushWord();
                    tokens.Add(new TextToken { Text = ch.ToString(), Font = font, Brush = brush, FontSize = fontSize });
                }
                else
                {
                    buffer.Append(ch);
                }
            }
            FlushWord();
        }
        return tokens;
    }

    private static double MeasureToken(XGraphics gfx, TextToken token)
    {
        if (token.IsBreak)
            return 0;
        double width = gfx.MeasureString(token.Text, token.Font).Width;
        return width;
    }

    private static List<RichLine> LayoutParagraphLines(
        XGraphics gfx,
        List<TextToken> tokens,
        PptParagraph para,
        double firstAvail,
        double otherAvail,
        double defaultFontSize,
        bool wordWrap)
    {
        if (!wordWrap)
        {
            firstAvail = 1_000_000;
            otherAvail = 1_000_000;
        }
        var lines = new List<RichLine>();
        RichLine current = NewLine();
        bool hasContent = false;
        double avail = firstAvail;
        int lineCount = 0;

        RichLine NewLine() => new RichLine
        {
            Align = para.Align,
            MaxFontSize = defaultFontSize,
        };

        void FinishLine(bool forceEmpty)
        {
            // 去掉行尾空白 token 的宽度
            while (current.Items.Count > 0 && current.Items[^1].Token.IsSpace)
            {
                current.Width -= current.Items[^1].Token.Width;
                current.Items.RemoveAt(current.Items.Count - 1);
            }
            if (current.Items.Count > 0 || forceEmpty)
            {
                double size = Math.Max(1, current.MaxFontSize);
                current.Height = size * 1.22 * para.LineSpacing;
                lines.Add(current);
            }
            lineCount++;
            current = NewLine();
            avail = otherAvail;
            hasContent = false;
        }

        foreach (TextToken token in tokens)
        {
            if (token.IsBreak)
            {
                FinishLine(forceEmpty: true);
                continue;
            }
            token.Width = MeasureToken(gfx, token);

            if (token.IsSpace)
            {
                if (!hasContent)
                    continue; // 行首空格不占位
                if (current.Width + token.Width > avail)
                {
                    FinishLine(forceEmpty: false);
                    continue;
                }
                current.Items.Add((token, current.Width));
                current.Width += token.Width;
                continue;
            }

            if (hasContent && current.Width + token.Width > avail)
            {
                FinishLine(forceEmpty: false);
            }

            if (token.Width > avail && token.Text.Length > 1)
            {
                // 超长 token 按字符拆分
                foreach (char ch in token.Text)
                {
                    double cw = gfx.MeasureString(ch.ToString(), token.Font).Width;
                    if (hasContent && current.Width + cw > avail)
                        FinishLine(forceEmpty: false);
                    var charToken = new TextToken
                    {
                        Text = ch.ToString(),
                        Font = token.Font,
                        Brush = token.Brush,
                        FontSize = token.FontSize,
                        Width = cw,
                    };
                    current.Items.Add((charToken, current.Width));
                    current.Width += cw;
                    current.MaxFontSize = Math.Max(current.MaxFontSize, charToken.FontSize);
                    hasContent = true;
                }
                continue;
            }

            current.Items.Add((token, current.Width));
            current.Width += token.Width;
            current.MaxFontSize = Math.Max(current.MaxFontSize, token.FontSize);
            hasContent = true;
        }

        if (hasContent || current.Items.Count > 0)
            FinishLine(forceEmpty: false);

        return lines;
    }

    // ------------------------------------------------------------------ 表格

    private static void DrawTable(XGraphics gfx, PptShape shape, FontProvider fonts)
    {
        if (shape.Rows is null || shape.ColumnWidthsPt is null || shape.ColumnWidthsPt.Count == 0)
            return;

        int columnCount = shape.ColumnWidthsPt.Count;
        double totalWidth = shape.ColumnWidthsPt.Sum();
        double scale = totalWidth > 0 ? shape.Width / totalWidth : 1;
        double[] columnWidths = shape.ColumnWidthsPt.Select(w => w * scale).ToArray();

        var borderPen = new XPen(XColor.FromArgb(180, 185, 195), 0.6);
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
                    double fontSize = Math.Clamp(cell.FontSize, 5, 100);
                    const double padding = 5;
                    double available = Math.Max(8, cellWidth - padding * 2);
                    var textLines = new List<(string Text, XFont Font, double Width)>();
                    foreach (string rawLine in cell.Text.Replace("\r\n", "\n").Split('\n'))
                    {
                        bool hasCjk = rawLine.Any(PdfTextService.IsCjk);
                        XFont font = fonts.Get(null, fontSize, cell.Bold, false, hasCjk);
                        foreach (string wrapped in WrapText(gfx, rawLine, font, available))
                            textLines.Add((wrapped, font, wrapped.Length > 0 ? gfx.MeasureString(wrapped, font).Width : 0));
                    }
                    double lineHeight = fontSize * 1.3;
                    double totalTextHeight = textLines.Count * lineHeight;
                    double textY = y + Math.Max(padding, (rowHeight - totalTextHeight) / 2);
                    var brush = new XSolidBrush(ToXColor(cell.TextColor ?? PptColor.Black));

                    gfx.Save();
                    gfx.IntersectClip(rect);
                    foreach (var (text, font, textWidth) in textLines)
                    {
                        if (text.Length > 0)
                        {
                            double textX = x + padding;
                            if (cell.Align == PptTextAlign.Center)
                                textX += Math.Max(0, (available - textWidth) / 2);
                            else if (cell.Align == PptTextAlign.Right)
                                textX += Math.Max(0, available - textWidth);
                            gfx.DrawString(text, font, brush, new XPoint(textX, textY), XStringFormats.TopLeft);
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

    private sealed class FontProvider
    {
        private readonly Dictionary<(string, double, XFontStyleEx), XFont> _cache = new();
        private readonly Dictionary<string, string> _resolved = new(StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> AllowedLatinFamilies = new(StringComparer.OrdinalIgnoreCase)
        {
            "Arial", "Arial Black", "Calibri", "Calibri Light", "Times New Roman", "Segoe UI",
            "Georgia", "Verdana", "Consolas", "Courier New", "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC",
            "楷体", "KaiTi", "仿宋", "FangSong",
        };

        private static readonly string[] CjkCapableFamilies = { "DengXian", "等线", "SimHei", "黑体", "Noto Sans SC", "楷体", "KaiTi", "仿宋", "FangSong" };

        public XFont Get(string? requested, double size, bool bold, bool italic, bool hasCjk)
        {
            size = Math.Clamp(Math.Round(size, 1), 4, 400);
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

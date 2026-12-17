using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PdfConverter.Services;

/// <summary>读取 .pptx 为幻灯片模型：文字、图片、表格、常见形状、背景与备注。</summary>
public static class PptxReader
{
    private const double EmuPerPoint = 12700.0;

    public static PptDocument Read(string pptxPath, CancellationToken ct)
    {
        using PresentationDocument document = PresentationDocument.Open(pptxPath, false);
        PresentationPart presentationPart = document.PresentationPart
            ?? throw new InvalidOperationException("无法读取 PPTX 文件：缺少演示文稿内容。");
        P.Presentation? presentation = presentationPart.Presentation;
        if (presentation is null)
            throw new InvalidOperationException("无法读取 PPTX 文件内容。");

        var result = new PptDocument
        {
            WidthPt = (double)(presentation.SlideSize?.Cx?.Value ?? 12192000) / EmuPerPoint,
            HeightPt = (double)(presentation.SlideSize?.Cy?.Value ?? 6858000) / EmuPerPoint,
        };
        if (result.WidthPt <= 1 || result.HeightPt <= 1)
        {
            result.WidthPt = 960;
            result.HeightPt = 540;
        }

        var slideIds = presentation.SlideIdList?.Elements<P.SlideId>().ToList() ?? new List<P.SlideId>();
        int number = 0;
        foreach (P.SlideId slideId in slideIds)
        {
            ct.ThrowIfCancellationRequested();
            string relId = slideId.RelationshipId?.Value ?? "";
            if (relId.Length == 0)
                continue;

            SlidePart? slidePart;
            try
            {
                slidePart = presentationPart.GetPartById(relId) as SlidePart;
            }
            catch
            {
                slidePart = null;
            }
            if (slidePart?.Slide is null)
                continue;

            number++;
            result.Slides.Add(ReadSlide(slidePart, number, ct));
        }
        return result;
    }

    private static PptSlide ReadSlide(SlidePart slidePart, int number, CancellationToken ct)
    {
        P.Slide slide = slidePart.Slide!;
        SlideLayoutPart? layoutPart = slidePart.SlideLayoutPart;
        P.SlideLayout? layout = layoutPart?.SlideLayout;
        SlideMasterPart? masterPart = layoutPart?.SlideMasterPart;
        P.SlideMaster? master = masterPart?.SlideMaster;

        var ctx = new ColorContext(masterPart, master);
        var result = new PptSlide { Number = number };

        bool hasBackground =
            ReadBackground(slidePart, slide.CommonSlideData, ctx, result) ||
            ReadBackground(layoutPart, layout?.CommonSlideData, ctx, result) ||
            ReadBackground(masterPart, master?.CommonSlideData, ctx, result);
        if (!hasBackground && result.BackgroundImage is null)
            result.BackgroundColor = PptColor.White;

        P.ShapeTree? tree = slide.CommonSlideData?.ShapeTree;
        if (tree is not null)
            ParseShapeTree(tree, slidePart, layout, ctx, Affine.Identity, result, ct);

        // 备注页文字
        NotesSlidePart? notesPart = slidePart.NotesSlidePart;
        P.NotesSlide? notesSlide = notesPart?.NotesSlide;
        P.ShapeTree? notesTree = notesSlide?.CommonSlideData?.ShapeTree;
        if (notesTree is not null)
        {
            foreach (OpenXmlElement element in notesTree.ChildElements)
            {
                if (element is not P.Shape shape)
                    continue;
                var ph = shape.Descendants<P.PlaceholderShape>().FirstOrDefault();
                string phType = (ph?.Type?.ToString() ?? "").ToLowerInvariant();
                if (phType.Contains("number") || phType.Contains("image") || phType.Contains("header") ||
                    phType.Contains("footer") || phType.Contains("date"))
                    continue;
                string text = ExtractShapeText(shape);
                if (text.Length > 0)
                    result.Notes.Add(text);
            }
        }

        return result;
    }

    // ------------------------------------------------------------------ 背景

    private static bool ReadBackground(OpenXmlPart? owner, P.CommonSlideData? cSld, ColorContext ctx, PptSlide slide)
    {
        P.Background? background = cSld?.Background;
        if (background is null || owner is null)
            return false;

        P.BackgroundProperties? bgPr = background.BackgroundProperties;
        if (bgPr is not null)
        {
            var solid = bgPr.GetFirstChild<A.SolidFill>();
            if (solid is not null)
            {
                PptColor? color = ctx.ReadColorChoice(solid);
                if (color is not null)
                {
                    slide.BackgroundColor = color;
                    return true;
                }
            }
            var gradient = bgPr.GetFirstChild<A.GradientFill>();
            if (gradient is not null)
            {
                A.GradientStop? stop = gradient.GradientStopList?.Elements<A.GradientStop>().FirstOrDefault();
                PptColor? color = stop is null ? null : ctx.ReadColorChoice(stop);
                if (color is not null)
                {
                    slide.BackgroundColor = color;
                    return true;
                }
            }
            var blipFill = bgPr.GetFirstChild<A.BlipFill>();
            if (blipFill is not null)
            {
                string? relId = blipFill.GetFirstChild<A.Blip>()?.Embed?.Value;
                byte[]? bytes = ReadImagePart(owner, relId);
                if (bytes is not null)
                {
                    slide.BackgroundImage = bytes;
                    return true;
                }
            }
            return false;
        }

        P.BackgroundStyleReference? bgRef = background.BackgroundStyleReference;
        if (bgRef is not null)
        {
            PptColor? color = ctx.ReadColorChoice(bgRef);
            if (color is not null)
            {
                slide.BackgroundColor = color;
                return true;
            }
        }
        return false;
    }

    private static byte[]? ReadImagePart(OpenXmlPart owner, string? relId)
    {
        if (string.IsNullOrEmpty(relId))
            return null;
        try
        {
            if (owner.GetPartById(relId) is ImagePart imagePart)
            {
                using Stream stream = imagePart.GetStream();
                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                return ms.ToArray();
            }
        }
        catch
        {
            // 忽略损坏的图片关系
        }
        return null;
    }

    // ------------------------------------------------------------------ 形状

    private static void ParseShapeTree(
        P.ShapeTree tree,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        ColorContext ctx,
        Affine tf,
        PptSlide slide,
        CancellationToken ct)
    {
        foreach (OpenXmlElement child in tree.ChildElements)
            ParseShapeElement(child, owner, layout, ctx, tf, slide, ct);
    }

    private static void ParseShapeElement(
        OpenXmlElement element,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        ColorContext ctx,
        Affine tf,
        PptSlide slide,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        switch (element)
        {
            case P.GroupShape group:
            {
                Affine childTf = tf;
                A.TransformGroup? tg = group.GroupShapeProperties?.TransformGroup;
                if (tg is not null)
                {
                    long ox = tg.Offset?.X?.Value ?? 0;
                    long oy = tg.Offset?.Y?.Value ?? 0;
                    long ex = tg.Extents?.Cx?.Value ?? 0;
                    long ey = tg.Extents?.Cy?.Value ?? 0;
                    long cox = tg.ChildOffset?.X?.Value ?? 0;
                    long coy = tg.ChildOffset?.Y?.Value ?? 0;
                    long cex = tg.ChildExtents?.Cx?.Value ?? 0;
                    long cey = tg.ChildExtents?.Cy?.Value ?? 0;
                    if (ex > 0 && ey > 0 && cex > 0 && cey > 0)
                        childTf = tf.ComposeGroup(ox, oy, ex, ey, cox, coy, cex, cey);
                }
                foreach (OpenXmlElement child in group.ChildElements)
                    ParseShapeElement(child, owner, layout, ctx, childTf, slide, ct);
                break;
            }
            case P.Shape shape:
                ParseShape(shape, owner, layout, ctx, tf, slide);
                break;
            case P.Picture picture:
                ParsePicture(picture, owner, ctx, tf, slide);
                break;
            case P.GraphicFrame frame:
                ParseGraphicFrame(frame, ctx, tf, slide);
                break;
            case P.ConnectionShape connector:
                ParseConnector(connector, ctx, tf, slide);
                break;
        }
    }

    private static void ParseShape(
        P.Shape shape,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        ColorContext ctx,
        Affine tf,
        PptSlide slide)
    {
        P.ShapeProperties? spPr = shape.ShapeProperties;
        P.PlaceholderShape? placeholder = shape.Descendants<P.PlaceholderShape>().FirstOrDefault();
        string phType = placeholder?.Type?.ToString() ?? "";
        string phIdx = placeholder?.Index?.ToString() ?? "";

        A.Transform2D? xfrm = spPr?.Transform2D;
        if (xfrm is null && layout is not null)
            xfrm = FindPlaceholderTransform(layout, phType, phIdx);

        PptTextBody? text = ParseTextBody(shape.TextBody, PlaceholderFontSize(phType), null, tf, ctx);
        bool hasText = text is not null && text.Paragraphs.Any(p => p.HasText);
        if (!hasText)
            text = null;

        string preset = spPr?.GetFirstChild<A.PresetGeometry>()?.Preset?.ToString()?.ToLowerInvariant() ?? "";
        PptColor? fill = ReadFill(spPr, ctx);
        PptColor? lineColor = null;
        double lineWidth = 1;
        A.Outline? outline = spPr?.GetFirstChild<A.Outline>();
        if (outline is not null && outline.GetFirstChild<A.NoFill>() is null)
        {
            lineColor = ctx.ReadColorChoice(outline);
            if (lineColor is not null)
                lineWidth = Math.Max(0.5, (outline.Width?.Value ?? 9525) / EmuPerPoint);
        }

        if (xfrm is null || !TryGetRect(xfrm, tf, out double x, out double y, out double w, out double h))
            return;
        if (!hasText && fill is null && lineColor is null && preset.Length == 0)
            return;

        bool isTitle = phType.Contains("title", StringComparison.OrdinalIgnoreCase);
        PptShapeKind kind;
        if (preset.Contains("ellipse") || preset.Contains("circle"))
            kind = PptShapeKind.Ellipse;
        else if (preset.Contains("roundrect"))
            kind = PptShapeKind.RoundRectangle;
        else if (preset.Contains("line") || preset.Contains("connector"))
            kind = PptShapeKind.Line;
        else if (fill is null && lineColor is null)
            kind = PptShapeKind.Text;
        else
            kind = PptShapeKind.Rectangle;

        slide.Shapes.Add(new PptShape
        {
            Kind = kind,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            Rotation = (xfrm.Rotation?.Value ?? 0) / 60000.0,
            Fill = fill,
            LineColor = lineColor,
            LineWidthPt = lineWidth,
            Text = text,
            IsTitle = isTitle,
        });
    }

    private static void ParsePicture(P.Picture picture, OpenXmlPart owner, ColorContext ctx, Affine tf, PptSlide slide)
    {
        A.Transform2D? xfrm = picture.ShapeProperties?.Transform2D;
        if (xfrm is null || !TryGetRect(xfrm, tf, out double x, out double y, out double w, out double h))
            return;
        string? relId = picture.BlipFill?.Blip?.Embed?.Value;
        byte[]? bytes = ReadImagePart(owner, relId);
        if (bytes is null)
            return;

        slide.Shapes.Add(new PptShape
        {
            Kind = PptShapeKind.Picture,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            Rotation = (xfrm.Rotation?.Value ?? 0) / 60000.0,
            ImageBytes = bytes,
        });
    }

    private static void ParseGraphicFrame(P.GraphicFrame frame, ColorContext ctx, Affine tf, PptSlide slide)
    {
        P.Transform? transform = frame.Transform;
        if (transform is null)
            return;
        long ox = transform.Offset?.X?.Value ?? 0;
        long oy = transform.Offset?.Y?.Value ?? 0;
        long ex = transform.Extents?.Cx?.Value ?? 0;
        long ey = transform.Extents?.Cy?.Value ?? 0;
        if (ex <= 0 || ey <= 0)
            return;

        var (x1, y1) = tf.Map(ox, oy);
        var (x2, y2) = tf.Map(ox + ex, oy + ey);
        double x = Math.Min(x1, x2) / EmuPerPoint;
        double y = Math.Min(y1, y2) / EmuPerPoint;
        double w = Math.Abs(x2 - x1) / EmuPerPoint;
        double h = Math.Abs(y2 - y1) / EmuPerPoint;

        A.Table? table = frame.Graphic?.GetFirstChild<A.GraphicData>()?.GetFirstChild<A.Table>();
        if (table is null)
            return;

        var columnWidths = table.GetFirstChild<A.TableGrid>()?.Elements<A.GridColumn>()
            .Select(c => (c.Width?.Value ?? 0) / EmuPerPoint * tf.Scale)
            .ToList() ?? new List<double>();

        var rows = new List<PptTableRow>();
        foreach (A.TableRow tableRow in table.Elements<A.TableRow>())
        {
            var row = new PptTableRow { HeightPt = (tableRow.Height?.Value ?? 0) / EmuPerPoint * tf.Scale };
            foreach (A.TableCell tableCell in tableRow.Elements<A.TableCell>())
            {
                var cell = new PptTableCell
                {
                    GridSpan = Math.Max(1, tableCell.GridSpan?.Value ?? 1),
                    Fill = ReadFill(tableCell.TableCellProperties, ctx),
                };

                var texts = new List<string>();
                A.Paragraph? firstParagraph = null;
                if (tableCell.TextBody is not null)
                {
                    foreach (A.Paragraph p in tableCell.TextBody.Elements<A.Paragraph>())
                    {
                        string paragraphText = string.Concat(p.Descendants<A.Text>().Select(t => t.Text));
                        if (paragraphText.Length > 0)
                        {
                            texts.Add(paragraphText);
                            firstParagraph ??= p;
                        }
                    }
                }
                cell.Text = string.Join("\n", texts);

                A.Run? firstRun = firstParagraph?.Elements<A.Run>().FirstOrDefault();
                A.RunProperties? rPr = firstRun?.RunProperties;
                if (rPr?.FontSize?.Value is int size && size > 0)
                    cell.FontSize = Math.Clamp(size / 100.0 * tf.Scale, 6, 200);
                cell.Bold = rPr?.Bold?.Value ?? false;
                cell.TextColor = rPr is not null ? ReadFill(rPr, ctx) : null;
                string alignment = firstParagraph?.ParagraphProperties?.Alignment?.ToString()?.ToLowerInvariant() ?? "";
                if (alignment.Contains("center"))
                    cell.Align = PptTextAlign.Center;
                else if (alignment.Contains("right"))
                    cell.Align = PptTextAlign.Right;

                row.Cells.Add(cell);
            }
            rows.Add(row);
        }

        if (rows.Count == 0 || rows.All(r => r.Cells.Count == 0))
            return;

        int maxColumns = rows.Max(r => r.Cells.Sum(c => c.GridSpan));
        if (maxColumns <= 0)
            return;
        if (columnWidths.Count == 0)
            columnWidths = Enumerable.Repeat(w / maxColumns, maxColumns).ToList();

        slide.Shapes.Add(new PptShape
        {
            Kind = PptShapeKind.Table,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            ColumnWidthsPt = columnWidths,
            Rows = rows,
        });
    }

    private static void ParseConnector(P.ConnectionShape connector, ColorContext ctx, Affine tf, PptSlide slide)
    {
        P.ShapeProperties? spPr = connector.GetFirstChild<P.ShapeProperties>();
        A.Transform2D? xfrm = spPr?.Transform2D;
        if (xfrm is null || !TryGetRect(xfrm, tf, out double x, out double y, out double w, out double h))
            return;

        PptColor? lineColor = null;
        double lineWidth = 1;
        A.Outline? outline = spPr?.GetFirstChild<A.Outline>();
        if (outline is not null && outline.GetFirstChild<A.NoFill>() is null)
        {
            lineColor = ctx.ReadColorChoice(outline);
            lineWidth = Math.Max(0.5, (outline.Width?.Value ?? 9525) / EmuPerPoint);
        }
        if (lineColor is null)
            return;

        slide.Shapes.Add(new PptShape
        {
            Kind = PptShapeKind.Line,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            LineColor = lineColor,
            LineWidthPt = lineWidth,
        });
    }

    private static A.Transform2D? FindPlaceholderTransform(P.SlideLayout layout, string phType, string phIdx)
    {
        P.ShapeTree? tree = layout.CommonSlideData?.ShapeTree;
        if (tree is null)
            return null;

        P.Shape? byType = null;
        foreach (P.Shape candidate in tree.Descendants<P.Shape>())
        {
            var ph = candidate.Descendants<P.PlaceholderShape>().FirstOrDefault();
            if (ph is null)
                continue;
            string candidateIdx = ph.Index?.ToString() ?? "";
            string candidateType = ph.Type?.ToString() ?? "";
            if (phIdx.Length > 0 && candidateIdx == phIdx)
                return candidate.ShapeProperties?.Transform2D ?? candidate.Descendants<A.Transform2D>().FirstOrDefault();
            if (byType is null && phType.Length > 0 && string.Equals(candidateType, phType, StringComparison.OrdinalIgnoreCase))
                byType = candidate;
        }
        if (byType is not null)
            return byType.ShapeProperties?.Transform2D ?? byType.Descendants<A.Transform2D>().FirstOrDefault();
        return null;
    }

    private static double PlaceholderFontSize(string phType)
    {
        string type = phType.ToLowerInvariant();
        if (type.Contains("subtitle"))
            return 24;
        if (type.Contains("title"))
            return 40;
        return 18;
    }

    private static bool TryGetRect(A.Transform2D xfrm, Affine tf, out double x, out double y, out double w, out double h)
    {
        x = y = w = h = 0;
        long ox = xfrm.Offset?.X?.Value ?? 0;
        long oy = xfrm.Offset?.Y?.Value ?? 0;
        long ex = xfrm.Extents?.Cx?.Value ?? 0;
        long ey = xfrm.Extents?.Cy?.Value ?? 0;
        if (ex <= 0 || ey <= 0)
            return false;

        var (x1, y1) = tf.Map(ox, oy);
        var (x2, y2) = tf.Map(ox + ex, oy + ey);
        x = Math.Min(x1, x2) / EmuPerPoint;
        y = Math.Min(y1, y2) / EmuPerPoint;
        w = Math.Abs(x2 - x1) / EmuPerPoint;
        h = Math.Abs(y2 - y1) / EmuPerPoint;
        return w > 0.2 && h > 0.2;
    }

    // ------------------------------------------------------------------ 文字

    private static PptTextBody? ParseTextBody(P.TextBody? textBody, double defaultFontSize, string? defaultFont, Affine tf, ColorContext ctx)
    {
        if (textBody is null)
            return null;

        var body = new PptTextBody
        {
            DefaultFontSize = Math.Clamp(defaultFontSize * tf.Scale, 4, 200),
            DefaultFontFamily = defaultFont,
        };

        A.BodyProperties? bodyPr = textBody.BodyProperties;
        if (bodyPr is not null)
        {
            string anchor = bodyPr.Anchor?.ToString()?.ToLowerInvariant() ?? "";
            if (anchor.Contains("ctr") || anchor.Contains("center"))
                body.Anchor = PptVerticalAnchor.Middle;
            else if (anchor == "b" || anchor.Contains("bottom"))
                body.Anchor = PptVerticalAnchor.Bottom;

            body.LeftInsetPt = (bodyPr.LeftInset?.Value ?? 91440) / EmuPerPoint;
            body.TopInsetPt = (bodyPr.TopInset?.Value ?? 45720) / EmuPerPoint;
            body.RightInsetPt = (bodyPr.RightInset?.Value ?? 91440) / EmuPerPoint;
            body.BottomInsetPt = (bodyPr.BottomInset?.Value ?? 45720) / EmuPerPoint;
            string wrap = bodyPr.Wrap?.ToString()?.ToLowerInvariant() ?? "";
            if (wrap == "none")
                body.WordWrap = false;
        }

        foreach (A.Paragraph paragraph in textBody.Elements<A.Paragraph>())
        {
            var model = new PptParagraph();
            A.ParagraphProperties? pPr = paragraph.ParagraphProperties;
            string alignment = pPr?.Alignment?.ToString()?.ToLowerInvariant() ?? "";
            if (alignment.Contains("center"))
                model.Align = PptTextAlign.Center;
            else if (alignment.Contains("right"))
                model.Align = PptTextAlign.Right;
            model.Level = pPr?.Level?.Value ?? 0;

            var bulletChar = pPr?.GetFirstChild<A.CharacterBullet>();
            var autoNumber = pPr?.GetFirstChild<A.AutoNumberedBullet>();
            var noBullet = pPr?.GetFirstChild<A.NoBullet>();
            if (bulletChar is not null)
            {
                model.IsBullet = true;
                model.BulletChar = bulletChar.Char?.Value ?? "•";
            }
            else if (autoNumber is not null)
            {
                model.IsBullet = true;
                model.BulletChar = "•";
            }
            else if (noBullet is null && model.Level > 0)
            {
                model.IsBullet = true;
                model.BulletChar = "•";
            }

            foreach (OpenXmlElement child in paragraph.ChildElements)
            {
                if (child is A.Run run)
                {
                    string text = run.Text?.Text ?? "";
                    if (text.Length == 0)
                        continue;
                    A.RunProperties? rPr = run.RunProperties;
                    var runModel = new PptRun
                    {
                        Text = text,
                        FontSize = rPr?.FontSize?.Value is int halfPoints && halfPoints > 0
                            ? halfPoints / 100.0 * tf.Scale
                            : null,
                        Bold = rPr?.Bold?.Value ?? false,
                        Italic = rPr?.Italic?.Value ?? false,
                        Color = rPr is not null ? ReadFill(rPr, ctx) : null,
                        FontFamily = rPr?.GetFirstChild<A.LatinFont>()?.Typeface?.Value
                            ?? rPr?.GetFirstChild<A.EastAsianFont>()?.Typeface?.Value,
                    };
                    model.Runs.Add(runModel);
                }
                else if (child is A.Break)
                {
                    model.Runs.Add(new PptRun { Text = "\n" });
                }
                else if (child is A.Field field)
                {
                    string fieldText = string.Concat(field.Descendants<A.Text>().Select(t => t.Text));
                    if (fieldText.Length > 0)
                        model.Runs.Add(new PptRun { Text = fieldText });
                }
            }

            body.Paragraphs.Add(model);
        }

        return body.Paragraphs.Count == 0 ? null : body;
    }

    private static string ExtractShapeText(P.Shape shape)
    {
        P.TextBody? textBody = shape.TextBody;
        if (textBody is null)
            return "";
        var lines = new List<string>();
        foreach (A.Paragraph paragraph in textBody.Elements<A.Paragraph>())
        {
            string text = string.Concat(paragraph.Descendants<A.Text>().Select(t => t.Text));
            if (text.Length > 0)
                lines.Add(text);
        }
        return string.Join("\n", lines);
    }

    private static PptColor? ReadFill(OpenXmlElement? container, ColorContext? ctx)
    {
        if (container is null)
            return null;
        var solid = container as A.SolidFill ?? container.GetFirstChild<A.SolidFill>();
        if (solid is not null)
            return ctx is not null ? ctx.ReadColorChoice(solid) : ReadDirectColor(solid);
        var gradient = container as A.GradientFill ?? container.GetFirstChild<A.GradientFill>();
        if (gradient is not null)
        {
            A.GradientStop? stop = gradient.GradientStopList?.Elements<A.GradientStop>().FirstOrDefault();
            if (stop is not null)
                return ctx is not null ? ctx.ReadColorChoice(stop) : ReadDirectColor(stop);
        }
        return null;
    }

    // ------------------------------------------------------------------ 颜色

    private static PptColor? ReadDirectColor(OpenXmlElement? container)
    {
        if (container is null)
            return null;
        var rgb = container as A.RgbColorModelHex ?? container.GetFirstChild<A.RgbColorModelHex>();
        if (rgb is not null)
            return ParseHex(rgb.Val?.InnerText);

        var system = container as A.SystemColor ?? container.GetFirstChild<A.SystemColor>();
        if (system is not null)
        {
            PptColor? parsed = ParseHex(system.LastColor?.InnerText);
            if (parsed is not null)
                return parsed;
            string name = system.Val?.ToString()?.ToLowerInvariant() ?? "";
            if (name.Contains("windowtext"))
                return PptColor.Black;
            if (name.Contains("window"))
                return PptColor.White;
            return PptColor.Black;
        }
        return null;
    }

    private static PptColor? ParseHex(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex))
            return null;
        hex = hex.Trim().TrimStart('#');
        if (hex.Length == 8)
            hex = hex[2..];
        if (hex.Length != 6)
            return null;
        try
        {
            return new PptColor(
                Convert.ToByte(hex[..2], 16),
                Convert.ToByte(hex.Substring(2, 2), 16),
                Convert.ToByte(hex.Substring(4, 2), 16));
        }
        catch
        {
            return null;
        }
    }

    private static PptColor? ParsePreset(string? name)
    {
        if (string.IsNullOrWhiteSpace(name))
            return null;
        var color = System.Drawing.Color.FromName(name);
        return color.IsKnownColor ? new PptColor(color.R, color.G, color.B) : null;
    }

    private sealed class ColorContext
    {
        private readonly Dictionary<string, PptColor> _scheme = new(StringComparer.OrdinalIgnoreCase);
        private readonly P.ColorMap? _colorMap;

        public ColorContext(SlideMasterPart? masterPart, P.SlideMaster? master)
        {
            _colorMap = master?.ColorMap;

            _scheme["dk1"] = PptColor.Black;
            _scheme["lt1"] = PptColor.White;
            _scheme["dk2"] = new PptColor(0x44, 0x54, 0x6A);
            _scheme["lt2"] = new PptColor(0xE7, 0xE6, 0xE6);
            _scheme["accent1"] = new PptColor(0x44, 0x72, 0xC4);
            _scheme["accent2"] = new PptColor(0xED, 0x7D, 0x31);
            _scheme["accent3"] = new PptColor(0xA5, 0xA5, 0xA5);
            _scheme["accent4"] = new PptColor(0xFF, 0xC0, 0x00);
            _scheme["accent5"] = new PptColor(0x5B, 0x9B, 0xD5);
            _scheme["accent6"] = new PptColor(0x70, 0xAD, 0x47);
            _scheme["hlink"] = new PptColor(0x05, 0x63, 0xC1);
            _scheme["folHlink"] = new PptColor(0x95, 0x4F, 0x72);

            A.ColorScheme? cs = masterPart?.ThemePart?.Theme?.ThemeElements?.ColorScheme;
            if (cs is not null)
            {
                Add("dk1", cs.Dark1Color);
                Add("lt1", cs.Light1Color);
                Add("dk2", cs.Dark2Color);
                Add("lt2", cs.Light2Color);
                Add("accent1", cs.Accent1Color);
                Add("accent2", cs.Accent2Color);
                Add("accent3", cs.Accent3Color);
                Add("accent4", cs.Accent4Color);
                Add("accent5", cs.Accent5Color);
                Add("accent6", cs.Accent6Color);
                Add("hlink", cs.Hyperlink);
                Add("folHlink", cs.FollowedHyperlinkColor);
            }
        }

        private void Add(string key, OpenXmlElement? element)
        {
            PptColor? color = ReadDirectColor(element);
            if (color is not null)
                _scheme[key] = color.Value;
        }

        public PptColor? ReadColorChoice(OpenXmlElement? container)
        {
            if (container is null)
                return null;

            PptColor? direct = ReadDirectColor(container);
            if (direct is not null)
                return direct;

            var scheme = container as A.SchemeColor ?? container.GetFirstChild<A.SchemeColor>();
            if (scheme is not null)
                return ResolveScheme(scheme.Val?.ToString());

            var preset = container as A.PresetColor ?? container.GetFirstChild<A.PresetColor>();
            if (preset is not null)
                return ParsePreset(preset.Val?.ToString());

            return null;
        }

        private PptColor ResolveScheme(string? value)
        {
            string key = (value ?? "").ToLowerInvariant();
            string? mapped = key switch
            {
                "background1" or "bg1" => MapIndex(_colorMap?.Background1?.ToString()),
                "text1" or "tx1" => MapIndex(_colorMap?.Text1?.ToString()),
                "background2" or "bg2" => MapIndex(_colorMap?.Background2?.ToString()),
                "text2" or "tx2" => MapIndex(_colorMap?.Text2?.ToString()),
                "accent1" => MapIndex(_colorMap?.Accent1?.ToString()) ?? "accent1",
                "accent2" => MapIndex(_colorMap?.Accent2?.ToString()) ?? "accent2",
                "accent3" => MapIndex(_colorMap?.Accent3?.ToString()) ?? "accent3",
                "accent4" => MapIndex(_colorMap?.Accent4?.ToString()) ?? "accent4",
                "accent5" => MapIndex(_colorMap?.Accent5?.ToString()) ?? "accent5",
                "accent6" => MapIndex(_colorMap?.Accent6?.ToString()) ?? "accent6",
                "hyperlink" or "hlink" => MapIndex(_colorMap?.Hyperlink?.ToString()) ?? "hlink",
                "followedhyperlink" or "folhlink" => MapIndex(_colorMap?.FollowedHyperlink?.ToString()) ?? "folHlink",
                _ => MapIndex(key),
            };

            if (mapped is not null && _scheme.TryGetValue(mapped, out PptColor color))
                return color;
            if (_scheme.TryGetValue(key, out color))
                return color;

            return key switch
            {
                "background1" or "bg1" or "light1" or "lt1" => PptColor.White,
                _ => PptColor.Black,
            };
        }

        private static string? MapIndex(string? value)
        {
            return (value ?? "").ToLowerInvariant() switch
            {
                "dark1" => "dk1",
                "light1" => "lt1",
                "dark2" => "dk2",
                "light2" => "lt2",
                "accent1" => "accent1",
                "accent2" => "accent2",
                "accent3" => "accent3",
                "accent4" => "accent4",
                "accent5" => "accent5",
                "accent6" => "accent6",
                "hyperlink" or "hlink" => "hlink",
                "followedhyperlink" or "folhlink" => "folHlink",
                _ => null,
            };
        }
    }

    private readonly record struct Affine(double A, double B, double C, double D)
    {
        public static readonly Affine Identity = new(1, 0, 1, 0);
        public double Scale => (Math.Abs(A) + Math.Abs(C)) / 2.0;
        public (double X, double Y) Map(double x, double y) => (A * x + B, C * y + D);

        public Affine ComposeGroup(long offX, long offY, long extX, long extY, long chOffX, long chOffY, long chExtX, long chExtY)
        {
            double sx = chExtX != 0 ? (double)extX / chExtX : 1;
            double sy = chExtY != 0 ? (double)extY / chExtY : 1;
            double gB = offX - chOffX * sx;
            double gD = offY - chOffY * sy;
            return new Affine(A * sx, A * gB + B, C * sy, C * gD + D);
        }
    }
}

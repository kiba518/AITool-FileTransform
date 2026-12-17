using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PdfConverter.Services;

/// <summary>
/// 读取 .pptx 为幻灯片模型：解析主题色与颜色修饰、形状样式引用（p:style）、占位符继承（版式/母版）、
/// 母版与版式装饰图形、文字样式层级、图片裁剪/翻转、表格样式、渐变与常见预设形状。
/// </summary>
public static class PptxReader
{
    private const double EmuPerPoint = 12700.0;

    private static readonly Dictionary<string, (double X, double Y)[]> PresetPolygons = BuildPresetPolygons();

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
            WidthPt = AttrDouble(presentation.ChildElements.FirstOrDefault(c => c.LocalName == "sldSz"), "cx", 12192000) / EmuPerPoint,
            HeightPt = AttrDouble(presentation.ChildElements.FirstOrDefault(c => c.LocalName == "sldSz"), "cy", 6858000) / EmuPerPoint,
        };
        if (result.WidthPt <= 1 || result.HeightPt <= 1)
        {
            result.WidthPt = 960;
            result.HeightPt = 540;
        }

        OpenXmlElement? slideIdList = Child(presentation, "sldIdLst");
        if (slideIdList is null)
            return result;

        int number = 0;
        foreach (OpenXmlElement slideId in slideIdList.ChildElements.Where(c => c.LocalName == "sldId"))
        {
            ct.ThrowIfCancellationRequested();
            string relId = Attr(slideId, "id") ?? "";
            // r:id 属性在 Relationships Namespace 中，GetAttributes 的 LocalName 仍为 "id"，需要按命名空间挑出关系 id
            string? relationshipId = slideId.GetAttributes()
                .Where(a => a.LocalName == "id" && a.NamespaceUri.Contains("relationships"))
                .Select(a => a.Value)
                .FirstOrDefault();
            if (!string.IsNullOrEmpty(relationshipId))
                relId = relationshipId;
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
            result.Slides.Add(ReadSlide(slidePart, number, result.Warnings, ct));
        }
        return result;
    }

    private static PptSlide ReadSlide(SlidePart slidePart, int number, List<string> warnings, CancellationToken ct)
    {
        P.Slide slide = slidePart.Slide!;
        SlideLayoutPart? layoutPart = slidePart.SlideLayoutPart;
        P.SlideLayout? layout = layoutPart?.SlideLayout;
        SlideMasterPart? masterPart = layoutPart?.SlideMasterPart;
        P.SlideMaster? master = masterPart?.SlideMaster;

        var ctx = new ThemeContext(masterPart);
        var result = new PptSlide { Number = number };

        bool hasBackground =
            ReadBackground(slidePart, Child(slide, "cSld"), ctx, result) ||
            ReadBackground(layoutPart, layout is null ? null : Child(layout, "cSld"), ctx, result) ||
            ReadBackground(masterPart, master is null ? null : Child(master, "cSld"), ctx, result);
        if (!hasBackground && result.BackgroundImage is null && result.BackgroundFill is null)
            result.BackgroundFill = PptFill.Solid(PptColor.White);

        bool showMasterShapes = AttrBool(slide, "showMasterSp", true);
        bool layoutShowMaster = layout is null || AttrBool(layout, "showMasterSp", true);

        // 母版/版式中的装饰图形（跳过占位符），绘制在幻灯片内容下方
        if (showMasterShapes && layoutShowMaster && master is not null && masterPart is not null)
        {
            OpenXmlElement? masterTree = Child(Child(master, "cSld"), "spTree");
            if (masterTree is not null)
                ParseShapeTree(masterTree, masterPart, null, null, null, ctx, Affine.Identity, result, skipPlaceholders: true, ct);
        }
        if (showMasterShapes && layout is not null && layoutPart is not null)
        {
            OpenXmlElement? layoutTree = Child(Child(layout, "cSld"), "spTree");
            if (layoutTree is not null)
                ParseShapeTree(layoutTree, layoutPart, layout, master, null, ctx, Affine.Identity, result, skipPlaceholders: true, ct);
        }

        OpenXmlElement? slideTree = Child(Child(slide, "cSld"), "spTree");
        if (slideTree is not null)
            ParseShapeTree(slideTree, slidePart, layout, master, ctx, ctx, Affine.Identity, result, skipPlaceholders: false, ct);

        if (HasUnsupportedContent(slideTree))
            warnings.Add($"第 {number} 页包含图表 / SmartArt / 嵌入对象等暂不支持的元素，已忽略。");

        // 备注页文字
        NotesSlidePart? notesPart = slidePart.NotesSlidePart;
        P.NotesSlide? notesSlide = notesPart?.NotesSlide;
        OpenXmlElement? notesTree = notesSlide is null ? null : Child(Child(notesSlide, "cSld"), "spTree");
        if (notesTree is not null)
        {
            foreach (OpenXmlElement element in notesTree.ChildElements)
            {
                if (element is not P.Shape shape)
                    continue;
                var ph = shape.Descendants<P.PlaceholderShape>().FirstOrDefault();
                string phType = (Attr(ph, "type") ?? "").ToLowerInvariant();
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

    private static bool HasUnsupportedContent(OpenXmlElement? tree)
    {
        if (tree is null)
            return false;
        foreach (OpenXmlElement element in tree.Descendants())
        {
            string name = element.LocalName;
            if (name is "chart" or "oleObj" or "videoFile" or "audioFile" or "relIds")
                return true;
            if (name == "graphicData" && (Attr(element, "uri") ?? "").Contains("diagram", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    private static PptTextBody? ParseTextBody(
        OpenXmlElement? textBody,
        double defaultFontSize,
        Affine tf,
        ThemeContext ctx,
        IReadOnlyList<OpenXmlElement?> styleSources,
        OpenXmlElement? fontRef)
    {
        if (textBody is null)
            return null;

        OpenXmlElement? bodyPr = Child(textBody, "bodyPr");
        double fontScale = 1.0;
        var autoFit = Child(bodyPr, "normAutofit");
        if (autoFit is not null)
        {
            double raw = AttrDouble(autoFit, "fontScale", 100000);
            if (raw > 1000 && raw <= 100000)
                fontScale = raw / 100000.0;
        }

        var body = new PptTextBody
        {
            DefaultFontSize = Math.Clamp(defaultFontSize * fontScale, 4, 400),
        };
        if (bodyPr is not null)
        {
            string anchor = (Attr(bodyPr, "anchor") ?? "").ToLowerInvariant();
            if (anchor.Contains("ctr") || anchor.Contains("center"))
                body.Anchor = PptVerticalAnchor.Middle;
            else if (anchor == "b" || anchor.Contains("bottom"))
                body.Anchor = PptVerticalAnchor.Bottom;

            body.LeftInsetPt = AttrDouble(bodyPr, "lIns", 91440) / EmuPerPoint;
            body.TopInsetPt = AttrDouble(bodyPr, "tIns", 45720) / EmuPerPoint;
            body.RightInsetPt = AttrDouble(bodyPr, "rIns", 91440) / EmuPerPoint;
            body.BottomInsetPt = AttrDouble(bodyPr, "bIns", 45720) / EmuPerPoint;
            if (string.Equals(Attr(bodyPr, "wrap"), "none", StringComparison.OrdinalIgnoreCase))
                body.WordWrap = false;
        }

        var autoCounters = new int[10];
        var defaultRunStyle = ResolveRunDefaults(styleSources, 1, fontRef, ctx, defaultFontSize);

        foreach (OpenXmlElement paragraph in textBody.ChildElements.Where(c => c.LocalName == "p"))
        {
            var model = new PptParagraph();
            OpenXmlElement? pPr = Child(paragraph, "pPr");
            int level = (int)AttrDouble(pPr, "lvl", 0);
            if (level < 0) level = 0;
            if (level > 8) level = 8;
            model.Level = level;

            string? alignment = Attr(pPr, "algn") ?? FindInSources(styleSources, level, el => Attr(el, "algn"));
            model.Align = MapAlign(alignment);

            double marginLeft = AttrDoubleOpt(pPr, "marL") ?? FindInSourcesDouble(styleSources, level, el => AttrDoubleOpt(el, "marL")) ?? 0;
            double indent = AttrDoubleOpt(pPr, "indent") ?? FindInSourcesDouble(styleSources, level, el => AttrDoubleOpt(el, "indent")) ?? 0;
            model.MarginLeftPt = marginLeft / EmuPerPoint;
            model.IndentPt = indent / EmuPerPoint;

            var runStyle = ResolveRunDefaults(styleSources, level + 1, fontRef, ctx, defaultFontSize);

            double? spaceBefore = ReadSpacing(pPr, "spcBef", runStyle.Size);
            if (!spaceBefore.HasValue)
                spaceBefore = FindInSourcesDouble(styleSources, level, el => ReadSpacing(el, "spcBef", runStyle.Size));
            double? spaceAfter = ReadSpacing(pPr, "spcAft", runStyle.Size);
            if (!spaceAfter.HasValue)
                spaceAfter = FindInSourcesDouble(styleSources, level, el => ReadSpacing(el, "spcAft", runStyle.Size));
            double? lineSpacing = ReadLineSpacing(pPr, runStyle.Size);
            if (!lineSpacing.HasValue)
                lineSpacing = FindInSourcesDouble(styleSources, level, el => ReadLineSpacing(el, runStyle.Size));
            model.SpaceBeforePt = spaceBefore ?? 0;
            model.SpaceAfterPt = spaceAfter ?? 0;
            model.LineSpacing = Math.Clamp(lineSpacing ?? 1.0, 0.5, 4.0);

            // 项目符号：段落自身优先，其次样式层级
            bool? bulletNone = null;
            string? bulletChar = null;
            bool autoNumber = false;
            void InspectBullet(OpenXmlElement? props)
            {
                if (props is null)
                    return;
                if (Child(props, "buNone") is not null)
                {
                    bulletNone = true;
                    return;
                }
                var buChar = Child(props, "buChar");
                if (buChar is not null)
                {
                    bulletNone = false;
                    bulletChar = Attr(buChar, "char") ?? "•";
                    autoNumber = false;
                    return;
                }
                if (Child(props, "buAutoNum") is not null)
                {
                    bulletNone = false;
                    bulletChar = "•";
                    autoNumber = true;
                }
            }
            InspectBullet(pPr);
            if (bulletNone is null)
            {
                foreach (OpenXmlElement props in AllLevelProps(styleSources, level))
                {
                    InspectBullet(props);
                    if (bulletNone is not null)
                        break;
                }
            }

            for (int k = level + 1; k < autoCounters.Length; k++)
                autoCounters[k] = 0;

            if (bulletNone == false)
            {
                model.IsBullet = true;
                if (autoNumber)
                {
                    autoCounters[level]++;
                    model.BulletChar = autoCounters[level].ToString(CultureInfo.InvariantCulture) + ".";
                }
                else
                {
                    model.BulletChar = bulletChar ?? "•";
                }
            }

            foreach (OpenXmlElement child in paragraph.ChildElements)
            {
                if (child.LocalName == "r")
                {
                    string text = Child(child, "t")?.InnerText ?? "";
                    if (text.Length == 0)
                        continue;
                    OpenXmlElement? rPr = Child(child, "rPr");
                    double size = AttrDoubleOpt(rPr, "sz") is double sz && sz > 0 ? sz / 100.0 : runStyle.Size;
                    bool bold = ParseOnOff(Attr(rPr, "b")) ?? runStyle.Bold;
                    bool italic = ParseOnOff(Attr(rPr, "i")) ?? runStyle.Italic;
                    PptColor color = ReadTextColor(rPr, ctx) ?? runStyle.Color;
                    string? family = ReadTypeface(rPr, ctx) ?? runStyle.Family;
                    model.Runs.Add(new PptRun
                    {
                        Text = text,
                        FontSize = Math.Clamp(size * fontScale, 4, 400),
                        Bold = bold,
                        Italic = italic,
                        Color = color,
                        FontFamily = family,
                    });
                }
                else if (child.LocalName == "br")
                {
                    model.Runs.Add(new PptRun
                    {
                        Text = "\n",
                        FontSize = Math.Clamp(runStyle.Size * fontScale, 4, 400),
                        Bold = runStyle.Bold,
                        Italic = runStyle.Italic,
                        Color = runStyle.Color,
                        FontFamily = runStyle.Family,
                    });
                }
                else if (child.LocalName == "fld")
                {
                    string text = string.Concat(child.Descendants().Where(d => d.LocalName == "t").Select(d => d.InnerText));
                    if (text.Length > 0)
                    {
                        model.Runs.Add(new PptRun
                        {
                            Text = text,
                            FontSize = Math.Clamp(runStyle.Size * fontScale, 4, 400),
                            Bold = runStyle.Bold,
                            Italic = runStyle.Italic,
                            Color = runStyle.Color,
                            FontFamily = runStyle.Family,
                        });
                    }
                }
            }

            if (level == 0 && defaultRunStyle.Size <= 0)
                defaultRunStyle = runStyle;
            body.Paragraphs.Add(model);
        }

        if (body.Paragraphs.Count > 0 && body.Paragraphs.Any(p => p.Runs.Count > 0))
        {
            var firstRun = body.Paragraphs.FirstOrDefault(p => p.Runs.Count > 0)?.Runs[0];
            if (firstRun is not null)
            {
                body.DefaultFontSize = firstRun.FontSize;
                body.DefaultFontFamily = firstRun.FontFamily;
                body.DefaultColor = firstRun.Color;
                body.DefaultBold = firstRun.Bold;
                body.DefaultItalic = firstRun.Italic;
            }
        }

        return body.Paragraphs.Count == 0 ? null : body;
    }

    private sealed class RunStyle
    {
        public double Size { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public PptColor Color { get; set; } = PptColor.Black;
        public string? Family { get; set; }
    }

    private static RunStyle ResolveRunDefaults(
        IReadOnlyList<OpenXmlElement?> sources,
        int level,
        OpenXmlElement? fontRef,
        ThemeContext ctx,
        double fallbackSize)
    {
        double? size = null;
        bool? bold = null;
        bool? italic = null;
        PptColor? color = null;
        string? family = null;

        foreach (OpenXmlElement props in AllLevelProps(sources, level - 1))
        {
            OpenXmlElement? defRPr = Child(props, "defRPr");
            if (defRPr is null)
                continue;
            if (size is null && AttrDoubleOpt(defRPr, "sz") is double rawSize && rawSize > 0)
                size = rawSize / 100.0;
            if (bold is null)
                bold = ParseOnOff(Attr(defRPr, "b"));
            if (italic is null)
                italic = ParseOnOff(Attr(defRPr, "i"));
            if (color is null)
                color = ReadTextColor(defRPr, ctx);
            if (family is null)
                family = ReadTypeface(defRPr, ctx);
        }

        var (fontRefColor, fontRefFamily) = ctx.ResolveFontReference(fontRef);
        return new RunStyle
        {
            Size = size ?? fallbackSize,
            Bold = bold ?? false,
            Italic = italic ?? false,
            Color = color ?? fontRefColor ?? PptColor.Black,
            Family = family ?? fontRefFamily,
        };
    }

    private static IEnumerable<OpenXmlElement> AllLevelProps(IReadOnlyList<OpenXmlElement?> sources, int level)
    {
        string levelName = $"lvl{Math.Clamp(level, 0, 8) + 1}pPr";
        foreach (OpenXmlElement? source in sources)
        {
            if (source is null)
                continue;
            OpenXmlElement? lvl = source.ChildElements.FirstOrDefault(c => c.LocalName == levelName);
            if (lvl is not null)
                yield return lvl;
        }
        foreach (OpenXmlElement? source in sources)
        {
            if (source is null)
                continue;
            OpenXmlElement? def = source.ChildElements.FirstOrDefault(c => c.LocalName == "defPPr");
            if (def is not null)
                yield return def;
        }
    }

    private static string? FindInSources(IReadOnlyList<OpenXmlElement?> sources, int level, Func<OpenXmlElement, string?> selector)
    {
        foreach (OpenXmlElement props in AllLevelProps(sources, level))
        {
            string? value = selector(props);
            if (!string.IsNullOrEmpty(value))
                return value;
        }
        return null;
    }

    private static double? FindInSourcesDouble(IReadOnlyList<OpenXmlElement?> sources, int level, Func<OpenXmlElement, double?> selector)
    {
        foreach (OpenXmlElement props in AllLevelProps(sources, level))
        {
            double? value = selector(props);
            if (value.HasValue)
                return value;
        }
        return null;
    }

    private static PptColor? ReadTextColor(OpenXmlElement? rPr, ThemeContext ctx)
    {
        if (rPr is null)
            return null;
        OpenXmlElement? fillEl = rPr.ChildElements.FirstOrDefault(c => c.LocalName is "solidFill" or "gradFill" or "noFill");
        if (fillEl is null)
            return null;
        if (fillEl.LocalName == "noFill")
            return null;
        if (fillEl.LocalName == "solidFill")
            return ctx.ReadColorChoice(fillEl);
        if (fillEl.LocalName == "gradFill")
        {
            OpenXmlElement? firstStop = Child(Child(fillEl, "gsLst"), "gs");
            return ctx.ReadColorChoice(firstStop);
        }
        return null;
    }

    private static string? ReadTypeface(OpenXmlElement? rPr, ThemeContext ctx)
    {
        if (rPr is null)
            return null;
        OpenXmlElement? latin = Child(rPr, "latin");
        OpenXmlElement? eastAsia = Child(rPr, "ea");
        OpenXmlElement? sym = Child(rPr, "sym");
        string? latinFace = ctx.ResolveTypeface(Attr(latin, "typeface"));
        string? eaFace = ctx.ResolveTypeface(Attr(eastAsia, "typeface"));
        string? symFace = ctx.ResolveTypeface(Attr(sym, "typeface"));
        return latinFace ?? eaFace ?? symFace;
    }

    private static double? ReadSpacing(OpenXmlElement? props, string childName, double fontSize)
    {
        OpenXmlElement? spacing = Child(props, childName);
        if (spacing is null)
            return null;
        OpenXmlElement? points = Child(spacing, "spcPts");
        if (points is not null)
            return AttrDouble(points, "val", 0) / 100.0;
        OpenXmlElement? percent = Child(spacing, "spcPct");
        if (percent is not null)
            return AttrDouble(percent, "val", 0) / 100000.0 * fontSize;
        return null;
    }

    private static double? ReadLineSpacing(OpenXmlElement? props, double fontSize)
    {
        OpenXmlElement? spacing = Child(props, "lnSpc");
        if (spacing is null)
            return null;
        OpenXmlElement? percent = Child(spacing, "spcPct");
        if (percent is not null)
            return AttrDouble(percent, "val", 100000) / 100000.0;
        OpenXmlElement? points = Child(spacing, "spcPts");
        if (points is not null && fontSize > 0)
            return AttrDouble(points, "val", 0) / 100.0 / fontSize;
        return null;
    }

    private static PptTextAlign MapAlign(string? value)
    {
        string v = (value ?? "").ToLowerInvariant();
        if (v.Contains("center") || v == "ctr")
            return PptTextAlign.Center;
        if (v.Contains("right") || v == "r")
            return PptTextAlign.Right;
        return PptTextAlign.Left;
    }

    // ------------------------------------------------------------------ 背景

    private static bool ReadBackground(OpenXmlPart? owner, OpenXmlElement? cSld, ThemeContext ctx, PptSlide slide)
    {
        OpenXmlElement? background = Child(cSld, "bg");
        if (background is null || owner is null)
            return false;

        OpenXmlElement? bgPr = Child(background, "bgPr");
        if (bgPr is not null)
        {
            OpenXmlElement? fillEl = bgPr.ChildElements.FirstOrDefault(c => c.LocalName is "solidFill" or "gradFill" or "blipFill");
            if (fillEl is not null)
            {
                if (fillEl.LocalName == "solidFill")
                {
                    PptFill? fill = ctx.ReadSolidFill(fillEl);
                    if (fill is not null)
                    {
                        slide.BackgroundFill = fill;
                        return true;
                    }
                }
                else if (fillEl.LocalName == "gradFill")
                {
                    PptFill? fill = ctx.ReadGradientFill(fillEl);
                    if (fill is not null)
                    {
                        slide.BackgroundFill = fill;
                        return true;
                    }
                }
                else if (fillEl.LocalName == "blipFill")
                {
                    byte[]? bytes = ReadBlipFillImage(fillEl, owner);
                    if (bytes is not null)
                    {
                        slide.BackgroundImage = bytes;
                        return true;
                    }
                }
            }
            return false;
        }

        OpenXmlElement? bgRef = Child(background, "bgRef");
        if (bgRef is not null)
        {
            PptFill? fill = ctx.ResolveBackgroundReference(bgRef);
            if (fill is not null)
            {
                slide.BackgroundFill = fill;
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

    private static byte[]? ReadBlipFillImage(OpenXmlElement blipFill, OpenXmlPart owner)
    {
        OpenXmlElement? blip = Child(blipFill, "blip");
        return ReadImagePart(owner, Attr(blip, "embed"));
    }

    // ------------------------------------------------------------------ 形状

    private static void ParseShapeTree(
        OpenXmlElement tree,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        P.SlideMaster? master,
        ThemeContext? layoutCtx,
        ThemeContext ctx,
        Affine tf,
        PptSlide slide,
        bool skipPlaceholders,
        CancellationToken ct)
    {
        foreach (OpenXmlElement child in tree.ChildElements)
            ParseShapeElement(child, owner, layout, master, ctx, tf, slide, skipPlaceholders, ct);
    }

    private static void ParseShapeElement(
        OpenXmlElement element,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        P.SlideMaster? master,
        ThemeContext ctx,
        Affine tf,
        PptSlide slide,
        bool skipPlaceholders,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        switch (element.LocalName)
        {
            case "grpSp":
            {
                Affine childTf = tf;
                OpenXmlElement? grpSpPr = Child(element, "grpSpPr");
                OpenXmlElement? xfrmEl = Child(grpSpPr, "xfrm");
                if (xfrmEl is not null)
                {
                    OpenXmlElement? off = Child(xfrmEl, "off");
                    OpenXmlElement? ext = Child(xfrmEl, "ext");
                    OpenXmlElement? chOff = Child(xfrmEl, "chOff");
                    OpenXmlElement? chExt = Child(xfrmEl, "chExt");
                    if (off is not null && ext is not null && chOff is not null && chExt is not null)
                    {
                        long ox = (long)AttrDouble(off, "x", 0);
                        long oy = (long)AttrDouble(off, "y", 0);
                        long ex = (long)AttrDouble(ext, "cx", 0);
                        long ey = (long)AttrDouble(ext, "cy", 0);
                        long cox = (long)AttrDouble(chOff, "x", 0);
                        long coy = (long)AttrDouble(chOff, "y", 0);
                        long cex = (long)AttrDouble(chExt, "cx", 0);
                        long cey = (long)AttrDouble(chExt, "cy", 0);
                        if (ex > 0 && ey > 0 && cex > 0 && cey > 0)
                            childTf = tf.ComposeGroup(ox, oy, ex, ey, cox, coy, cex, cey);
                    }
                }
                foreach (OpenXmlElement child in element.ChildElements)
                    ParseShapeElement(child, owner, layout, master, ctx, childTf, slide, skipPlaceholders, ct);
                break;
            }
            case "sp":
                ParseShape(element, owner, layout, master, ctx, tf, slide, skipPlaceholders);
                break;
            case "pic":
                ParsePicture(element, owner, ctx, tf, slide, skipPlaceholders);
                break;
            case "graphicFrame":
                ParseGraphicFrame(element, ctx, tf, slide);
                break;
            case "cxnSp":
                ParseConnector(element, ctx, tf, slide, skipPlaceholders);
                break;
        }
    }

    private static bool IsHidden(OpenXmlElement element)
    {
        string nvName = element.LocalName switch
        {
            "sp" => "nvSpPr",
            "pic" => "nvPicPr",
            "cxnSp" => "nvCxnSpPr",
            "grpSp" => "nvGrpSpPr",
            "graphicFrame" => "nvGraphicFramePr",
            _ => "",
        };
        OpenXmlElement? nv = Child(element, nvName);
        OpenXmlElement? cNvPr = Child(nv, "cNvPr");
        return AttrBool(cNvPr, "hidden", false);
    }

    private static void ParseShape(
        OpenXmlElement shape,
        OpenXmlPart owner,
        P.SlideLayout? layout,
        P.SlideMaster? master,
        ThemeContext ctx,
        Affine tf,
        PptSlide slide,
        bool skipPlaceholders)
    {
        if (IsHidden(shape))
            return;

        var placeholder = shape.Descendants<P.PlaceholderShape>().FirstOrDefault();
        if (placeholder is not null && skipPlaceholders)
            return;

        string phType = placeholder is null ? "" : (Attr(placeholder, "type") ?? "obj");
        string phIdx = placeholder is null ? "" : (Attr(placeholder, "idx") ?? "");

        P.Shape? layoutPh = placeholder is null ? null : FindPlaceholderShape(layout is null ? null : Child(Child(layout, "cSld"), "spTree"), phType, phIdx);
        P.Shape? masterPh = placeholder is null ? null : FindPlaceholderShape(master is null ? null : Child(Child(master, "cSld"), "spTree"), phType, phIdx);

        OpenXmlElement? spPr = Child(shape, "spPr");
        OpenXmlElement? xfrmEl = Child(spPr, "xfrm");
        var xfrm = ParseXfrm(xfrmEl);
        if (xfrm is null && layoutPh is not null)
            xfrm = ParseXfrm(Child(Child(layoutPh, "spPr"), "xfrm"));
        if (xfrm is null && masterPh is not null)
            xfrm = ParseXfrm(Child(Child(masterPh, "spPr"), "xfrm"));
        if (xfrm is null)
            return;

        if (!TryMapRect(xfrm.Value, tf, out double x, out double y, out double w, out double h))
            return;

        OpenXmlElement? styleEl = Child(shape, "style");
        OpenXmlElement? fillRef = Child(styleEl, "fillRef");
        OpenXmlElement? lineRef = Child(styleEl, "lnRef");
        OpenXmlElement? fontRef = Child(styleEl, "fontRef");

        // 填充：显式 spPr 优先，其次 p:style fillRef
        PptFill? fill = null;
        byte[]? fillImage = null;
        bool fillExplicitNone = false;
        OpenXmlElement? fillEl = spPr?.ChildElements.FirstOrDefault(c => c.LocalName is "solidFill" or "gradFill" or "noFill" or "pattFill" or "blipFill");
        if (fillEl is not null)
        {
            switch (fillEl.LocalName)
            {
                case "noFill":
                    fillExplicitNone = true;
                    break;
                case "solidFill":
                    fill = ctx.ReadSolidFill(fillEl);
                    break;
                case "gradFill":
                    fill = ctx.ReadGradientFill(fillEl);
                    break;
                case "pattFill":
                {
                    PptColor? fg = ctx.ReadColorChoice(Child(fillEl, "fgClr"));
                    if (fg.HasValue)
                        fill = PptFill.Solid(fg.Value);
                    break;
                }
                case "blipFill":
                    fillImage = ReadBlipFillImage(fillEl, owner);
                    break;
            }
        }
        if (fill is null && fillImage is null && !fillExplicitNone)
            fill = ctx.ResolveFillReference(fillRef);
        if (fill is null && fillImage is null && !fillExplicitNone && fillRef is null && layoutPh is not null)
            fill = ReadPlaceholderFill(layoutPh, ctx);
        if (fill is null && fillImage is null && !fillExplicitNone && fillRef is null && fill is null && masterPh is not null)
            fill = ReadPlaceholderFill(masterPh, ctx);

        // 线条：显式 a:ln 优先，其次 p:style lnRef
        OpenXmlElement? lnEl = spPr is null ? null : Child(spPr, "ln");
        PptColor? lineColor = null;
        double lineWidth = 0.75;
        bool lineDash = false;
        bool lineExplicitNone = false;
        if (lnEl is not null)
        {
            if (Child(lnEl, "noFill") is not null)
            {
                lineExplicitNone = true;
            }
            else
            {
                lineColor = ctx.ReadFillColorAsColor(lnEl);
                lineWidth = Math.Max(0.25, AttrDouble(lnEl, "w", 9525) / EmuPerPoint);
                OpenXmlElement? dashEl = Child(lnEl, "prstDash");
                if (dashEl is not null)
                {
                    string dv = Attr(dashEl, "val") ?? "solid";
                    lineDash = !dv.Equals("solid", StringComparison.OrdinalIgnoreCase);
                }
            }
        }
        if (lineColor is null && !lineExplicitNone)
        {
            var (styleColor, styleWidth, styleDash) = ctx.ResolveLineReference(lineRef);
            if (styleColor.HasValue)
            {
                lineColor = styleColor;
                if (lnEl is null || Attr(lnEl, "w") is null)
                    lineWidth = styleWidth;
                if (!lineDash)
                    lineDash = styleDash;
            }
        }

        // 文字样式来源：形状自身 lstStyle > 版式占位符 lstStyle > 母版占位符 lstStyle > 母版标题/正文/其他样式
        OpenXmlElement? textBodyEl = Child(shape, "txBody");
        var styleSources = new List<OpenXmlElement?>
        {
            Child(textBodyEl, "lstStyle"),
            layoutPh is null ? null : Child(Child(layoutPh, "txBody"), "lstStyle"),
            masterPh is null ? null : Child(Child(masterPh, "txBody"), "lstStyle"),
        };
        OpenXmlElement? masterTextStyles = master is null ? null : Child(master, "txStyles");
        string lowerPhType = phType.ToLowerInvariant();
        OpenXmlElement? masterRule = lowerPhType.Contains("title")
            ? Child(masterTextStyles, "titleStyle")
            : (lowerPhType is "body" or "obj" or "subtitle" ? Child(masterTextStyles, "bodyStyle") ?? Child(masterTextStyles, "otherStyle") : Child(masterTextStyles, "otherStyle"));
        styleSources.Add(masterRule);

        double defaultFontSize = PlaceholderFontSize(phType);
        PptTextBody? text = ParseTextBody(textBodyEl, defaultFontSize, tf, ctx, styleSources, fontRef);
        bool hasText = text is not null && text.Paragraphs.Any(p => p.HasText);
        if (!hasText)
            text = null;

        OpenXmlElement? prstGeom = Child(spPr, "prstGeom");
        string preset = (Attr(prstGeom, "prst") ?? "").ToLowerInvariant();
        PptShapeKind kind;
        List<(double X, double Y)>? polygon = null;
        double cornerRadius = 0;

        bool hasVisibleBox = fill is not null || fillImage is not null || lineColor is not null;

        if (preset.Contains("roundrect") || preset.StartsWith("round", StringComparison.Ordinal))
        {
            kind = PptShapeKind.RoundRectangle;
            cornerRadius = ParseCornerRadius(prstGeom, w, h);
        }
        else if (preset.Contains("ellipse") || preset.Contains("circle"))
        {
            kind = PptShapeKind.Ellipse;
        }
        else if (preset.Contains("line") || preset.Contains("connector"))
        {
            kind = PptShapeKind.Line;
        }
        else if (PresetPolygons.TryGetValue(preset, out (double X, double Y)[]? points))
        {
            kind = PptShapeKind.Polygon;
            polygon = points.ToList();
        }
        else if (!hasVisibleBox && preset.Length == 0)
        {
            kind = PptShapeKind.Text;
        }
        else
        {
            kind = PptShapeKind.Rectangle;
        }

        if (!hasText && !hasVisibleBox && fillImage is null && preset.Length == 0)
            return;

        bool isTitle = lowerPhType.Contains("title");
        slide.Shapes.Add(new PptShape
        {
            Kind = kind,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            Rotation = xfrm.Value.RotationDeg,
            FlipH = xfrm.Value.FlipH,
            FlipV = xfrm.Value.FlipV,
            Fill = fill,
            LineColor = lineColor,
            LineWidthPt = lineWidth,
            LineDash = lineDash,
            ImageBytes = fillImage,
            PolygonPoints = polygon,
            CornerRadiusPt = cornerRadius,
            Text = text,
            IsTitle = isTitle,
        });
    }

    private static PptFill? ReadPlaceholderFill(P.Shape placeholder, ThemeContext ctx)
    {
        OpenXmlElement? spPr = Child(placeholder, "spPr");
        if (spPr is null)
            return null;
        OpenXmlElement? fillEl = spPr.ChildElements.FirstOrDefault(c => c.LocalName is "solidFill" or "gradFill" or "noFill");
        if (fillEl is null || fillEl.LocalName == "noFill")
            return null;
        return fillEl.LocalName == "solidFill" ? ctx.ReadSolidFill(fillEl) : ctx.ReadGradientFill(fillEl);
    }

    private static void ParsePicture(OpenXmlElement picture, OpenXmlPart owner, ThemeContext ctx, Affine tf, PptSlide slide, bool skipPlaceholders)
    {
        if (IsHidden(picture))
            return;
        OpenXmlElement? spPr = Child(picture, "spPr");
        var xfrm = ParseXfrm(Child(spPr, "xfrm"));
        if (xfrm is null || !TryMapRect(xfrm.Value, tf, out double x, out double y, out double w, out double h))
            return;

        OpenXmlElement? blipFill = Child(picture, "blipFill");
        byte[]? bytes = blipFill is null ? null : ReadBlipFillImage(blipFill, owner);
        if (bytes is null)
            return;

        double cropL = 0, cropT = 0, cropR = 0, cropB = 0;
        OpenXmlElement? srcRect = Child(blipFill, "srcRect");
        if (srcRect is not null)
        {
            cropL = Math.Clamp(AttrDouble(srcRect, "l", 0) / 100000.0, 0, 0.95);
            cropT = Math.Clamp(AttrDouble(srcRect, "t", 0) / 100000.0, 0, 0.95);
            cropR = Math.Clamp(AttrDouble(srcRect, "r", 0) / 100000.0, 0, 0.95);
            cropB = Math.Clamp(AttrDouble(srcRect, "b", 0) / 100000.0, 0, 0.95);
        }

        slide.Shapes.Add(new PptShape
        {
            Kind = PptShapeKind.Picture,
            X = x,
            Y = y,
            Width = w,
            Height = h,
            Rotation = xfrm.Value.RotationDeg,
            FlipH = xfrm.Value.FlipH,
            FlipV = xfrm.Value.FlipV,
            ImageBytes = bytes,
            CropLeft = cropL,
            CropTop = cropT,
            CropRight = cropR,
            CropBottom = cropB,
        });
    }

    private static void ParseConnector(OpenXmlElement connector, ThemeContext ctx, Affine tf, PptSlide slide, bool skipPlaceholders)
    {
        if (IsHidden(connector))
            return;
        OpenXmlElement? spPr = Child(connector, "spPr");
        var xfrm = ParseXfrm(Child(spPr, "xfrm"));
        if (xfrm is null || !TryMapRect(xfrm.Value, tf, out double x, out double y, out double w, out double h))
            return;

        OpenXmlElement? styleEl = Child(connector, "style");
        OpenXmlElement? lnEl = spPr is null ? null : Child(spPr, "ln");
        PptColor? lineColor = null;
        double lineWidth = 0.75;
        bool lineDash = false;
        if (lnEl is not null && Child(lnEl, "noFill") is null)
        {
            lineColor = ctx.ReadFillColorAsColor(lnEl);
            lineWidth = Math.Max(0.25, AttrDouble(lnEl, "w", 9525) / EmuPerPoint);
            OpenXmlElement? dashEl = Child(lnEl, "prstDash");
            if (dashEl is not null)
                lineDash = !string.Equals(Attr(dashEl, "val") ?? "solid", "solid", StringComparison.OrdinalIgnoreCase);
        }
        if (lineColor is null)
        {
            var (styleColor, styleWidth, styleDash) = ctx.ResolveLineReference(Child(styleEl, "lnRef"));
            if (styleColor.HasValue)
            {
                lineColor = styleColor;
                lineWidth = styleWidth;
                lineDash = styleDash;
            }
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
            FlipH = xfrm.Value.FlipH,
            FlipV = xfrm.Value.FlipV,
            LineColor = lineColor,
            LineWidthPt = lineWidth,
            LineDash = lineDash,
        });
    }

    private static void ParseGraphicFrame(OpenXmlElement frame, ThemeContext ctx, Affine tf, PptSlide slide)
    {
        if (IsHidden(frame))
            return;
        var xfrm = ParseXfrm(Child(frame, "xfrm"));
        if (xfrm is null || !TryMapRect(xfrm.Value, tf, out double x, out double y, out double w, out double h))
            return;

        OpenXmlElement? graphicData = Child(Child(frame, "graphic"), "graphicData");
        OpenXmlElement? table = graphicData is null ? null : Child(graphicData, "tbl");
        if (table is null)
            return;

        OpenXmlElement? tblPr = Child(table, "tblPr");
        bool firstRow = AttrBool(tblPr, "firstRow", true);
        bool bandRow = AttrBool(tblPr, "bandRow", true);

        var columnWidths = Child(table, "tblGrid")?.ChildElements
            .Where(c => c.LocalName == "gridCol")
            .Select(c => AttrDouble(c, "w", 0) / EmuPerPoint * tf.Scale)
            .ToList() ?? new List<double>();

        PptColor accent1 = ctx.ResolveScheme("accent1");
        PptColor bandFill = Mix(accent1, PptColor.White, 0.2);
        PptColor bandFill2 = Mix(accent1, PptColor.White, 0.1);
        PptColor gridBorder = Mix(accent1, PptColor.White, 0.55);

        var rows = new List<PptTableRow>();
        int rowIndex = 0;
        foreach (OpenXmlElement tableRow in table.ChildElements.Where(c => c.LocalName == "tr"))
        {
            var row = new PptTableRow { HeightPt = AttrDouble(tableRow, "h", 0) / EmuPerPoint * tf.Scale };
            int cellIndex = 0;
            bool isHeader = firstRow && rowIndex == 0;
            int dataRowIndex = firstRow ? rowIndex - 1 : rowIndex;

            foreach (OpenXmlElement tableCell in tableRow.ChildElements.Where(c => c.LocalName == "tc"))
            {
                var cell = new PptTableCell
                {
                    GridSpan = Math.Max(1, (int)AttrDouble(tableCell, "gridSpan", 1)),
                };

                OpenXmlElement? tcPr = Child(tableCell, "tcPr");
                cell.Fill = ctx.ReadFillColorAsColor(tcPr);

                var texts = new List<string>();
                OpenXmlElement? firstRPr = null;
                OpenXmlElement? cellBody = Child(tableCell, "txBody");
                if (cellBody is not null)
                {
                    foreach (OpenXmlElement p in cellBody.ChildElements.Where(c => c.LocalName == "p"))
                    {
                        string paragraphText = string.Concat(p.Descendants().Where(d => d.LocalName == "t").Select(d => d.InnerText));
                        if (paragraphText.Length > 0)
                        {
                            texts.Add(paragraphText);
                            firstRPr ??= p.ChildElements.FirstOrDefault(c => c.LocalName == "r")?.ChildElements.FirstOrDefault(c => c.LocalName == "rPr");
                        }
                    }
                }
                cell.Text = string.Join("\n", texts);

                if (AttrDoubleOpt(firstRPr, "sz") is double sz && sz > 0)
                    cell.FontSize = Math.Clamp(sz / 100.0 * tf.Scale, 6, 200);
                cell.Bold = AttrBool(firstRPr, "b", false);
                PptColor? textColor = ReadTextColor(firstRPr, ctx);
                cell.TextColor = textColor;

                OpenXmlElement? firstP = cellBody?.ChildElements.FirstOrDefault(c => c.LocalName == "p");
                string cellAlign = Attr(Child(firstP, "pPr"), "algn") ?? "";
                cell.Align = MapAlign(cellAlign);

                // 表格内置样式近似（Office 默认 Medium Style 2 Accent 1）
                if (isHeader)
                {
                    cell.Fill ??= accent1;
                    cell.TextColor ??= PptColor.White;
                    cell.Bold = true;
                }
                else if (bandRow && dataRowIndex >= 0)
                {
                    if (dataRowIndex % 2 == 1)
                        cell.Fill ??= bandFill;
                    else
                        cell.Fill ??= bandFill2;
                }
                else
                {
                    cell.Fill ??= PptColor.White;
                }

                row.Cells.Add(cell);
                cellIndex++;
            }

            rows.Add(row);
            rowIndex++;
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

    private static P.Shape? FindPlaceholderShape(OpenXmlElement? tree, string phType, string phIdx)
    {
        if (tree is null)
            return null;
        string wantedType = string.IsNullOrEmpty(phType) ? "obj" : phType.ToLowerInvariant();
        bool wantedTitle = IsTitlePlaceholder(wantedType);
        P.Shape? exactType = null;
        P.Shape? sameCategory = null;
        foreach (P.Shape candidate in tree.Descendants<P.Shape>())
        {
            var ph = candidate.Descendants<P.PlaceholderShape>().FirstOrDefault();
            if (ph is null)
                continue;
            string candidateIdx = Attr(ph, "idx") ?? "";
            string candidateType = (Attr(ph, "type") ?? "obj").ToLowerInvariant();
            if (phIdx.Length > 0 && candidateIdx == phIdx)
                return candidate;
            if (exactType is null && candidateType.Equals(wantedType, StringComparison.OrdinalIgnoreCase))
            {
                exactType = candidate;
                continue;
            }
            if (sameCategory is null && IsTitlePlaceholder(candidateType) == wantedTitle && candidateType != "dt" && candidateType != "ftr" && candidateType != "hdr" && candidateType != "sldnum")
                sameCategory = candidate;
        }
        return exactType ?? sameCategory;
    }

    private static bool IsTitlePlaceholder(string type) => type is "title" or "ctrtitle";

    private static double PlaceholderFontSize(string phType)
    {
        string type = phType.ToLowerInvariant();
        if (type.Contains("subtitle"))
            return 24;
        if (type.Contains("title"))
            return 40;
        return 18;
    }

    private static double ParseCornerRadius(OpenXmlElement? prstGeom, double width, double height)
    {
        double adj = 16667;
        OpenXmlElement? gd = Child(Child(prstGeom, "avLst"), "gd");
        if (gd is not null && (Attr(gd, "name") ?? "") == "adj")
        {
            string fmla = Attr(gd, "fmla") ?? "";
            string[] parts = fmla.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length >= 2 && double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
                adj = value;
        }
        return Math.Clamp(adj / 100000.0, 0, 0.5) * Math.Min(width, height);
    }

    private static string ExtractShapeText(P.Shape shape)
    {
        OpenXmlElement? textBody = Child(shape, "txBody");
        if (textBody is null)
            return "";
        var lines = new List<string>();
        foreach (OpenXmlElement paragraph in textBody.ChildElements.Where(c => c.LocalName == "p"))
        {
            string text = string.Concat(paragraph.Descendants().Where(d => d.LocalName == "t").Select(d => d.InnerText));
            if (text.Length > 0)
                lines.Add(text);
        }
        return string.Join("\n", lines);
    }

    // ------------------------------------------------------------------ 几何

    private readonly record struct XfrmInfo(long Ox, long Oy, long Ex, long Ey, double RotationDeg, bool FlipH, bool FlipV);

    private static XfrmInfo? ParseXfrm(OpenXmlElement? xfrmEl)
    {
        if (xfrmEl is null)
            return null;
        OpenXmlElement? off = Child(xfrmEl, "off");
        OpenXmlElement? ext = Child(xfrmEl, "ext");
        if (off is null || ext is null)
            return null;
        long ox = (long)AttrDouble(off, "x", 0);
        long oy = (long)AttrDouble(off, "y", 0);
        long ex = (long)AttrDouble(ext, "cx", 0);
        long ey = (long)AttrDouble(ext, "cy", 0);
        if (ex <= 0 || ey <= 0)
            return null;
        return new XfrmInfo(
            ox, oy, ex, ey,
            AttrDouble(xfrmEl, "rot", 0) / 60000.0,
            AttrBool(xfrmEl, "flipH", false),
            AttrBool(xfrmEl, "flipV", false));
    }

    private static bool TryMapRect(XfrmInfo xfrm, Affine tf, out double x, out double y, out double w, out double h)
    {
        var (x1, y1) = tf.Map(xfrm.Ox, xfrm.Oy);
        var (x2, y2) = tf.Map(xfrm.Ox + xfrm.Ex, xfrm.Oy + xfrm.Ey);
        x = Math.Min(x1, x2) / EmuPerPoint;
        y = Math.Min(y1, y2) / EmuPerPoint;
        w = Math.Abs(x2 - x1) / EmuPerPoint;
        h = Math.Abs(y2 - y1) / EmuPerPoint;
        return w > 0.2 && h > 0.2;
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

    // ------------------------------------------------------------------ 基础工具

    private static string? Attr(OpenXmlElement? element, string localName)
    {
        if (element is null)
            return null;
        foreach (OpenXmlAttribute attribute in element.GetAttributes())
        {
            if (attribute.LocalName == localName)
                return attribute.Value;
        }
        return null;
    }

    private static double AttrDouble(OpenXmlElement? element, string localName, double fallback)
    {
        string? raw = Attr(element, localName);
        return raw is not null && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : fallback;
    }

    private static double? AttrDoubleOpt(OpenXmlElement? element, string localName)
    {
        string? raw = Attr(element, localName);
        return raw is not null && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : null;
    }

    private static bool AttrBool(OpenXmlElement? element, string localName, bool fallback)
    {
        string? raw = Attr(element, localName);
        if (raw is null)
            return fallback;
        if (raw is "1" or "true" or "on")
            return true;
        if (raw is "0" or "false" or "off")
            return false;
        return fallback;
    }

    private static bool? ParseOnOff(string? raw)
    {
        if (raw is null)
            return null;
        if (raw is "1" or "true" or "on")
            return true;
        if (raw is "0" or "false" or "off")
            return false;
        return null;
    }

    private static OpenXmlElement? Child(OpenXmlElement? element, string localName)
    {
        if (element is null)
            return null;
        foreach (OpenXmlElement child in element.ChildElements)
        {
            if (child.LocalName == localName)
                return child;
        }
        return null;
    }

    private static PptColor Mix(PptColor a, PptColor b, double bWeight)
    {
        bWeight = Math.Clamp(bWeight, 0, 1);
        double aWeight = 1 - bWeight;
        return new PptColor(
            (byte)Math.Round(a.R * aWeight + b.R * bWeight),
            (byte)Math.Round(a.G * aWeight + b.G * bWeight),
            (byte)Math.Round(a.B * aWeight + b.B * bWeight));
    }

    // ------------------------------------------------------------------ 主题与颜色

    private sealed class ThemeContext
    {
        private readonly Dictionary<string, PptColor> _scheme = new(StringComparer.OrdinalIgnoreCase);
        private OpenXmlElement? _colorMap;
        private OpenXmlElement? _fillStyleList;
        private OpenXmlElement? _lineStyleList;
        private OpenXmlElement? _backgroundFillStyleList;
        private readonly string? _majorLatin;
        private readonly string? _minorLatin;
        private readonly string? _majorEa;
        private readonly string? _minorEa;

        public ThemeContext(SlideMasterPart? masterPart)
        {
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

            P.SlideMaster? master = masterPart?.SlideMaster;
            _colorMap = master is null ? null : Child(master, "clrMap");

            OpenXmlElement? theme = masterPart?.ThemePart?.Theme;
            OpenXmlElement? themeElements = Child(theme, "themeElements");
            if (themeElements is not null)
            {
                OpenXmlElement? colorScheme = Child(themeElements, "clrScheme");
                if (colorScheme is not null)
                {
                    foreach (OpenXmlElement entry in colorScheme.ChildElements)
                    {
                        string key = NormalizeSchemeKey(entry.LocalName);
                        if (key.Length == 0)
                            continue;
                        PptColor? color = ParseDirectColor(entry);
                        if (color.HasValue)
                            _scheme[key] = color.Value;
                    }
                }

                OpenXmlElement? fontScheme = Child(themeElements, "fontScheme");
                if (fontScheme is not null)
                {
                    OpenXmlElement? majorFont = Child(fontScheme, "majorFont");
                    OpenXmlElement? minorFont = Child(fontScheme, "minorFont");
                    _majorLatin = Attr(Child(majorFont, "latin"), "typeface");
                    _minorLatin = Attr(Child(minorFont, "latin"), "typeface");
                    _majorEa = Attr(Child(majorFont, "ea"), "typeface");
                    _minorEa = Attr(Child(minorFont, "ea"), "typeface");
                }

                OpenXmlElement? formatScheme = Child(themeElements, "fmtScheme");
                if (formatScheme is not null)
                {
                    _fillStyleList = Child(formatScheme, "fillStyleLst");
                    _lineStyleList = Child(formatScheme, "lnStyleLst");
                    _backgroundFillStyleList = Child(formatScheme, "bgFillStyleLst");
                }
            }

            if (string.IsNullOrEmpty(_majorLatin))
            {
                // 主题缺失时给一个合理缺省
            }
        }

        private static string NormalizeSchemeKey(string localName) => localName switch
        {
            "dk1" => "dk1",
            "lt1" => "lt1",
            "dk2" => "dk2",
            "lt2" => "lt2",
            "accent1" => "accent1",
            "accent2" => "accent2",
            "accent3" => "accent3",
            "accent4" => "accent4",
            "accent5" => "accent5",
            "accent6" => "accent6",
            "hlink" => "hlink",
            "folHlink" => "folHlink",
            _ => "",
        };

        public PptColor ResolveScheme(string? value)
        {
            string key = (value ?? "").ToLowerInvariant();
            string? mapped = key switch
            {
                "background1" or "bg1" => MapIndex(Attr(_colorMap, "bg1")),
                "text1" or "tx1" => MapIndex(Attr(_colorMap, "tx1")),
                "background2" or "bg2" => MapIndex(Attr(_colorMap, "bg2")),
                "text2" or "tx2" => MapIndex(Attr(_colorMap, "tx2")),
                "accent1" => MapIndex(Attr(_colorMap, "accent1")) ?? "accent1",
                "accent2" => MapIndex(Attr(_colorMap, "accent2")) ?? "accent2",
                "accent3" => MapIndex(Attr(_colorMap, "accent3")) ?? "accent3",
                "accent4" => MapIndex(Attr(_colorMap, "accent4")) ?? "accent4",
                "accent5" => MapIndex(Attr(_colorMap, "accent5")) ?? "accent5",
                "accent6" => MapIndex(Attr(_colorMap, "accent6")) ?? "accent6",
                "hyperlink" or "hlink" => MapIndex(Attr(_colorMap, "hlink")) ?? "hlink",
                "followedhyperlink" or "folhlink" => MapIndex(Attr(_colorMap, "folHlink")) ?? "folHlink",
                _ => MapIndex(key),
            };

            if (mapped is not null && _scheme.TryGetValue(mapped, out PptColor color))
                return color;
            if (_scheme.TryGetValue(key, out color))
                return color;
            return key is "background1" or "bg1" or "light1" or "lt1" ? PptColor.White : PptColor.Black;
        }

        private static string? MapIndex(string? value) => (value ?? "").ToLowerInvariant() switch
        {
            "dark1" or "dk1" => "dk1",
            "light1" or "lt1" => "lt1",
            "dark2" or "dk2" => "dk2",
            "light2" or "lt2" => "lt2",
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

        private static bool IsColorElement(OpenXmlElement element) =>
            element.LocalName is "srgbClr" or "schemeClr" or "sysClr" or "prstClr" or "hslClr";

        private static PptColor? ParseDirectColor(OpenXmlElement container)
        {
            OpenXmlElement? colorEl = container;
            if (!IsColorElement(container))
                colorEl = container.ChildElements.FirstOrDefault(IsColorElement);
            if (colorEl is null)
                return null;
            PptColor? color = colorEl.LocalName switch
            {
                "srgbClr" => ParseHex(Attr(colorEl, "val")),
                "sysClr" => ParseHex(Attr(colorEl, "lastClr")) ?? (SysColorDefault(Attr(colorEl, "val"))),
                "prstClr" => ParsePreset(Attr(colorEl, "val")),
                "hslClr" => HslToRgb(
                    AttrDouble(colorEl, "hue", 0) / 60000.0,
                    AttrDouble(colorEl, "sat", 0) / 100000.0,
                    AttrDouble(colorEl, "lum", 0) / 100000.0),
                _ => null,
            };
            return color;
        }

        public PptColor? ReadColorChoice(OpenXmlElement? container, PptColor? phColor = null)
        {
            if (container is null)
                return null;
            OpenXmlElement? colorEl = IsColorElement(container) ? container : container.ChildElements.FirstOrDefault(IsColorElement);
            if (colorEl is null)
                return null;

            PptColor? baseColor;
            if (colorEl.LocalName == "schemeClr")
            {
                string val = Attr(colorEl, "val") ?? "";
                baseColor = val.Equals("phClr", StringComparison.OrdinalIgnoreCase) ? phColor ?? PptColor.Black : ResolveScheme(val);
            }
            else
            {
                baseColor = ParseDirectColor(colorEl);
            }
            if (!baseColor.HasValue)
                return null;
            return ApplyModifiers(colorEl, baseColor.Value);
        }

        private static PptColor ApplyModifiers(OpenXmlElement colorEl, PptColor color)
        {
            (double h, double s, double l) = RgbToHsl(color);
            double r = color.R, g = color.G, b = color.B;
            bool hslUsed = false;

            foreach (OpenXmlElement modifier in colorEl.ChildElements)
            {
                double val = AttrDouble(modifier, "val", 100000) / 100000.0;
                switch (modifier.LocalName)
                {
                    case "lumMod":
                        l = Math.Clamp(l * val, 0, 1);
                        hslUsed = true;
                        break;
                    case "lumOff":
                        l = Math.Clamp(l + val, 0, 1);
                        hslUsed = true;
                        break;
                    case "satMod":
                        s = Math.Clamp(s * val, 0, 1);
                        hslUsed = true;
                        break;
                    case "satOff":
                        s = Math.Clamp(s + val, 0, 1);
                        hslUsed = true;
                        break;
                    case "tint":
                        r += (255 - r) * val;
                        g += (255 - g) * val;
                        b += (255 - b) * val;
                        break;
                    case "shade":
                        r *= val;
                        g *= val;
                        b *= val;
                        break;
                }
            }

            if (hslUsed)
            {
                PptColor fromHsl = HslToRgb(h, s, l);
                return fromHsl;
            }
            return new PptColor((byte)Math.Clamp(Math.Round(r), 0, 255), (byte)Math.Clamp(Math.Round(g), 0, 255), (byte)Math.Clamp(Math.Round(b), 0, 255));
        }

        public PptFill? ReadFillColor(OpenXmlElement? container)
        {
            if (container is null)
                return null;
            OpenXmlElement? solid = container.LocalName == "solidFill" ? container : Child(container, "solidFill");
            if (solid is not null)
            {
                PptColor? color = ReadColorChoice(solid);
                return color.HasValue ? PptFill.Solid(color.Value) : null;
            }
            OpenXmlElement? grad = container.LocalName == "gradFill" ? container : Child(container, "gradFill");
            if (grad is not null)
                return ReadGradientFill(grad);
            return null;
        }

        public PptColor? ReadFillColorAsColor(OpenXmlElement? container)
        {
            PptFill? fill = ReadFillColor(container);
            if (fill is null)
                return null;
            if (fill.Color.HasValue)
                return fill.Color;
            if (fill.GradientStops is { Count: > 0 })
                return fill.GradientStops[0].Color;
            return null;
        }

        public PptFill? ReadSolidFill(OpenXmlElement? fillEl, PptColor? phColor = null)
        {
            if (fillEl is null)
                return null;
            PptColor? color = ReadColorChoice(fillEl, phColor);
            return color.HasValue ? PptFill.Solid(color.Value) : null;
        }

        public PptFill? ReadGradientFill(OpenXmlElement? gradEl, PptColor? phColor = null)
        {
            if (gradEl is null)
                return null;
            OpenXmlElement? stopsEl = Child(gradEl, "gsLst");
            var stops = new List<PptGradientStop>();
            if (stopsEl is not null)
            {
                foreach (OpenXmlElement gs in stopsEl.ChildElements.Where(c => c.LocalName == "gs"))
                {
                    PptColor? color = ReadColorChoice(gs, phColor);
                    double pos = Math.Clamp(AttrDouble(gs, "pos", 0) / 100000.0, 0, 1);
                    if (color.HasValue)
                        stops.Add(new PptGradientStop(color.Value, pos));
                }
            }
            if (stops.Count == 0)
                return null;
            stops.Sort((a, b) => a.Position.CompareTo(b.Position));
            if (stops.Count == 1)
                return PptFill.Solid(stops[0].Color);

            double angle = 90;
            OpenXmlElement? lin = Child(gradEl, "lin");
            if (lin is not null)
                angle = AttrDouble(lin, "ang", 5400000) / 60000.0;
            else if (Child(gradEl, "path") is not null)
                angle = 90; // 路径渐变近似为垂直渐变

            return new PptFill { GradientStops = stops, GradientAngleDeg = angle };
        }

        public PptFill? ResolveFillReference(OpenXmlElement? fillRef)
        {
            if (fillRef is null)
                return null;
            int idx = (int)AttrDouble(fillRef, "idx", 0);
            if (idx <= 0 || idx >= 1000)
                return null;
            PptColor? ph = ReadColorChoice(fillRef);
            OpenXmlElement? entry = _fillStyleList is not null && idx - 1 < _fillStyleList.ChildElements.Count
                ? _fillStyleList.ChildElements[idx - 1]
                : null;
            if (entry is not null)
            {
                PptFill? fill = entry.LocalName switch
                {
                    "solidFill" => ReadSolidFill(entry, ph),
                    "gradFill" => ReadGradientFill(entry, ph),
                    _ => null,
                };
                if (fill is not null)
                    return fill;
            }
            return ph.HasValue ? PptFill.Solid(ph.Value) : null;
        }

        public (PptColor? Color, double WidthPt, bool Dash) ResolveLineReference(OpenXmlElement? lineRef)
        {
            if (lineRef is null)
                return (null, 0, false);
            int idx = (int)AttrDouble(lineRef, "idx", 0);
            if (idx <= 0 || idx >= 1000)
                return (null, 0, false);
            PptColor? color = ReadColorChoice(lineRef);
            double width = 0.75;
            bool dash = false;
            OpenXmlElement? entry = _lineStyleList is not null && idx - 1 < _lineStyleList.ChildElements.Count
                ? _lineStyleList.ChildElements[idx - 1]
                : null;
            if (entry is not null)
            {
                width = Math.Max(0.25, AttrDouble(entry, "w", 9525) / EmuPerPoint);
                OpenXmlElement? dashEl = Child(entry, "prstDash");
                if (dashEl is not null)
                    dash = !string.Equals(Attr(dashEl, "val") ?? "solid", "solid", StringComparison.OrdinalIgnoreCase);
                if (color is null)
                    color = ReadFillColorAsColor(entry);
            }
            return (color, width, dash);
        }

        public (PptColor? Color, string? Family) ResolveFontReference(OpenXmlElement? fontRef)
        {
            if (fontRef is null)
                return (null, null);
            PptColor? color = ReadColorChoice(fontRef);
            string idx = (Attr(fontRef, "idx") ?? "").ToLowerInvariant();
            string? family = idx switch
            {
                "major" => MajorLatin,
                "minor" => MinorLatin,
                _ => null,
            };
            return (color, family);
        }

        public PptFill? ResolveBackgroundReference(OpenXmlElement? bgRef)
        {
            if (bgRef is null)
                return null;
            int idx = (int)AttrDouble(bgRef, "idx", 0);
            PptColor? ph = ReadColorChoice(bgRef);
            PptFill? fill = null;
            if (idx >= 1001 && _backgroundFillStyleList is not null)
            {
                int i = idx - 1001;
                if (i < _backgroundFillStyleList.ChildElements.Count)
                {
                    OpenXmlElement entry = _backgroundFillStyleList.ChildElements[i];
                    fill = entry.LocalName switch
                    {
                        "solidFill" => ReadSolidFill(entry, ph),
                        "gradFill" => ReadGradientFill(entry, ph),
                        _ => null,
                    };
                }
            }
            return fill ?? (ph.HasValue ? PptFill.Solid(ph.Value) : null);
        }

        public string? MajorLatin => string.IsNullOrWhiteSpace(_majorLatin) ? null : _majorLatin;
        public string? MinorLatin => string.IsNullOrWhiteSpace(_minorLatin) ? null : _minorLatin;

        public string? ResolveTypeface(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return null;
            string s = raw.Trim();
            return s switch
            {
                "+mj-lt" => string.IsNullOrWhiteSpace(_majorLatin) ? null : _majorLatin,
                "+mn-lt" => string.IsNullOrWhiteSpace(_minorLatin) ? null : _minorLatin,
                "+mj-ea" => !string.IsNullOrWhiteSpace(_majorEa) ? _majorEa : (string.IsNullOrWhiteSpace(_majorLatin) ? null : _majorLatin),
                "+mn-ea" => !string.IsNullOrWhiteSpace(_minorEa) ? _minorEa : (string.IsNullOrWhiteSpace(_minorLatin) ? null : _minorLatin),
                "+mj-cs" => string.IsNullOrWhiteSpace(_majorLatin) ? null : _majorLatin,
                "+mn-cs" => string.IsNullOrWhiteSpace(_minorLatin) ? null : _minorLatin,
                _ => s,
            };
        }
    }

    private static PptColor? SysColorDefault(string? name)
    {
        string n = (name ?? "").ToLowerInvariant();
        if (n.Contains("windowtext"))
            return PptColor.Black;
        if (n.Contains("window"))
            return PptColor.White;
        return PptColor.Black;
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

    private static (double H, double S, double L) RgbToHsl(PptColor color)
    {
        double r = color.R / 255.0, g = color.G / 255.0, b = color.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b));
        double min = Math.Min(r, Math.Min(g, b));
        double l = (max + min) / 2.0;
        if (Math.Abs(max - min) < 1e-9)
            return (0, 0, l);
        double d = max - min;
        double s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        double h;
        if (max == r)
            h = (g - b) / d + (g < b ? 6 : 0);
        else if (max == g)
            h = (b - r) / d + 2;
        else
            h = (r - g) / d + 4;
        return (h * 60.0, s, l);
    }

    private static PptColor HslToRgb(double hDeg, double s, double l)
    {
        hDeg = ((hDeg % 360) + 360) % 360;
        s = Math.Clamp(s, 0, 1);
        l = Math.Clamp(l, 0, 1);
        double c = (1 - Math.Abs(2 * l - 1)) * s;
        double x = c * (1 - Math.Abs((hDeg / 60.0) % 2 - 1));
        double m = l - c / 2.0;
        double r, g, b;
        if (hDeg < 60) { r = c; g = x; b = 0; }
        else if (hDeg < 120) { r = x; g = c; b = 0; }
        else if (hDeg < 180) { r = 0; g = c; b = x; }
        else if (hDeg < 240) { r = 0; g = x; b = c; }
        else if (hDeg < 300) { r = x; g = 0; b = c; }
        else { r = c; g = 0; b = x; }
        return new PptColor(
            (byte)Math.Clamp(Math.Round((r + m) * 255), 0, 255),
            (byte)Math.Clamp(Math.Round((g + m) * 255), 0, 255),
            (byte)Math.Clamp(Math.Round((b + m) * 255), 0, 255));
    }

    private static Dictionary<string, (double X, double Y)[]> BuildPresetPolygons()
    {
        var map = new Dictionary<string, (double X, double Y)[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["triangle"] = new[] { (0.5, 0.0), (1.0, 1.0), (0.0, 1.0) },
            ["rtTriangle"] = new[] { (0.0, 0.0), (1.0, 1.0), (0.0, 1.0) },
            ["diamond"] = new[] { (0.5, 0.0), (1.0, 0.5), (0.5, 1.0), (0.0, 0.5) },
            ["parallelogram"] = new[] { (0.25, 0.0), (1.0, 0.0), (0.75, 1.0), (0.0, 1.0) },
            ["trapezoid"] = new[] { (0.25, 0.0), (0.75, 0.0), (1.0, 1.0), (0.0, 1.0) },
            ["pentagon"] = new[] { (0.5, 0.0), (1.0, 0.38), (0.82, 1.0), (0.18, 1.0), (0.0, 0.38) },
            ["hexagon"] = new[] { (0.25, 0.0), (0.75, 0.0), (1.0, 0.5), (0.75, 1.0), (0.25, 1.0), (0.0, 0.5) },
            ["octagon"] = new[] { (0.29, 0.0), (0.71, 0.0), (1.0, 0.29), (1.0, 0.71), (0.71, 1.0), (0.29, 1.0), (0.0, 0.71), (0.0, 0.29) },
            ["chevron"] = new[] { (0.0, 0.0), (0.75, 0.0), (1.0, 0.5), (0.75, 1.0), (0.0, 1.0), (0.25, 0.5) },
            ["homePlate"] = new[] { (0.0, 0.0), (0.75, 0.0), (1.0, 0.5), (0.75, 1.0), (0.0, 1.0) },
            ["rightArrow"] = new[] { (0.0, 0.25), (0.6, 0.25), (0.6, 0.0), (1.0, 0.5), (0.6, 1.0), (0.6, 0.75), (0.0, 0.75) },
            ["leftArrow"] = new[] { (1.0, 0.25), (0.4, 0.25), (0.4, 0.0), (0.0, 0.5), (0.4, 1.0), (0.4, 0.75), (1.0, 0.75) },
            ["upArrow"] = new[] { (0.25, 1.0), (0.25, 0.4), (0.0, 0.4), (0.5, 0.0), (1.0, 0.4), (0.75, 0.4), (0.75, 1.0) },
            ["downArrow"] = new[] { (0.25, 0.0), (0.25, 0.6), (0.0, 0.6), (0.5, 1.0), (1.0, 0.6), (0.75, 0.6), (0.75, 0.0) },
            ["plus"] = new[] { (0.35, 0.0), (0.65, 0.0), (0.65, 0.35), (1.0, 0.35), (1.0, 0.65), (0.65, 0.65), (0.65, 1.0), (0.35, 1.0), (0.35, 0.65), (0.0, 0.65), (0.0, 0.35), (0.35, 0.35) },
        };
        var star = new List<(double X, double Y)>();
        for (int i = 0; i < 10; i++)
        {
            double angle = -Math.PI / 2 + i * Math.PI / 5;
            double radius = i % 2 == 0 ? 0.5 : 0.2;
            star.Add((0.5 + Math.Cos(angle) * radius, 0.5 + Math.Sin(angle) * radius));
        }
        map["star5"] = star.ToArray();
        return map;
    }
}

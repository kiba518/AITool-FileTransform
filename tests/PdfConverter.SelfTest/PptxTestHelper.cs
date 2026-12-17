using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using SkiaSharp;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PdfConverter.SelfTest;

/// <summary>生成用于自测的样例 PPTX：标题/项目符号/图片/形状/背景/表格/备注/纯图片页。</summary>
internal static class PptxTestHelper
{
    private static P.ApplicationNonVisualDrawingProperties NvPr(P.PlaceholderValues? phType = null, uint? idx = null)
    {
        var nvPr = new P.ApplicationNonVisualDrawingProperties();
        if (phType is not null || idx.HasValue)
        {
            var ph = new P.PlaceholderShape();
            if (phType is not null)
                ph.Type = phType.Value;
            if (idx.HasValue)
                ph.Index = idx.Value;
            nvPr.Append(ph);
        }
        return nvPr;
    }

    private static A.Paragraph MakePara(string text, int sizeHundredths, bool bold, bool bullet = false, string? colorHex = null)
    {
        var pPr = new A.ParagraphProperties();
        if (bullet)
            pPr.Append(new A.CharacterBullet { Char = "•" });
        var rPr = new A.RunProperties { FontSize = sizeHundredths, Bold = bold, Language = "zh-CN" };
        if (colorHex is not null)
            rPr.Append(new A.SolidFill(new A.RgbColorModelHex { Val = colorHex }));
        return new A.Paragraph(pPr, new A.Run(rPr, new A.Text(text)));
    }

    private static A.TextBody MakeCellTextBody(params A.Paragraph[] paragraphs)
    {
        var textBody = new A.TextBody { BodyProperties = new A.BodyProperties(), ListStyle = new A.ListStyle() };
        foreach (A.Paragraph paragraph in paragraphs)
            textBody.Append(paragraph);
        return textBody;
    }

    private static P.TextBody MakeTextBody(A.BodyProperties bodyProperties, params A.Paragraph[] paragraphs)
    {
        var textBody = new P.TextBody { BodyProperties = bodyProperties, ListStyle = new A.ListStyle() };
        foreach (A.Paragraph paragraph in paragraphs)
            textBody.Append(paragraph);
        return textBody;
    }

    private static P.Shape MakeTextShape(uint id, string name, long x, long y, long cx, long cy, bool isTitle, params A.Paragraph[] paragraphs)
    {
        var textBody = new P.TextBody { BodyProperties = new A.BodyProperties(), ListStyle = new A.ListStyle() };
        foreach (A.Paragraph paragraph in paragraphs)
            textBody.Append(paragraph);
        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualShapeDrawingProperties(),
                NvPr(isTitle ? P.PlaceholderValues.Title : null)),
            new P.ShapeProperties(new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy })),
            textBody);
    }

    private static P.Shape MakeFilledRectShape(uint id, string name, long x, long y, long cx, long cy, string fillHex, string text, int sizeHundredths)
    {
        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualShapeDrawingProperties(),
                NvPr()),
            new P.ShapeProperties(
                new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                new A.SolidFill(new A.RgbColorModelHex { Val = fillHex })),
            MakeTextBody(new A.BodyProperties { Anchor = A.TextAnchoringTypeValues.Center }, MakePara(text, sizeHundredths, true, false, "FFFFFF")));
    }

    private static P.Picture MakePictureShape(uint id, string name, long x, long y, long cx, long cy, string relId)
    {
        return new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                NvPr()),
            new P.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
    }

    private static P.GraphicFrame MakeTableShape(uint id, string name, long x, long y, long cx, long cy, string[][] rows)
    {
        int columnCount = rows.Max(r => r.Length);
        long colWidth = cx / Math.Max(1, columnCount);
        var grid = new A.TableGrid();
        for (int c = 0; c < columnCount; c++)
            grid.Append(new A.GridColumn { Width = colWidth });

        var table = new A.Table(new A.TableProperties(), grid);
        foreach (string[] row in rows)
        {
            var tableRow = new A.TableRow { Height = 480000L };
            foreach (string cellText in row)
            {
                tableRow.Append(new A.TableCell(
                    MakeCellTextBody(MakePara(cellText, 1600, false)),
                    new A.TableCellProperties()));
            }
            table.Append(tableRow);
        }

        return new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualGraphicFrameDrawingProperties(),
                NvPr()),
            new P.Transform(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
            new A.Graphic(new A.GraphicData(table) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/table" }));
    }

    private static P.Shape MakeStyledShape(uint id, string name, long x, long y, long cx, long cy, string text, int sizeHundredths)
    {
        var style = new P.ShapeStyle();
        var lineRef = new A.LineReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 });
        lineRef.Index = 2U;
        var fillRef = new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 });
        fillRef.Index = 1U;
        var fontRef = new A.FontReference(new A.SchemeColor { Val = A.SchemeColorValues.Light1 });
        fontRef.Index = A.FontCollectionIndexValues.Minor;
        style.Append(lineRef, fillRef, fontRef);

        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualShapeDrawingProperties(),
                NvPr()),
            new P.ShapeProperties(new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy })),
            style,
            MakeTextBody(new A.BodyProperties { Anchor = A.TextAnchoringTypeValues.Center }, MakePara(text, sizeHundredths, true, false)));
    }

    private static P.Slide MakeGradientSlide(List<OpenXmlElement> shapes)
    {
        var tree = new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()));
        foreach (OpenXmlElement shape in shapes)
            tree.Append(shape);

        var common = new P.CommonSlideData(tree);
        common.PrependChild(new P.Background(new P.BackgroundProperties(new A.GradientFill(
            new A.GradientStopList(
                new A.GradientStop(new A.RgbColorModelHex { Val = "FFFFFF" }) { Position = 0 },
                new A.GradientStop(new A.RgbColorModelHex { Val = "B8CCE4" }) { Position = 100000 }),
            new A.LinearGradientFill { Angle = 5400000 }))));
        return new P.Slide(common, new P.ColorMapOverride(new A.MasterColorMapping()));
    }

    private static P.Slide MakeSlide(List<OpenXmlElement> shapes, string? backgroundHex = null)
    {
        var tree = new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()));
        foreach (OpenXmlElement shape in shapes)
            tree.Append(shape);

        var common = new P.CommonSlideData(tree);
        if (backgroundHex is not null)
            common.PrependChild(new P.Background(new P.BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = backgroundHex }))));
        return new P.Slide(common, new P.ColorMapOverride(new A.MasterColorMapping()));
    }

    public static void CreatePptx(string path, string pngPath, string jpgPath)
    {
        using PresentationDocument document = PresentationDocument.Create(path, PresentationDocumentType.Presentation);
        PresentationPart presPart = document.AddPresentationPart();
        var slideIdList = new P.SlideIdList();
        presPart.Presentation = new P.Presentation(
            new P.SlideMasterIdList(new P.SlideMasterId { Id = 2147483648U, RelationshipId = "rId1" }),
            slideIdList,
            new P.SlideSize { Cx = (Int32Value)12192000, Cy = (Int32Value)6858000, Type = P.SlideSizeValues.Custom },
            new P.NotesSize { Cx = 6858000L, Cy = 9144000L },
            new P.DefaultTextStyle());

        SlideMasterPart masterPart = presPart.AddNewPart<SlideMasterPart>("rId1");
        masterPart.SlideMaster = new P.SlideMaster(
            new P.CommonSlideData(new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 20U, Name = "MasterBar" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr()),
                    new P.ShapeProperties(
                        new A.Transform2D(new A.Offset { X = 0, Y = 6400000 }, new A.Extents { Cx = 12192000, Cy = 250000 }),
                        new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }))))),
            new P.ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink,
            });
        masterPart.SlideMaster.AppendChild(new P.SlideLayoutIdList(new P.SlideLayoutId { Id = 2147483649U, RelationshipId = "rId1" }));

        SlideLayoutPart layoutPart = masterPart.AddNewPart<SlideLayoutPart>("rId1");
        layoutPart.SlideLayout = new P.SlideLayout(
            new P.CommonSlideData(new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 2U, Name = "LayoutTitle" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr(P.PlaceholderValues.Title)),
                    new P.ShapeProperties(new A.Transform2D(new A.Offset { X = 700000, Y = 450000 }, new A.Extents { Cx = 10600000, Cy = 1000000 }))),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 3U, Name = "LayoutBody" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr(P.PlaceholderValues.Body, 1U)),
                    new P.ShapeProperties(new A.Transform2D(new A.Offset { X = 800000, Y = 1800000 }, new A.Extents { Cx = 6200000, Cy = 1800000 }))))) { Name = "Blank" },
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = P.SlideLayoutValues.Blank,
            Preserve = true,
        };
        layoutPart.AddPart(masterPart);

        ThemePart themePart = masterPart.AddNewPart<ThemePart>("rId2");
        using (var themeWriter = new StreamWriter(themePart.GetStream(FileMode.Create, FileAccess.Write), new UTF8Encoding(false)))
            themeWriter.Write(ThemeXml);

        // 第 1 页：标题 + 项目符号正文 + 图片 + 形状色块 + 背景色 + 备注
        SlidePart slide1 = presPart.AddNewPart<SlidePart>();
        slide1.AddPart(layoutPart, "rId1");
        ImagePart imagePart1 = slide1.AddImagePart(ImagePartType.Png);
        using (FileStream fs = File.OpenRead(pngPath))
            imagePart1.FeedData(fs);
        string rel1 = slide1.GetIdOfPart(imagePart1);

        slide1.Slide = MakeSlide(new List<OpenXmlElement>
        {
            MakeTextShape(2, "Title", 700000, 450000, 10600000, 1000000, true, MakePara("季度汇报演示文稿", 4000, true, false, "1F4E79")),
            MakeTextShape(3, "Content", 800000, 1800000, 6200000, 1800000, false,
                MakePara("第一点：介绍项目进展", 2400, false, true),
                MakePara("第二点：展示图片与表格", 2400, false, true)),
            MakePictureShape(4, "Picture", 7200000, 1600000, 3600000, 2400000, rel1),
            MakeFilledRectShape(5, "Banner", 800000, 5650000, 9000000, 600000, "4472C4", "底部色块：形状渲染测试", 2000),
            MakeStyledShape(6, "StyledBox", 800000, 3950000, 5600000, 1150000, "样式引用形状：主题填充与线条", 2000),
        }, "EEF3FA");
        slideIdList.AppendChild(new P.SlideId { Id = 256U, RelationshipId = presPart.GetIdOfPart(slide1) });

        NotesSlidePart notesPart = slide1.AddNewPart<NotesSlidePart>();
        notesPart.NotesSlide = new P.NotesSlide(new P.CommonSlideData(new P.ShapeTree(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()),
            new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 2U, Name = "Notes" },
                    new P.NonVisualShapeDrawingProperties(),
                    NvPr(P.PlaceholderValues.Body)),
                new P.ShapeProperties(),
                MakeTextBody(new A.BodyProperties(), MakePara("这是演讲者备注。", 1400, false))))));

        // 第 2 页：标题文本框 + 表格
        SlidePart slide2 = presPart.AddNewPart<SlidePart>();
        slide2.AddPart(layoutPart, "rId1");
        slide2.Slide = MakeSlide(new List<OpenXmlElement>
        {
            MakeTextShape(2, "Title2", 700000, 500000, 9000000, 800000, true, MakePara("数据表格页", 3200, true, false, "1F4E79")),
            MakeTableShape(3, "Table", 1000000, 1900000, 5200000, 1440000, new[]
            {
                new[] { "姓名", "分数" },
                new[] { "张三", "95" },
                new[] { "李四", "88" },
            }),
        });
        slideIdList.AppendChild(new P.SlideId { Id = 257U, RelationshipId = presPart.GetIdOfPart(slide2) });

        // 第 3 页：纯图片（无文字）
        SlidePart slide3 = presPart.AddNewPart<SlidePart>();
        slide3.AddPart(layoutPart, "rId1");
        ImagePart imagePart2 = slide3.AddImagePart(ImagePartType.Jpeg);
        using (FileStream fs = File.OpenRead(jpgPath))
            imagePart2.FeedData(fs);
        string rel2 = slide3.GetIdOfPart(imagePart2);
        slide3.Slide = MakeSlide(new List<OpenXmlElement>
        {
            MakePictureShape(2, "Picture2", 600000, 500000, 8000000, 4800000, rel2),
        });
        slideIdList.AppendChild(new P.SlideId { Id = 258U, RelationshipId = presPart.GetIdOfPart(slide3) });

        // 第 4 页：占位符无 xfrm（从版式继承位置）+ 渐变背景
        SlidePart slide4 = presPart.AddNewPart<SlidePart>();
        slide4.AddPart(layoutPart, "rId1");
        slide4.Slide = MakeGradientSlide(new List<OpenXmlElement>
        {
            new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 2U, Name = "Title 1" },
                    new P.NonVisualShapeDrawingProperties(),
                    NvPr(P.PlaceholderValues.Title)),
                new P.ShapeProperties(),
                MakeTextBody(new A.BodyProperties(), MakePara("占位符继承标题", 4000, true, false, "1F4E79"))),
            new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 3U, Name = "Content 1" },
                    new P.NonVisualShapeDrawingProperties(),
                    NvPr(P.PlaceholderValues.Body)),
                new P.ShapeProperties(),
                MakeTextBody(new A.BodyProperties(), MakePara("占位符继承正文内容：位置来自版式", 2400, false, false, "333333"))),
        });
        slideIdList.AppendChild(new P.SlideId { Id = 259U, RelationshipId = presPart.GetIdOfPart(slide4) });

        presPart.Presentation.Save();
    }

    private const string ThemeXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
          <a:themeElements>
            <a:clrScheme name="Office">
              <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
              <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
              <a:dk2><a:srgbClr val="44546A"/></a:dk2>
              <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
              <a:accent1><a:srgbClr val="2E75B6"/></a:accent1>
              <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
              <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
              <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
              <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
              <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
              <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
              <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
            </a:clrScheme>
            <a:fontScheme name="Office">
              <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
              <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
            </a:fontScheme>
            <a:fmtScheme name="Office">
              <a:fillStyleLst>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
              </a:fillStyleLst>
              <a:lnStyleLst>
                <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
                <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
                <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
              </a:lnStyleLst>
              <a:effectStyleLst>
                <a:effectStyle><a:effectLst/></a:effectStyle>
                <a:effectStyle><a:effectLst/></a:effectStyle>
                <a:effectStyle><a:effectLst/></a:effectStyle>
              </a:effectStyleLst>
              <a:bgFillStyleLst>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
              </a:bgFillStyleLst>
            </a:fmtScheme>
          </a:themeElements>
        </a:theme>
        """;


    private static A.RunProperties MakeRunProps(int sizeHundredths, bool bold, string? colorHex, string? typeface)
    {
        var rp = new A.RunProperties { FontSize = sizeHundredths, Bold = bold };
        if (colorHex is not null)
            rp.Append(new A.SolidFill(new A.RgbColorModelHex { Val = colorHex }));
        if (typeface is not null)
        {
            rp.Append(new A.LatinFont { Typeface = typeface });
            rp.Append(new A.EastAsianFont { Typeface = typeface });
        }
        return rp;
    }

    /// <summary>生成用于回归测试的 PPTX：版式 showMasterSp=0、标题占位符与版式红底填充、idx 不匹配的内容占位符、楷体项目符号。</summary>
    public static void CreateLayoutInheritancePptx(string path)
    {
        using PresentationDocument document = PresentationDocument.Create(path, PresentationDocumentType.Presentation);
        PresentationPart presPart = document.AddPresentationPart();
        var slideIdList = new P.SlideIdList();
        presPart.Presentation = new P.Presentation(
            new P.SlideMasterIdList(new P.SlideMasterId { Id = 2147483648U, RelationshipId = "rId1" }),
            slideIdList,
            new P.SlideSize { Cx = (Int32Value)12192000, Cy = (Int32Value)6858000, Type = P.SlideSizeValues.Custom },
            new P.NotesSize { Cx = 6858000L, Cy = 9144000L },
            new P.DefaultTextStyle());

        SlideMasterPart masterPart = presPart.AddNewPart<SlideMasterPart>("rId1");
        masterPart.SlideMaster = new P.SlideMaster(
            new P.CommonSlideData(new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 20U, Name = "MasterBar" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr()),
                    new P.ShapeProperties(
                        new A.Transform2D(new A.Offset { X = 0, Y = 6400000 }, new A.Extents { Cx = 12192000, Cy = 250000 }),
                        new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }))))),
            new P.ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink,
            });
        masterPart.SlideMaster.AppendChild(new P.SlideLayoutIdList(new P.SlideLayoutId { Id = 2147483649U, RelationshipId = "rId1" }));

        SlideLayoutPart layoutPart = masterPart.AddNewPart<SlideLayoutPart>("rId1");
        // 版式标题占位符：带位置与红色填充；版式内容占位符：无 type、idx=1
        layoutPart.SlideLayout = new P.SlideLayout(
            new P.CommonSlideData(new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 2U, Name = "LayoutTitle" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr(P.PlaceholderValues.Title)),
                    new P.ShapeProperties(
                        new A.Transform2D(new A.Offset { X = 700000, Y = 450000 }, new A.Extents { Cx = 10600000, Cy = 1000000 }),
                        new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                        new A.SolidFill(new A.RgbColorModelHex { Val = "C00000" }))),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 3U, Name = "LayoutBody" },
                        new P.NonVisualShapeDrawingProperties(),
                        NvPr(null, 1U)),
                    new P.ShapeProperties(new A.Transform2D(new A.Offset { X = 800000, Y = 1800000 }, new A.Extents { Cx = 9000000, Cy = 3000000 }))))) { Name = "Blank" },
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = P.SlideLayoutValues.Blank,
            Preserve = true,
            ShowMasterShapes = false,
        };
        layoutPart.AddPart(masterPart);

        ThemePart themePart = masterPart.AddNewPart<ThemePart>("rId2");
        using (var themeWriter = new StreamWriter(themePart.GetStream(FileMode.Create, FileAccess.Write), new UTF8Encoding(false)))
            themeWriter.Write(ThemeXml);

        SlidePart slide = presPart.AddNewPart<SlidePart>();
        slide.AddPart(layoutPart, "rId1");

        var titleRun = new A.Run(MakeRunProps(3200, true, "FFFFFF", null), new A.Text("继承红底标题"));
        var slideTitle = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = 2U, Name = "Title 1" },
                new P.NonVisualShapeDrawingProperties(),
                NvPr(P.PlaceholderValues.Title)),
            new P.ShapeProperties(),
            MakeTextBody(new A.BodyProperties(), new A.Paragraph(titleRun)));

        var bodyRun1 = new A.Run(MakeRunProps(2400, false, null, "楷体"), new A.Text("版式继承正文第一行"));
        var bulletPPr = new A.ParagraphProperties();
        bulletPPr.Append(new A.CharacterBullet { Char = "•" });
        var bodyRun2 = new A.Run(MakeRunProps(2400, false, null, "楷体"), new A.Text("项目符号正文第二行"));
        var slideBody = new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = 3U, Name = "Content 1" },
                new P.NonVisualShapeDrawingProperties(),
                NvPr(null, 13U)),
            new P.ShapeProperties(),
            MakeTextBody(new A.BodyProperties(),
                new A.Paragraph(bodyRun1),
                new A.Paragraph(bulletPPr, bodyRun2)));

        slide.Slide = MakeSlide(new List<OpenXmlElement> { slideTitle, slideBody });
        slideIdList.AppendChild(new P.SlideId { Id = 256U, RelationshipId = presPart.GetIdOfPart(slide) });
        presPart.Presentation.Save();
    }

    public static bool HasColorNear(SKBitmap bmp, int r, int g, int b, int tolerance)
    {
        for (int y = 0; y < bmp.Height; y += 2)
        {
            for (int x = 0; x < bmp.Width; x += 2)
            {
                SKColor c = bmp.GetPixel(x, y);
                if (Math.Abs(c.Red - r) <= tolerance && Math.Abs(c.Green - g) <= tolerance && Math.Abs(c.Blue - b) <= tolerance)
                    return true;
            }
        }
        return false;
    }

    public static bool TopBottomColorsDiffer(SKBitmap bmp)
    {
        SKColor top = bmp.GetPixel(bmp.Width / 2, Math.Min(5, bmp.Height - 1));
        SKColor bottom = bmp.GetPixel(bmp.Width / 2, Math.Max(0, bmp.Height - 30));
        return Math.Abs(top.Red - bottom.Red) + Math.Abs(top.Green - bottom.Green) + Math.Abs(top.Blue - bottom.Blue) > 25;
    }

    public static bool HasNonWhitePixels(SKBitmap bmp)
    {
        int stepX = Math.Max(1, bmp.Width / 40);
        int stepY = Math.Max(1, bmp.Height / 40);
        for (int y = 0; y < bmp.Height; y += stepY)
        {
            for (int x = 0; x < bmp.Width; x += stepX)
            {
                SKColor c = bmp.GetPixel(x, y);
                if (c.Red < 235 || c.Green < 235 || c.Blue < 235)
                    return true;
            }
        }
        return false;
    }
}

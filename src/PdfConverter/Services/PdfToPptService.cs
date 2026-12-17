using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PdfConverter.Models;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace PdfConverter.Services;

public static class PdfToPptService
{
    private const long MaxSlideDimensionEmu = 12192000; // 13.333 英寸

    public static FileOutcome Convert(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            int totalPages = PdfRenderService.GetPageCount(pdfPath);
            var pages = PageRangeParser.Parse(options.PageRange, totalPages);

            Directory.CreateDirectory(options.OutputDirectory);
            string outPath = OutputPathHelper.GetUniquePath(
                options.OutputDirectory,
                Path.GetFileNameWithoutExtension(pdfPath) + ".pptx");

            // 依据第一页宽高比确定幻灯片尺寸
            long slideWidthEmu;
            long slideHeightEmu;
            using (var firstBitmap = PdfRenderService.RenderPageBitmap(pdfPath, pages[0] - 1, 96))
            {
                double w = Math.Max(1, firstBitmap.Width);
                double h = Math.Max(1, firstBitmap.Height);
                if (w >= h)
                {
                    slideWidthEmu = MaxSlideDimensionEmu;
                    slideHeightEmu = Math.Max(914400, (long)Math.Round(MaxSlideDimensionEmu * h / w));
                }
                else
                {
                    slideHeightEmu = MaxSlideDimensionEmu;
                    slideWidthEmu = Math.Max(914400, (long)Math.Round(MaxSlideDimensionEmu * w / h));
                }
            }

            using (PresentationDocument document = PresentationDocument.Create(outPath, PresentationDocumentType.Presentation))
            {
                PresentationPart presentationPart = document.AddPresentationPart();
                var slideMasterIdList = new P.SlideMasterIdList(
                    new P.SlideMasterId { Id = 2147483648U, RelationshipId = "rId1" });
                var slideIdList = new P.SlideIdList();
                var presentation = new P.Presentation(
                    slideMasterIdList,
                    slideIdList,
                    new P.SlideSize { Cx = (Int32Value)(int)slideWidthEmu, Cy = (Int32Value)(int)slideHeightEmu, Type = P.SlideSizeValues.Custom },
                    new P.NotesSize { Cx = 6858000L, Cy = 9144000L },
                    new P.DefaultTextStyle());
                presentationPart.Presentation = presentation;

                // 母版
                SlideMasterPart slideMasterPart = presentationPart.AddNewPart<SlideMasterPart>("rId1");
                var slideMaster = new P.SlideMaster(
                    new P.CommonSlideData(new P.ShapeTree(
                        new P.NonVisualGroupShapeProperties(
                            new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                            new P.NonVisualGroupShapeDrawingProperties(),
                            new P.ApplicationNonVisualDrawingProperties()),
                        new P.GroupShapeProperties(new A.TransformGroup()))),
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
                slideMaster.AppendChild(new P.SlideLayoutIdList(
                    new P.SlideLayoutId { Id = 2147483649U, RelationshipId = "rId1" }));
                slideMasterPart.SlideMaster = slideMaster;

                // 空白版式
                SlideLayoutPart slideLayoutPart = slideMasterPart.AddNewPart<SlideLayoutPart>("rId1");
                var slideLayout = new P.SlideLayout(
                    new P.CommonSlideData(new P.ShapeTree(
                        new P.NonVisualGroupShapeProperties(
                            new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                            new P.NonVisualGroupShapeDrawingProperties(),
                            new P.ApplicationNonVisualDrawingProperties()),
                        new P.GroupShapeProperties(new A.TransformGroup())))
                    { Name = "Blank" },
                    new P.ColorMapOverride(new A.MasterColorMapping()))
                {
                    Type = P.SlideLayoutValues.Blank,
                    Preserve = true,
                };
                slideLayoutPart.SlideLayout = slideLayout;
                slideLayoutPart.AddPart(slideMasterPart);

                // 主题
                ThemePart themePart = slideMasterPart.AddNewPart<ThemePart>("rId2");
                using (var writer = new StreamWriter(themePart.GetStream(FileMode.Create, FileAccess.Write), new UTF8Encoding(false)))
                    writer.Write(MinimalThemeXml);

                // 每页一张幻灯片
                for (int i = 0; i < pages.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    int page = pages[i];
                    byte[] png = PdfRenderService.RenderPagePng(pdfPath, page - 1, options.Dpi);

                    SlidePart slidePart = presentationPart.AddNewPart<SlidePart>();
                    slidePart.AddPart(slideLayoutPart, "rId1");
                    ImagePart imagePart = slidePart.AddImagePart(ImagePartType.Png);
                    using (var ms = new MemoryStream(png))
                        imagePart.FeedData(ms);
                    string imageRelationshipId = slidePart.GetIdOfPart(imagePart);

                    slidePart.Slide = new P.Slide(
                        new P.CommonSlideData(new P.ShapeTree(
                            new P.NonVisualGroupShapeProperties(
                                new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                                new P.NonVisualGroupShapeDrawingProperties(),
                                new P.ApplicationNonVisualDrawingProperties()),
                            new P.GroupShapeProperties(new A.TransformGroup()),
                            new P.Picture(
                                new P.NonVisualPictureProperties(
                                    new P.NonVisualDrawingProperties { Id = 2U, Name = $"Page {page}" },
                                    new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                                    new P.ApplicationNonVisualDrawingProperties()),
                                new P.BlipFill(
                                    new A.Blip { Embed = imageRelationshipId },
                                    new A.Stretch(new A.FillRectangle())),
                                new P.ShapeProperties(
                                    new A.Transform2D(
                                        new A.Offset { X = 0L, Y = 0L },
                                        new A.Extents { Cx = slideWidthEmu, Cy = slideHeightEmu }),
                                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))),
                        new P.ColorMapOverride(new A.MasterColorMapping()));

                    string slideRelId = presentationPart.GetIdOfPart(slidePart);
                    slideIdList.AppendChild(new P.SlideId
                    {
                        Id = (uint)(256 + i),
                        RelationshipId = slideRelId,
                    });

                    percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
                }

                presentationPart.Presentation.Save();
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

    private const string MinimalThemeXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
          <a:themeElements>
            <a:clrScheme name="Office">
              <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
              <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
              <a:dk2><a:srgbClr val="44546A"/></a:dk2>
              <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
              <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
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
                <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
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
}

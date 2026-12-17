using PDFtoImage;
using PdfConverter.Models;
using SkiaSharp;

namespace PdfConverter.Services;

public static class PdfRenderService
{
    public static int GetPageCount(string pdfPath)
    {
        using var fs = File.OpenRead(pdfPath);
        return Conversion.GetPageCount(fs, false, null);
    }

    public static SKBitmap RenderPageBitmap(string pdfPath, int pageIndex0, int dpi)
    {
        using var fs = File.OpenRead(pdfPath);
        return Conversion.ToImage(fs, pageIndex0, false, null, new RenderOptions(Dpi: dpi));
    }

    public static byte[] RenderPagePng(string pdfPath, int pageIndex0, int dpi)
    {
        using SKBitmap bitmap = RenderPageBitmap(pdfPath, pageIndex0, dpi);
        using SKImage image = SKImage.FromBitmap(bitmap);
        using SKData data = image.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    public static FileOutcome ConvertToImages(
        string pdfPath,
        ConversionOptions options,
        CancellationToken ct,
        IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            int pageCount = GetPageCount(pdfPath);
            var pages = PageRangeParser.Parse(options.PageRange, pageCount);
            string baseName = Path.GetFileNameWithoutExtension(pdfPath);
            string folder = options.OutputDirectory;
            Directory.CreateDirectory(folder);

            for (int i = 0; i < pages.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                int page = pages[i];
                string ext = options.OutputJpeg ? ".jpg" : ".png";
                string outPath = OutputPathHelper.GetUniquePath(folder, $"{baseName}_第{page}页{ext}");

                using SKBitmap bitmap = RenderPageBitmap(pdfPath, page - 1, options.Dpi);
                using SKImage image = SKImage.FromBitmap(bitmap);
                using SKData data = options.OutputJpeg
                    ? image.Encode(SKEncodedImageFormat.Jpeg, 90)
                    : image.Encode(SKEncodedImageFormat.Png, 100);
                using (FileStream fs = File.Create(outPath))
                    data.SaveTo(fs);

                outcome.OutputFiles.Add(outPath);
                percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
            }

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

    public static string DescribeError(Exception ex) => ex switch
    {
        ArgumentException => ex.Message,
        UnauthorizedAccessException => "没有权限读写文件： " + ex.Message,
        FileNotFoundException fnf => "找不到文件：" + fnf.FileName,
        IOException => "文件读写失败：" + ex.Message,
        _ => ex.Message,
    };
}

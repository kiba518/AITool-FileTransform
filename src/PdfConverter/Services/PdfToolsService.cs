using PdfConverter.Models;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace PdfConverter.Services;

public static class PdfToolsService
{
    public static FileOutcome Merge(IReadOnlyList<string> pdfPaths, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = string.Join("; ", pdfPaths) };
        try
        {
            if (pdfPaths.Count < 2)
                throw new ArgumentException("合并 PDF 至少需要 2 个文件。");

            Directory.CreateDirectory(options.OutputDirectory);
            string fileName = string.IsNullOrWhiteSpace(options.MergedFileName) ? "合并结果" : options.MergedFileName.Trim();
            fileName = OutputPathHelper.EnsureExtension(fileName, ".pdf");
            string outPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, fileName);

            using (var output = new PdfDocument())
            {
                for (int i = 0; i < pdfPaths.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    using PdfDocument input = OpenPdf(pdfPaths[i], PdfDocumentOpenMode.Import);
                    for (int p = 0; p < input.PageCount; p++)
                        output.AddPage(input.Pages[p]);
                    percent?.Report((int)Math.Round((i + 1) * 100.0 / pdfPaths.Count));
                }
                output.Save(outPath);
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
            outcome.Error = DescribePdfError(ex);
        }
        return outcome;
    }

    public static FileOutcome Split(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            int everyN = Math.Max(1, options.SplitEveryN);
            Directory.CreateDirectory(options.OutputDirectory);
            string baseName = Path.GetFileNameWithoutExtension(pdfPath);

            using PdfDocument input = OpenPdf(pdfPath, PdfDocumentOpenMode.Import);
            int total = input.PageCount;
            if (total == 0)
                throw new ArgumentException("PDF 文件中没有页面。");

            for (int start = 0; start < total; start += everyN)
            {
                ct.ThrowIfCancellationRequested();
                int end = Math.Min(total, start + everyN);
                using var output = new PdfDocument();
                for (int p = start; p < end; p++)
                    output.AddPage(input.Pages[p]);

                string suffix = everyN == 1 ? $"第{start + 1}页" : $"第{start + 1}-{end}页";
                string outPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, $"{baseName}_{suffix}.pdf");
                output.Save(outPath);
                outcome.OutputFiles.Add(outPath);
                percent?.Report((int)Math.Round(end * 100.0 / total));
            }

            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = DescribePdfError(ex);
        }
        return outcome;
    }

    public static FileOutcome ExtractPages(string pdfPath, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        var outcome = new FileOutcome { InputFile = pdfPath };
        try
        {
            Directory.CreateDirectory(options.OutputDirectory);
            string baseName = Path.GetFileNameWithoutExtension(pdfPath);

            using PdfDocument input = OpenPdf(pdfPath, PdfDocumentOpenMode.Import);
            var pages = PageRangeParser.Parse(options.PageRange, input.PageCount);

            using var output = new PdfDocument();
            for (int i = 0; i < pages.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                output.AddPage(input.Pages[pages[i] - 1]);
                percent?.Report((int)Math.Round((i + 1) * 100.0 / pages.Count));
            }

            string suffix = string.IsNullOrWhiteSpace(options.PageRange) ? "全部" : options.PageRange.Trim();
            string outPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, $"{baseName}_提取{suffix}.pdf");
            output.Save(outPath);
            outcome.OutputFiles.Add(outPath);
            outcome.Success = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            outcome.Error = DescribePdfError(ex);
        }
        return outcome;
    }

    private static PdfDocument OpenPdf(string path, PdfDocumentOpenMode mode)
    {
        try
        {
            return PdfReader.Open(path, mode);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException("无法打开 PDF（文件可能已加密、损坏或格式不受支持）：" + ex.Message, ex);
        }
    }

    private static string DescribePdfError(Exception ex) => ex switch
    {
        ArgumentException => ex.Message,
        InvalidOperationException => ex.Message,
        UnauthorizedAccessException => "没有权限读写文件：" + ex.Message,
        FileNotFoundException fnf => "找不到文件：" + fnf.FileName,
        IOException => "文件读写失败：" + ex.Message,
        _ => "PDF 处理失败：" + ex.Message,
    };
}

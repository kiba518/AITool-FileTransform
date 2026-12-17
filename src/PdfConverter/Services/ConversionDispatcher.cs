using PdfConverter.Models;

namespace PdfConverter.Services;

public static class ConversionDispatcher
{
    public static BatchResult Run(
        OperationType operation,
        IReadOnlyList<string> inputFiles,
        ConversionOptions options,
        IProgress<ConversionProgress>? progress = null,
        CancellationToken ct = default)
    {
        var result = new BatchResult();
        OperationInfo info = OperationCatalog.Get(operation);

        if (string.IsNullOrWhiteSpace(options.OutputDirectory))
            throw new ArgumentException("请先选择输出目录。");
        options.OutputDirectory = Path.GetFullPath(options.OutputDirectory);
        Directory.CreateDirectory(options.OutputDirectory);

        if (inputFiles.Count == 0)
            throw new ArgumentException("请先添加要转换的文件。");

        if (info.CombineInputs)
            return RunCombined(operation, info, inputFiles, options, progress, ct);

        int fileCount = inputFiles.Count;
        for (int i = 0; i < fileCount; i++)
        {
            string file = inputFiles[i];
            if (ct.IsCancellationRequested)
            {
                result.Canceled = true;
                for (int j = i; j < fileCount; j++)
                    result.Outcomes.Add(new FileOutcome { InputFile = inputFiles[j], Error = "未处理（已取消）" });
                break;
            }

            string? validationError = ValidateFile(file, info);
            if (validationError is not null)
            {
                result.Outcomes.Add(new FileOutcome { InputFile = file, Error = validationError });
                progress?.Report(new ConversionProgress($"跳过：{Path.GetFileName(file)}（{validationError}）", Percent(i + 1, fileCount)));
                continue;
            }

            progress?.Report(new ConversionProgress($"开始处理：{Path.GetFileName(file)}", Percent(i, fileCount)));

            int fileIndex = i;
            var inner = new InlineProgress(p =>
                progress?.Report(new ConversionProgress("", PercentWithInner(fileIndex, p, fileCount))));

            FileOutcome outcome;
            try
            {
                outcome = ConvertSingle(operation, file, options, ct, inner);
            }
            catch (OperationCanceledException)
            {
                result.Canceled = true;
                result.Outcomes.Add(new FileOutcome { InputFile = file, Error = "用户已取消。" });
                for (int j = i + 1; j < fileCount; j++)
                    result.Outcomes.Add(new FileOutcome { InputFile = inputFiles[j], Error = "未处理（已取消）" });
                break;
            }
            catch (Exception ex)
            {
                outcome = new FileOutcome { InputFile = file, Error = ex.Message };
            }

            result.Outcomes.Add(outcome);
            int donePercent = Percent(i + 1, fileCount);
            if (outcome.Success)
            {
                string outputs = outcome.OutputFiles.Count <= 3
                    ? string.Join("、", outcome.OutputFiles.Select(Path.GetFileName))
                    : $"{outcome.OutputFiles.Count} 个文件";
                progress?.Report(new ConversionProgress($"完成：{Path.GetFileName(file)} → {outputs}", donePercent));
            }
            else
            {
                progress?.Report(new ConversionProgress($"失败：{Path.GetFileName(file)}（{outcome.Error}）", donePercent));
            }
            foreach (string warning in outcome.Warnings)
                progress?.Report(new ConversionProgress("提示：" + warning, donePercent));
        }
        return result;
    }

    private static BatchResult RunCombined(
        OperationType operation,
        OperationInfo info,
        IReadOnlyList<string> inputFiles,
        ConversionOptions options,
        IProgress<ConversionProgress>? progress,
        CancellationToken ct)
    {
        var result = new BatchResult();
        var valid = new List<string>();

        foreach (string file in inputFiles)
        {
            string? error = ValidateFile(file, info);
            if (error is not null)
            {
                result.Outcomes.Add(new FileOutcome { InputFile = file, Error = error });
                progress?.Report(new ConversionProgress($"跳过：{Path.GetFileName(file)}（{error}）", 0));
            }
            else
            {
                valid.Add(file);
            }
        }

        if (valid.Count == 0)
            return result;

        if (operation == OperationType.MergePdf && valid.Count < 2)
        {
            result.Outcomes.Add(new FileOutcome
            {
                InputFile = string.Join("; ", valid),
                Error = "合并 PDF 至少需要 2 个有效的 PDF 文件。",
            });
            progress?.Report(new ConversionProgress("失败：合并 PDF 至少需要 2 个有效的 PDF 文件。", 0));
            return result;
        }

        string outputName;
        if (operation == OperationType.MergePdf)
        {
            string merged = string.IsNullOrWhiteSpace(options.MergedFileName) ? "合并结果" : options.MergedFileName.Trim();
            outputName = OutputPathHelper.EnsureExtension(merged, ".pdf");
        }
        else
        {
            outputName = valid.Count == 1
                ? Path.GetFileNameWithoutExtension(valid[0]) + ".pdf"
                : "合并图片.pdf";
        }
        string outputPath = OutputPathHelper.GetUniquePath(options.OutputDirectory, outputName);

        progress?.Report(new ConversionProgress($"开始处理：{string.Join("、", valid.Select(Path.GetFileName))}", 0));

        var inner = new InlineProgress(p =>
            progress?.Report(new ConversionProgress("", Math.Clamp(p, 0, 100))));

        FileOutcome outcome;
        try
        {
            outcome = operation == OperationType.MergePdf
                ? PdfToolsService.Merge(valid, options, ct, inner)
                : PdfCreateService.ImagesToPdf(valid, outputPath, ct, inner);
        }
        catch (OperationCanceledException)
        {
            result.Canceled = true;
            result.Outcomes.Add(new FileOutcome { InputFile = string.Join("; ", valid), Error = "用户已取消。" });
            return result;
        }
        catch (Exception ex)
        {
            outcome = new FileOutcome { InputFile = string.Join("; ", valid), Error = ex.Message };
        }

        result.Outcomes.Add(outcome);
        if (outcome.Success)
            progress?.Report(new ConversionProgress($"完成：{string.Join("、", outcome.OutputFiles.Select(Path.GetFileName))}", 100));
        else
            progress?.Report(new ConversionProgress($"失败：{outcome.Error}", 100));
        foreach (string warning in outcome.Warnings)
            progress?.Report(new ConversionProgress("提示：" + warning, 100));

        return result;
    }

    private static FileOutcome ConvertSingle(OperationType operation, string file, ConversionOptions options, CancellationToken ct, IProgress<int>? percent)
    {
        string directory = options.OutputDirectory;
        string baseName = Path.GetFileNameWithoutExtension(file);

        switch (operation)
        {
            case OperationType.WordToPdf:
                return PdfCreateService.DocxToPdf(file, OutputPathHelper.GetUniquePath(directory, baseName + ".pdf"), options, ct, percent);
            case OperationType.TextToPdf:
                return PdfCreateService.TextToPdf(file, OutputPathHelper.GetUniquePath(directory, baseName + ".pdf"), options, ct, percent);
            case OperationType.HtmlToPdf:
                return PdfCreateService.HtmlToPdf(file, OutputPathHelper.GetUniquePath(directory, baseName + ".pdf"), options, ct, percent);
            case OperationType.PptToPdf:
                return PptxService.ToPdf(file, OutputPathHelper.GetUniquePath(directory, baseName + ".pdf"), options, ct, percent);
            case OperationType.PptToImages:
                return PptxService.ToImages(file, options, ct, percent);
            case OperationType.PptToWord:
                return PptxService.ToWord(file, options, ct, percent);
            case OperationType.PptToText:
                return PptxService.ToText(file, options, ct, percent);
            case OperationType.PptToHtml:
                return PptxService.ToHtml(file, options, ct, percent);
            case OperationType.PdfToImages:
                return PdfRenderService.ConvertToImages(file, options, ct, percent);
            case OperationType.PdfToWord:
                return PdfTextService.ConvertToWord(file, options, ct, percent);
            case OperationType.PdfToText:
                return PdfTextService.ConvertToText(file, options, ct, percent);
            case OperationType.PdfToExcel:
                return PdfTextService.ConvertToExcel(file, options, ct, percent);
            case OperationType.PdfToPpt:
                return PdfToPptService.Convert(file, options, ct, percent);
            case OperationType.PdfToHtml:
                return PdfTextService.ConvertToHtml(file, options, ct, percent);
            case OperationType.SplitPdf:
                return PdfToolsService.Split(file, options, ct, percent);
            case OperationType.ExtractPages:
                return PdfToolsService.ExtractPages(file, options, ct, percent);
            default:
                throw new InvalidOperationException("不支持的转换类型：" + operation);
        }
    }

    private static string? ValidateFile(string file, OperationInfo info)
    {
        if (!File.Exists(file))
            return "找不到文件";
        string ext = Path.GetExtension(file).ToLowerInvariant();
        if (!info.Extensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
            return $"当前功能不支持该文件类型（支持 {string.Join("/", info.Extensions)}）";
        return null;
    }

    private static int Percent(int index, int count) =>
        count <= 0 ? 0 : (int)Math.Round(index * 100.0 / count);

    private static int PercentWithInner(int fileIndex, int innerPercent, int count) =>
        count <= 0 ? 0 : (int)Math.Round((fileIndex * 100.0 + Math.Clamp(innerPercent, 0, 100)) / count);

    private sealed class InlineProgress : IProgress<int>
    {
        private readonly Action<int> _handler;
        public InlineProgress(Action<int> handler) => _handler = handler;
        public void Report(int value) => _handler(value);
    }
}

namespace PdfConverter.Models;

public enum OperationType
{
    ImagesToPdf,
    WordToPdf,
    TextToPdf,
    HtmlToPdf,
    PptToPdf,
    PdfToImages,
    PdfToWord,
    PdfToText,
    PdfToExcel,
    PdfToPpt,
    PdfToHtml,
    PptToImages,
    PptToWord,
    PptToText,
    PptToHtml,
    MergePdf,
    SplitPdf,
    ExtractPages,
}

public sealed class OperationInfo
{
    public OperationType Type { get; init; }
    public string DisplayName { get; init; } = "";
    public string[] Extensions { get; init; } = Array.Empty<string>();
    public string Hint { get; init; } = "";
    public bool ShowPageRange { get; init; }
    public bool ShowDpi { get; init; }
    public bool ShowImageFormat { get; init; }
    public bool ShowSplitSize { get; init; }
    public bool ShowMergeName { get; init; }
    /// <summary>多个输入文件合并生成一个输出（图片转 PDF、合并 PDF）。</summary>
    public bool CombineInputs { get; init; }
}

public static class OperationCatalog
{
    private static readonly string[] Pdf = { ".pdf" };
    private static readonly string[] Images = { ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp" };

    public static readonly IReadOnlyList<OperationInfo> All = new List<OperationInfo>
    {
        new()
        {
            Type = OperationType.ImagesToPdf,
            DisplayName = "图片 → PDF",
            Extensions = Images,
            Hint = "支持 PNG/JPG/BMP/GIF/TIFF/WEBP；多张图片按列表顺序合并为一个 PDF。",
            CombineInputs = true,
        },
        new()
        {
            Type = OperationType.WordToPdf,
            DisplayName = "Word → PDF",
            Extensions = new[] { ".docx", ".doc" },
            Hint = "支持 .docx（保留标题、段落、粗体/斜体、表格、列表的基础排版）；.doc 旧格式请先另存为 .docx。",
        },
        new()
        {
            Type = OperationType.TextToPdf,
            DisplayName = "文本 / Markdown → PDF",
            Extensions = new[] { ".txt", ".md", ".markdown" },
            Hint = "支持 .txt 和 Markdown 基础语法（标题、列表、引用、代码块、分隔线）。",
        },
        new()
        {
            Type = OperationType.HtmlToPdf,
            DisplayName = "HTML → PDF",
            Extensions = new[] { ".html", ".htm" },
            Hint = "优先调用本机 Edge 浏览器无头打印；未找到 Edge 时回退为纯文本排版。",
        },
        new()
        {
            Type = OperationType.PptToPdf,
            DisplayName = "PPT → PDF",
            Extensions = new[] { ".pptx", ".ppt" },
            Hint = "支持 .pptx：内置渲染文字、图片、表格、常见形状与背景；.ppt 旧格式请先另存为 .pptx。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PdfToImages,
            DisplayName = "PDF → 图片",
            Extensions = Pdf,
            Hint = "按指定页码与 DPI 渲染为 PNG 或 JPG 图片，每页一张。",
            ShowPageRange = true,
            ShowDpi = true,
            ShowImageFormat = true,
        },
        new()
        {
            Type = OperationType.PdfToWord,
            DisplayName = "PDF → Word",
            Extensions = Pdf,
            Hint = "提取文字并重建段落、标题与基础样式；无文字层的页面以整页图片插入（不做 OCR）。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PdfToText,
            DisplayName = "PDF → 文本",
            Extensions = Pdf,
            Hint = "提取文字层为 UTF-8 文本；扫描版 PDF 没有文字层，无法提取。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PdfToExcel,
            DisplayName = "PDF → Excel",
            Extensions = Pdf,
            Hint = "按文字行输出到表格，并根据横向间隙拆分列，适合清单与简单表格。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PdfToPpt,
            DisplayName = "PDF → PPT",
            Extensions = Pdf,
            Hint = "每页渲染为一张整页幻灯片图片。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PdfToHtml,
            DisplayName = "PDF → HTML",
            Extensions = Pdf,
            Hint = "按页输出文字版 HTML 文件。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PptToImages,
            DisplayName = "PPT → 图片",
            Extensions = new[] { ".pptx", ".ppt" },
            Hint = "按页码范围与 DPI 将每张幻灯片渲染为 PNG 或 JPG 图片（支持 .pptx）。",
            ShowPageRange = true,
            ShowDpi = true,
            ShowImageFormat = true,
        },
        new()
        {
            Type = OperationType.PptToWord,
            DisplayName = "PPT → Word",
            Extensions = new[] { ".pptx", ".ppt" },
            Hint = "提取每页幻灯片文字与表格生成 .docx；无文字内容的幻灯片以图片插入（支持 .pptx）。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PptToText,
            DisplayName = "PPT → 文本",
            Extensions = new[] { ".pptx", ".ppt" },
            Hint = "提取幻灯片文字、表格与备注为 UTF-8 文本（支持 .pptx）。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.PptToHtml,
            DisplayName = "PPT → HTML",
            Extensions = new[] { ".pptx", ".ppt" },
            Hint = "把每页幻灯片渲染为图片并嵌入单个 HTML 文件，便于浏览与分享（支持 .pptx）。",
            ShowPageRange = true,
        },
        new()
        {
            Type = OperationType.MergePdf,
            DisplayName = "合并 PDF",
            Extensions = Pdf,
            Hint = "按列表顺序把多个 PDF 合并为一个文件（至少 2 个）。",
            ShowMergeName = true,
            CombineInputs = true,
        },
        new()
        {
            Type = OperationType.SplitPdf,
            DisplayName = "拆分 PDF",
            Extensions = Pdf,
            Hint = "按每 N 页拆分为多个 PDF；N=1 时每页单独成文件。",
            ShowSplitSize = true,
        },
        new()
        {
            Type = OperationType.ExtractPages,
            DisplayName = "提取页面",
            Extensions = Pdf,
            Hint = "按页码范围提取页面生成新 PDF，例如 1-3,5。",
            ShowPageRange = true,
        },
    };

    public static OperationInfo Get(OperationType type) => All.First(o => o.Type == type);
}

public sealed class ConversionOptions
{
    public string OutputDirectory { get; set; } = "";
    public string PageRange { get; set; } = "";
    public int Dpi { get; set; } = 150;
    public bool OutputJpeg { get; set; }
    public int SplitEveryN { get; set; } = 1;
    public string MergedFileName { get; set; } = "合并结果.pdf";
}

public sealed class FileOutcome
{
    public string InputFile { get; init; } = "";
    public bool Success { get; set; }
    public string? Error { get; set; }
    public List<string> OutputFiles { get; } = new();
    public List<string> Warnings { get; } = new();
}

public sealed class BatchResult
{
    public List<FileOutcome> Outcomes { get; } = new();
    public bool Canceled { get; set; }
    public int SuccessCount => Outcomes.Count(o => o.Success);
    public int FailureCount => Outcomes.Count(o => !o.Success);
    public List<string> AllOutputFiles => Outcomes.SelectMany(o => o.OutputFiles).ToList();
}

public sealed record ConversionProgress(string LogMessage, int OverallPercent);

public readonly record struct RgbColor(byte R, byte G, byte B)
{
    public static readonly RgbColor Black = new(0, 0, 0);
}

public enum PdfLineAlign
{
    Left,
    Center,
    Right,
}

public sealed class TextWord
{
    public string Text { get; set; } = "";
    public double Left { get; set; }
    public double Right { get; set; }
    public double Bottom { get; set; }
    public double Top { get; set; }
    public double FontSize { get; set; }
    public bool IsBold { get; set; }
    public RgbColor Color { get; set; } = RgbColor.Black;
}

public sealed class TextLine
{
    public string Text { get; set; } = "";
    public double Left { get; set; }
    public double Right { get; set; }
    public double Bottom { get; set; }
    public double Top { get; set; }
    public double CenterY { get; set; }
    public double FontSize { get; set; }
    public bool IsBold { get; set; }
    public RgbColor Color { get; set; } = RgbColor.Black;
    public PdfLineAlign Align { get; set; } = PdfLineAlign.Left;
    public List<TextWord> Words { get; } = new();
}

public sealed class TextPage
{
    public int PageNumber { get; init; }
    public double Width { get; init; }
    public double Height { get; init; }
    public List<TextLine> Lines { get; } = new();
    public bool HasText => Lines.Count > 0;
}

public static class PageRangeParser
{
    /// <summary>解析 "1-3,5" 形式的页码范围，返回 1 起始的页码列表；留空表示全部页面。</summary>
    public static IReadOnlyList<int> Parse(string? spec, int pageCount)
    {
        if (pageCount < 1)
            throw new ArgumentException("PDF 文件中没有可处理的页面。");

        if (string.IsNullOrWhiteSpace(spec))
            return Enumerable.Range(1, pageCount).ToList();

        string normalized = spec
            .Replace('，', ',')
            .Replace('；', ',')
            .Replace(';', ',')
            .Replace('～', '-')
            .Replace('~', '-')
            .Replace('—', '-')
            .Replace('–', '-');

        var result = new List<int>();
        var seen = new HashSet<int>();

        foreach (string rawToken in normalized.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            string token = rawToken.Replace("页", "").Trim();
            if (token.Length == 0)
                continue;

            int dash = token.IndexOf('-');
            if (dash < 0)
            {
                int page = ParsePageNumber(token, spec, pageCount);
                AddIfNew(page);
            }
            else
            {
                string left = token[..dash].Trim();
                string right = token[(dash + 1)..].Trim();
                if (right.StartsWith('-'))
                {
                    right = right[1..].Trim();
                    left = "-" + left;
                    throw FormatError(spec, pageCount);
                }
                int start = ParsePageNumber(left, spec, pageCount);
                int end = ParsePageNumber(right, spec, pageCount);
                if (start > end)
                    throw FormatError(spec, pageCount);
                for (int p = start; p <= end; p++)
                    AddIfNew(p);
            }
        }

        if (result.Count == 0)
            throw FormatError(spec, pageCount);
        return result;

        void AddIfNew(int page)
        {
            if (seen.Add(page))
                result.Add(page);
        }
    }

    private static int ParsePageNumber(string text, string original, int pageCount)
    {
        if (!int.TryParse(text, out int page) || page < 1 || page > pageCount)
            throw FormatError(original, pageCount);
        return page;
    }

    private static ArgumentException FormatError(string? spec, int pageCount) =>
        new($"页码范围格式无效：「{spec}」。请使用类似 1-3,5 的写法，页码范围 1-{pageCount}。");
}

public static class OutputPathHelper
{
    /// <summary>如目标文件已存在，则自动追加 " (1)"、" (2)" 等，避免覆盖已有文件。</summary>
    public static string GetUniquePath(string directory, string fileName)
    {
        fileName = SafeFileName(fileName);
        string path = Path.Combine(directory, fileName);
        if (!File.Exists(path))
            return path;

        string name = Path.GetFileNameWithoutExtension(fileName);
        string ext = Path.GetExtension(fileName);
        for (int i = 1; i < 100000; i++)
        {
            string candidate = Path.Combine(directory, $"{name} ({i}){ext}");
            if (!File.Exists(candidate))
                return candidate;
        }
        throw new IOException($"无法为输出文件生成唯一名称：{fileName}");
    }

    public static string SafeFileName(string fileName)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
            fileName = fileName.Replace(c, '_');
        return fileName.Trim();
    }

    public static string EnsureExtension(string fileName, string extension)
    {
        if (!extension.StartsWith('.'))
            extension = "." + extension;
        return fileName.EndsWith(extension, StringComparison.OrdinalIgnoreCase) ? fileName : fileName + extension;
    }
}

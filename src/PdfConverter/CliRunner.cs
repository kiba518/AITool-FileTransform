using System.Runtime.InteropServices;
using System.Text;
using PdfConverter.Models;
using PdfConverter.Services;

namespace PdfConverter;

internal static class CliRunner
{
    [DllImport("kernel32.dll")]
    private static extern bool AttachConsole(int dwProcessId);

    public static int Run(string[] args)
    {
        TryAttachConsole();
        try
        {
            return RunCore(args);
        }
        catch (Exception ex)
        {
            Console.WriteLine("错误：" + ex.Message);
            return 1;
        }
    }

    private static void TryAttachConsole()
    {
        try
        {
            AttachConsole(-1);
            var stdout = Console.OpenStandardOutput();
            if (stdout != Stream.Null)
            {
                Console.SetOut(new StreamWriter(stdout, new UTF8Encoding(false)) { AutoFlush = true });
            }
        }
        catch
        {
            // 无控制台时忽略
        }
    }

    private static int RunCore(string[] args)
    {
        if (args.Length < 2)
        {
            PrintUsage();
            return 2;
        }

        if (!Enum.TryParse<OperationType>(args[1], ignoreCase: true, out OperationType operation))
        {
            Console.WriteLine($"未知操作：{args[1]}");
            PrintUsage();
            return 2;
        }

        var options = new ConversionOptions();
        var inputs = new List<string>();
        bool outSet = false;

        for (int i = 2; i < args.Length; i++)
        {
            string arg = args[i];
            switch (arg.ToLowerInvariant())
            {
                case "--out":
                    if (++i >= args.Length) { Console.WriteLine("--out 缺少参数"); return 2; }
                    options.OutputDirectory = args[i];
                    outSet = true;
                    break;
                case "--range":
                    if (++i >= args.Length) { Console.WriteLine("--range 缺少参数"); return 2; }
                    options.PageRange = args[i];
                    break;
                case "--dpi":
                    if (++i >= args.Length || !int.TryParse(args[i], out int dpi)) { Console.WriteLine("--dpi 参数无效"); return 2; }
                    options.Dpi = dpi;
                    break;
                case "--jpg":
                    options.OutputJpeg = true;
                    break;
                case "--split":
                    if (++i >= args.Length || !int.TryParse(args[i], out int n) || n < 1) { Console.WriteLine("--split 参数无效"); return 2; }
                    options.SplitEveryN = n;
                    break;
                case "--name":
                    if (++i >= args.Length) { Console.WriteLine("--name 缺少参数"); return 2; }
                    options.MergedFileName = args[i];
                    break;
                default:
                    inputs.Add(arg);
                    break;
            }
        }

        if (!outSet || inputs.Count == 0)
        {
            Console.WriteLine("缺少 --out 或输入文件。");
            PrintUsage();
            return 2;
        }

        var progress = new SyncProgress(p =>
        {
            if (!string.IsNullOrEmpty(p.LogMessage))
                Console.WriteLine(p.LogMessage);
        });
        BatchResult result = ConversionDispatcher.Run(operation, inputs, options, progress, CancellationToken.None);
        Console.WriteLine($"完成：成功 {result.SuccessCount} 个，失败 {result.FailureCount} 个。");
        return result.FailureCount == 0 && !result.Canceled ? 0 : 1;
    }

    private static void PrintUsage()
    {
        Console.WriteLine("命令行用法：");
        Console.WriteLine("  PdfConverter.exe --cli <操作名> <输入文件...> --out <输出目录> [选项]");
        Console.WriteLine();
        Console.WriteLine("操作名：ImagesToPdf, WordToPdf, TextToPdf, HtmlToPdf, PptToPdf, PdfToImages, PdfToWord,");
        Console.WriteLine("        PdfToText, PdfToExcel, PdfToPpt, PdfToHtml, PptToImages, PptToWord, PptToText,");
        Console.WriteLine("        PptToHtml, MergePdf, SplitPdf, ExtractPages");
        Console.WriteLine("选项：--range 1-3,5   --dpi 150   --jpg   --split 2   --name 合并结果.pdf");
    }

    private sealed class SyncProgress : IProgress<ConversionProgress>
    {
        private readonly Action<ConversionProgress> _handler;
        public SyncProgress(Action<ConversionProgress> handler) => _handler = handler;
        public void Report(ConversionProgress value) => _handler(value);
    }
}

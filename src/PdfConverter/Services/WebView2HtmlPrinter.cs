using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace PdfConverter.Services;

/// <summary>使用本机 WebView2 运行时渲染 HTML 并打印为 PDF（保留颜色、布局、表格、图片等完整样式）。</summary>
internal static class WebView2HtmlPrinter
{
    public static bool TryConvert(string htmlPath, string outputPath, int timeoutMs, CancellationToken ct, out string? error)
    {
        string? capturedError = null;
        bool ok = false;
        using var done = new ManualResetEventSlim(false);

        var thread = new Thread(() =>
        {
            try
            {
                ok = ConvertOnStaThread(htmlPath, outputPath, timeoutMs, ct);
                if (!ok)
                    capturedError = "WebView2 未生成 PDF";
            }
            catch (Exception ex)
            {
                capturedError = ex.Message;
            }
            finally
            {
                done.Set();
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.IsBackground = true;
        thread.Start();

        long deadline = Environment.TickCount64 + timeoutMs + 8000;
        while (!done.Wait(100))
        {
            if (ct.IsCancellationRequested)
            {
                error = "已取消";
                return false;
            }
            if (Environment.TickCount64 > deadline)
            {
                error = "WebView2 打印超时";
                return false;
            }
        }

        error = capturedError;
        return ok;
    }

    private static bool ConvertOnStaThread(string htmlPath, string outputPath, int timeoutMs, CancellationToken ct)
    {
        string userDataFolder = Path.Combine(Path.GetTempPath(), "PdfConvWV2_" + Guid.NewGuid().ToString("N"));
        string outFull = Path.GetFullPath(outputPath);
        try
        {
            if (File.Exists(outFull))
                File.Delete(outFull);
        }
        catch
        {
            // 交由后续打印失败处理
        }

        bool success = false;
        Exception? failure = null;

        using var form = new Form
        {
            ShowInTaskbar = false,
            FormBorderStyle = FormBorderStyle.None,
            StartPosition = FormStartPosition.Manual,
            Location = new Point(-32000, -32000),
            Size = new Size(1280, 900),
            Text = "PdfConverter WebView2",
        };
        var webView = new WebView2 { Dock = DockStyle.Fill };
        form.Controls.Add(webView);

        form.Shown += async (_, _) =>
        {
            try
            {
                CoreWebView2Environment env = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                await webView.EnsureCoreWebView2Async(env);
                CoreWebView2 core = webView.CoreWebView2 ?? throw new InvalidOperationException("WebView2 初始化失败");
                core.Settings.AreDefaultContextMenusEnabled = false;
                core.Settings.AreDevToolsEnabled = false;
                core.Settings.IsStatusBarEnabled = false;

                var navigation = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                core.NavigationCompleted += (_, e) => navigation.TrySetResult(e.IsSuccess);
                core.Navigate(new Uri(Path.GetFullPath(htmlPath)).AbsoluteUri);

                Task completed = await Task.WhenAny(navigation.Task, Task.Delay(timeoutMs, ct));
                if (completed != navigation.Task)
                    throw new TimeoutException("页面加载超时");
                if (!await navigation.Task)
                    throw new InvalidOperationException("页面加载失败");

                // 给字体加载与布局一点时间
                await Task.Delay(350, ct);
                bool printed = await core.PrintToPdfAsync(outFull, null);
                if (!printed || !File.Exists(outFull) || new FileInfo(outFull).Length == 0)
                    throw new InvalidOperationException("WebView2 打印未生成有效文件");
                success = true;
            }
            catch (OperationCanceledException)
            {
                failure = new OperationCanceledException(ct);
            }
            catch (Exception ex)
            {
                failure = ex;
            }
            finally
            {
                form.Close();
            }
        };

        try
        {
            Application.Run(form);
        }
        catch (Exception ex)
        {
            failure ??= ex;
        }

        try
        {
            if (Directory.Exists(userDataFolder))
                Directory.Delete(userDataFolder, recursive: true);
        }
        catch
        {
            // 忽略临时目录清理失败
        }

        if (failure is OperationCanceledException)
            throw new OperationCanceledException(ct);
        if (failure is not null)
            throw new InvalidOperationException(failure.Message, failure);
        return success;
    }
}

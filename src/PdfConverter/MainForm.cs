using PdfConverter.Models;
using PdfConverter.Services;

namespace PdfConverter;

public sealed class MainForm : Form
{
    private readonly ListBox _navList = new();
    private readonly ListBox _fileList = new() { SelectionMode = SelectionMode.MultiExtended, HorizontalScrollbar = true };
    private readonly Label _fileHintLabel = new() { AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(3, 0, 3, 4) };
    private readonly Label _opHintLabel = new() { AutoSize = true, ForeColor = Color.FromArgb(60, 60, 60), Margin = new Padding(3, 0, 3, 6) };

    private readonly FlowLayoutPanel _optionsFlow = new()
    {
        Dock = DockStyle.Fill,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        WrapContents = true,
        Margin = new Padding(0),
    };
    private readonly Label _lblPageRange = new() { Text = "页码范围：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 3) };
    private readonly TextBox _txtPageRange = new() { Width = 150, PlaceholderText = "如 1-3,5，留空为全部", Margin = new Padding(3, 3, 14, 3) };
    private readonly Label _lblDpi = new() { Text = "DPI：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 3) };
    private readonly ComboBox _cmbDpi = new() { Width = 76, DropDownStyle = ComboBoxStyle.DropDown, Margin = new Padding(3, 3, 14, 3) };
    private readonly Label _lblFormat = new() { Text = "图片格式：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 3) };
    private readonly ComboBox _cmbFormat = new() { Width = 96, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(3, 3, 14, 3) };
    private readonly Label _lblSplit = new() { Text = "每 N 页拆分：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 3) };
    private readonly NumericUpDown _numSplit = new() { Minimum = 1, Maximum = 10000, Value = 1, Width = 72, Margin = new Padding(3, 3, 14, 3) };
    private readonly Label _lblMergeName = new() { Text = "输出文件名：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 3) };
    private readonly TextBox _txtMergeName = new() { Width = 170, Text = "合并结果.pdf", Margin = new Padding(3, 3, 14, 3) };

    private readonly TextBox _txtOutputDir = new() { Dock = DockStyle.Fill };
    private readonly Button _btnBrowseOutput = new() { Text = "浏览…", AutoSize = true, MinimumSize = new Size(76, 28) };
    private readonly Button _btnOpenOutput = new() { Text = "打开输出目录", AutoSize = true, MinimumSize = new Size(100, 28), Enabled = false };
    private readonly Button _btnAddFiles = new() { Text = "添加文件", MinimumSize = new Size(100, 30) };
    private readonly Button _btnRemoveFiles = new() { Text = "移除选中", MinimumSize = new Size(100, 30) };
    private readonly Button _btnClearFiles = new() { Text = "清空列表", MinimumSize = new Size(100, 30) };
    private readonly Button _btnConvert = new() { Text = "开始转换", MinimumSize = new Size(120, 36), BackColor = Color.FromArgb(0, 120, 212), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
    private readonly Button _btnCancel = new() { Text = "取消", MinimumSize = new Size(80, 36), Enabled = false };
    private readonly ProgressBar _progressBar = new() { Minimum = 0, Maximum = 100, Value = 0, Width = 240, Height = 22, Anchor = AnchorStyles.Left | AnchorStyles.Right };
    private readonly Label _lblStatus = new() { Text = "就绪", AutoSize = true, ForeColor = Color.DimGray, Anchor = AnchorStyles.Left, Margin = new Padding(10, 7, 3, 3) };
    private readonly TextBox _txtLog = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, BackColor = Color.White };

    private OperationInfo? _currentInfo;
    private CancellationTokenSource? _convertCts;
    private string? _lastOutputDir;
    private bool _busy;

    public MainForm()
    {
        BuildUi();
        AttachEvents();
        _navList.SelectedIndex = 0;
    }

    private void BuildUi()
    {
        Text = "PDF 转换工具";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(980, 660);
        Size = new Size(1100, 780);
        Font = new Font("Microsoft YaHei UI", 9F);
        AllowDrop = true;

        _cmbDpi.Items.AddRange(new object[] { "72", "96", "150", "200", "300", "600" });
        _cmbDpi.Text = "150";
        _cmbFormat.Items.AddRange(new object[] { "PNG 图片", "JPG 图片" });
        _cmbFormat.SelectedIndex = 0;

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(8),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);

        // 左侧功能导航
        var navPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = new Padding(0, 0, 8, 0) };
        navPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        navPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        navPanel.Controls.Add(new Label { Text = "功能列表", AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = new Padding(3, 3, 3, 6) }, 0, 0);
        _navList.Dock = DockStyle.Fill;
        _navList.IntegralHeight = false;
        foreach (OperationInfo op in OperationCatalog.All)
            _navList.Items.Add(op.DisplayName);
        navPanel.Controls.Add(_navList, 0, 1);
        root.Controls.Add(navPanel, 0, 0);

        // 右侧主体
        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Margin = new Padding(0) };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 34));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 66));
        root.Controls.Add(right, 1, 0);

        // 输入文件区
        var filesGroup = new GroupBox { Text = "输入文件（可直接拖拽文件到窗口）", Dock = DockStyle.Fill, Padding = new Padding(8, 4, 8, 6) };
        var filesLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2 };
        filesLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        filesLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        filesLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        filesLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        filesLayout.Controls.Add(_fileHintLabel, 0, 0);
        filesLayout.SetColumnSpan(_fileHintLabel, 2);
        _fileList.Dock = DockStyle.Fill;
        _fileList.IntegralHeight = false;
        filesLayout.Controls.Add(_fileList, 0, 1);

        var fileButtons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            AutoSize = true,
            WrapContents = false,
            Margin = new Padding(8, 0, 0, 0),
        };
        fileButtons.Controls.Add(_btnAddFiles);
        fileButtons.Controls.Add(_btnRemoveFiles);
        fileButtons.Controls.Add(_btnClearFiles);
        filesLayout.Controls.Add(fileButtons, 1, 1);
        filesGroup.Controls.Add(filesLayout);
        right.Controls.Add(filesGroup, 0, 0);

        // 选项区
        var optionsGroup = new GroupBox { Text = "选项", Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(8, 4, 8, 6), Margin = new Padding(0, 6, 0, 0) };
        var optionsLayout = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, RowCount = 2, Margin = new Padding(0) };
        optionsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        optionsLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        optionsLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        optionsLayout.Controls.Add(_opHintLabel, 0, 0);

        _optionsFlow.Controls.Add(_lblPageRange);
        _optionsFlow.Controls.Add(_txtPageRange);
        _optionsFlow.Controls.Add(_lblDpi);
        _optionsFlow.Controls.Add(_cmbDpi);
        _optionsFlow.Controls.Add(_lblFormat);
        _optionsFlow.Controls.Add(_cmbFormat);
        _optionsFlow.Controls.Add(_lblSplit);
        _optionsFlow.Controls.Add(_numSplit);
        _optionsFlow.Controls.Add(_lblMergeName);
        _optionsFlow.Controls.Add(_txtMergeName);
        optionsLayout.Controls.Add(_optionsFlow, 0, 1);
        optionsGroup.Controls.Add(optionsLayout);
        right.Controls.Add(optionsGroup, 0, 1);

        // 输出目录区
        var outputGroup = new GroupBox { Text = "输出", Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(8, 4, 8, 6), Margin = new Padding(0, 6, 0, 0) };
        var outputLayout = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 4, RowCount = 1, Margin = new Padding(0) };
        outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        outputLayout.Controls.Add(new Label { Text = "输出目录：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 3, 3) }, 0, 0);
        outputLayout.Controls.Add(_txtOutputDir, 1, 0);
        outputLayout.Controls.Add(_btnBrowseOutput, 2, 0);
        outputLayout.Controls.Add(_btnOpenOutput, 3, 0);
        outputGroup.Controls.Add(outputLayout);
        right.Controls.Add(outputGroup, 0, 2);

        // 操作与进度区
        var actionPanel = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 4, RowCount = 1, Margin = new Padding(0, 8, 0, 0) };
        actionPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        actionPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        actionPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        actionPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        actionPanel.Controls.Add(_btnConvert, 0, 0);
        actionPanel.Controls.Add(_btnCancel, 1, 0);
        actionPanel.Controls.Add(_progressBar, 2, 0);
        actionPanel.Controls.Add(_lblStatus, 3, 0);
        _btnCancel.Margin = new Padding(8, 0, 10, 0);
        _progressBar.Margin = new Padding(0, 7, 6, 7);
        right.Controls.Add(actionPanel, 0, 3);

        // 日志区
        var logGroup = new GroupBox { Text = "日志", Dock = DockStyle.Fill, Padding = new Padding(8, 4, 8, 6), Margin = new Padding(0, 8, 0, 0) };
        logGroup.Controls.Add(_txtLog);
        right.Controls.Add(logGroup, 0, 4);

        _txtOutputDir.Text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "PDF转换输出");
    }

    private void AttachEvents()
    {
        _navList.SelectedIndexChanged += (_, _) => OnOperationChanged();
        _btnAddFiles.Click += (_, _) => AddFilesWithDialog();
        _btnRemoveFiles.Click += (_, _) => RemoveSelectedFiles();
        _btnClearFiles.Click += (_, _) => { if (!_busy) _fileList.Items.Clear(); };
        _btnBrowseOutput.Click += (_, _) => BrowseOutputDirectory();
        _btnOpenOutput.Click += (_, _) => OpenOutputDirectory();
        _btnConvert.Click += async (_, _) => await StartConversionAsync();
        _btnCancel.Click += (_, _) => CancelConversion();

        DragEnter += OnDragEnter;
        DragDrop += OnDragDrop;

        FormClosing += (_, e) =>
        {
            if (_busy && _convertCts is not null)
            {
                var answer = MessageBox.Show(this, "正在转换中，确定要退出吗？", "确认退出", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
                _convertCts.Cancel();
            }
        };
    }

    private void OnOperationChanged()
    {
        int index = _navList.SelectedIndex;
        if (index < 0 || index >= OperationCatalog.All.Count)
            return;
        if (_busy)
        {
            // 转换中不允许切换功能
            _navList.SelectedIndex = OperationCatalog.All.ToList().FindIndex(o => o.Type == _currentInfo?.Type);
            return;
        }

        OperationInfo info = OperationCatalog.All[index];
        if (_currentInfo is not null && _currentInfo.Type != info.Type)
            _fileList.Items.Clear();
        _currentInfo = info;

        _opHintLabel.Text = info.Hint;
        _fileHintLabel.Text = "支持格式：" + string.Join("、", info.Extensions);

        bool pageRange = info.ShowPageRange;
        bool dpi = info.ShowDpi;
        bool format = info.ShowImageFormat;
        bool split = info.ShowSplitSize;
        bool merge = info.ShowMergeName;

        _lblPageRange.Visible = _txtPageRange.Visible = pageRange;
        _lblDpi.Visible = _cmbDpi.Visible = dpi;
        _lblFormat.Visible = _cmbFormat.Visible = format;
        _lblSplit.Visible = _numSplit.Visible = split;
        _lblMergeName.Visible = _txtMergeName.Visible = merge;

        _lblStatus.Text = "就绪";
        _progressBar.Value = 0;
    }

    private void AddFilesWithDialog()
    {
        if (_busy || _currentInfo is null)
            return;
        using var dialog = new OpenFileDialog
        {
            Multiselect = true,
            Title = "选择文件 - " + _currentInfo.DisplayName,
            Filter = BuildDialogFilter(_currentInfo),
        };
        if (dialog.ShowDialog(this) == DialogResult.OK)
            AddFiles(dialog.FileNames);
    }

    private static string BuildDialogFilter(OperationInfo info)
    {
        string patterns = string.Join(";", info.Extensions.Select(e => "*" + e));
        return $"支持的文件 ({patterns})|{patterns}|所有文件 (*.*)|*.*";
    }

    private void AddFiles(IEnumerable<string> paths)
    {
        if (_currentInfo is null)
            return;
        int added = 0;
        foreach (string path in paths)
        {
            if (string.IsNullOrWhiteSpace(path))
                continue;
            string fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath))
                continue;
            string ext = Path.GetExtension(fullPath).ToLowerInvariant();
            if (!_currentInfo.Extensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
            {
                AppendLog($"已忽略不支持的文件：{Path.GetFileName(fullPath)}（支持 {string.Join("/", _currentInfo.Extensions)}）");
                continue;
            }
            bool exists = _fileList.Items.Cast<string>().Any(p => string.Equals(p, fullPath, StringComparison.OrdinalIgnoreCase));
            if (exists)
                continue;
            _fileList.Items.Add(fullPath);
            added++;
        }
        if (added > 0)
            AppendLog($"已添加 {added} 个文件，共 {_fileList.Items.Count} 个。");
    }

    private void RemoveSelectedFiles()
    {
        if (_busy)
            return;
        var indices = _fileList.SelectedIndices.Cast<int>().OrderByDescending(i => i).ToList();
        foreach (int index in indices)
            _fileList.Items.RemoveAt(index);
    }

    private void BrowseOutputDirectory()
    {
        if (_busy)
            return;
        using var dialog = new FolderBrowserDialog
        {
            Description = "选择输出目录",
            UseDescriptionForTitle = true,
            SelectedPath = Directory.Exists(_txtOutputDir.Text) ? _txtOutputDir.Text : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
        };
        if (dialog.ShowDialog(this) == DialogResult.OK)
            _txtOutputDir.Text = dialog.SelectedPath;
    }

    private void OpenOutputDirectory()
    {
        string? dir = _lastOutputDir;
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
        {
            if (Directory.Exists(_txtOutputDir.Text))
                dir = _txtOutputDir.Text;
        }
        if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
        {
            MessageBox.Show(this, "输出目录还不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        try
        {
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", dir) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "无法打开目录：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void OnDragEnter(object? sender, DragEventArgs e)
    {
        if (!_busy && e.Data?.GetDataPresent(DataFormats.FileDrop) == true)
            e.Effect = DragDropEffects.Copy;
    }

    private void OnDragDrop(object? sender, DragEventArgs e)
    {
        if (_busy)
            return;
        if (e.Data?.GetData(DataFormats.FileDrop) is string[] files)
            AddFiles(files);
    }

    private ConversionOptions BuildOptions()
    {
        if (!int.TryParse(_cmbDpi.Text.Trim(), out int dpi) || dpi < 36 || dpi > 1200)
            throw new ArgumentException("DPI 请输入 36 到 1200 之间的整数（推荐 150 或 200）。");

        return new ConversionOptions
        {
            OutputDirectory = _txtOutputDir.Text.Trim(),
            PageRange = _txtPageRange.Text.Trim(),
            Dpi = dpi,
            OutputJpeg = _cmbFormat.SelectedIndex == 1,
            SplitEveryN = (int)_numSplit.Value,
            MergedFileName = _txtMergeName.Text.Trim(),
        };
    }

    private async Task StartConversionAsync()
    {
        if (_busy || _currentInfo is null)
            return;

        if (_fileList.Items.Count == 0)
        {
            MessageBox.Show(this, "请先添加要转换的文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        ConversionOptions options;
        try
        {
            options = BuildOptions();
            if (string.IsNullOrWhiteSpace(options.OutputDirectory))
                throw new ArgumentException("请先选择输出目录。");
            if (_currentInfo.Type == OperationType.MergePdf && _fileList.Items.Count < 2)
                throw new ArgumentException("合并 PDF 至少需要 2 个文件。");
        }
        catch (ArgumentException ex)
        {
            MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        OperationType operation = _currentInfo.Type;
        List<string> files = _fileList.Items.Cast<string>().ToList();
        _convertCts = new CancellationTokenSource();
        _lastOutputDir = options.OutputDirectory;
        SetBusy(true);
        _progressBar.Value = 0;
        _lblStatus.Text = "正在转换…";
        AppendLog($"—— 开始：{_currentInfo.DisplayName}（{files.Count} 个文件）——");
        AppendLog("输出目录：" + options.OutputDirectory);

        var progress = new Progress<ConversionProgress>(OnProgress);
        try
        {
            BatchResult batch = await Task.Run(() =>
                ConversionDispatcher.Run(operation, files, options, progress, _convertCts.Token));

            if (batch.Canceled)
            {
                AppendLog("—— 已取消，部分文件未处理 ——");
                _lblStatus.Text = "已取消";
            }
            else
            {
                _progressBar.Value = 100;
                _lblStatus.Text = $"完成：成功 {batch.SuccessCount}，失败 {batch.FailureCount}";
                AppendLog($"—— 结束：成功 {batch.SuccessCount} 个，失败 {batch.FailureCount} 个 ——");
            }

            var failures = batch.Outcomes
                .Where(o => !o.Success && o.Error is not null && o.Error != "未处理（已取消）")
                .ToList();
            if (failures.Count > 0)
            {
                string detail = string.Join("\n", failures.Take(6).Select(o =>
                {
                    string name = o.InputFile.Contains(';') ? "多个文件" : Path.GetFileName(o.InputFile);
                    return $"{name}：{o.Error}";
                }));
                if (failures.Count > 6)
                    detail += $"\n… 其余 {failures.Count - 6} 个见日志";
                MessageBox.Show(this, $"有 {failures.Count} 个文件处理失败：\n\n{detail}", "转换完成（有失败）", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else if (!batch.Canceled && batch.SuccessCount > 0)
            {
                MessageBox.Show(this, $"转换完成，成功处理 {batch.SuccessCount} 个文件。\n\n输出目录：{options.OutputDirectory}", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            AppendLog("错误：" + ex.Message);
            _lblStatus.Text = "出错";
            MessageBox.Show(this, ex.Message, "转换失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _convertCts?.Dispose();
            _convertCts = null;
            SetBusy(false);
            _btnOpenOutput.Enabled = Directory.Exists(_lastOutputDir);
        }
    }

    private void OnProgress(ConversionProgress progress)
    {
        _progressBar.Value = Math.Clamp(progress.OverallPercent, 0, 100);
        if (!string.IsNullOrEmpty(progress.LogMessage))
        {
            AppendLog(progress.LogMessage);
            _lblStatus.Text = $"进度 {_progressBar.Value}%";
        }
    }

    private void CancelConversion()
    {
        if (_convertCts is null || !_busy)
            return;
        _btnCancel.Enabled = false;
        _lblStatus.Text = "正在取消…";
        AppendLog("正在取消…");
        _convertCts.Cancel();
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        _navList.Enabled = !busy;
        _fileList.Enabled = !busy;
        _btnAddFiles.Enabled = !busy;
        _btnRemoveFiles.Enabled = !busy;
        _btnClearFiles.Enabled = !busy;
        _btnBrowseOutput.Enabled = !busy;
        _txtOutputDir.Enabled = !busy;
        _txtPageRange.Enabled = !busy;
        _cmbDpi.Enabled = !busy;
        _cmbFormat.Enabled = !busy;
        _numSplit.Enabled = !busy;
        _txtMergeName.Enabled = !busy;
        _btnConvert.Enabled = !busy;
        _btnCancel.Enabled = busy;
        UseWaitCursor = busy;
    }

    private void AppendLog(string message)
    {
        _txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
    }
}

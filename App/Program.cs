using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace DocxProperties;

internal static class Program
{
    /// <summary>Starts the WinForms app and queues supported files dropped onto the executable.</summary>
    [STAThread]
    private static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm(args));
    }
}

/// <summary>Batch selection, local processing, and verification feedback.</summary>
internal sealed class MainForm : Form
{
    internal static readonly Color Canvas = Color.FromArgb(242, 246, 249);
    internal static readonly Color Ink = Color.FromArgb(19, 32, 44);
    internal static readonly Color Secondary = Color.FromArgb(65, 85, 101);
    internal static readonly Color Primary = Color.FromArgb(0, 104, 108);
    private readonly Icon? executableIcon;
    private readonly ListView queue = new();
    private readonly TextBox outputBox = new();
    private readonly Label status = new();
    private readonly Label timeSummary = MakeLabel("");
    private readonly Button addButton = new();
    private readonly Button clearButton = new();
    private readonly Button personnelButton = new();
    private readonly Button timeButton = new();
    private readonly Button outputButton = new();
    private readonly Button openButton = new();
    private readonly Button runButton = new();
    private readonly DocxProcessor processor = new();
    private readonly PdfMetadataCleaner pdfCleaner = new();
    private PersonnelSettings personnel = PersonnelSettings.Default;
    private TimeSettings timing = TimeSettings.Default;
    private bool busy;

    public MainForm(string[] args)
    {
        Text = "DOCX / PDF 属性工具";
        executableIcon = System.Drawing.Icon.ExtractAssociatedIcon(typeof(MainForm).Assembly.Location);
        if (executableIcon is not null)
            Icon = executableIcon;
        MinimumSize = new Size(860, 520);
        ClientSize = new Size(970, 560);
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Microsoft YaHei UI", 10f);
        ForeColor = Ink;
        BackColor = Canvas;

        var page = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(26, 20, 26, 19), ColumnCount = 1, RowCount = 5 };
        page.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(page);

        page.Controls.Add(BuildHeading(), 0, 0);
        page.Controls.Add(BuildActions(), 0, 1);
        page.Controls.Add(BuildQueue(), 0, 2);
        page.Controls.Add(BuildOutput(), 0, 3);
        page.Controls.Add(BuildFooter(), 0, 4);

        AllowDrop = true;
        DragEnter += AcceptFileDrop;
        DragDrop += DropFiles;
        queue.AllowDrop = true;
        queue.DragEnter += AcceptFileDrop;
        queue.DragDrop += DropFiles;
        FormClosing += (_, e) =>
        {
            if (!busy) return;
            e.Cancel = true;
            status.Text = "正在写入文件，请等待处理结束。";
        };

        AddFiles(args);
    }

    /// <summary>Releases the extracted application icon after closing the window.</summary>
    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing)
            executableIcon?.Dispose();
    }

    /// <summary>Fits the initial window to the active display and gives wide columns room when available.</summary>
    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        PerformLayout();
        SizeColumns();
        int columnWidth = queue.Columns.Cast<ColumnHeader>().Sum(column => column.Width);
        int extraWidth = Math.Max(0, columnWidth + SystemInformation.VerticalScrollBarWidth - queue.ClientSize.Width);
        Rectangle area = Screen.FromControl(this).WorkingArea;
        int maxWidth = Math.Max(1, area.Width - 24);
        int maxHeight = Math.Max(1, area.Height - 24);
        MinimumSize = new Size(Math.Min(MinimumSize.Width, maxWidth), Math.Min(MinimumSize.Height, maxHeight));
        Size = new Size(Math.Min(Width + extraWidth, maxWidth), Math.Min(Height, maxHeight));
    }

    /// <summary>Lets each heading row take the height its text needs at the current system font size.</summary>
    private Control BuildHeading()
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 12), RowCount = 3, ColumnCount = 1,
        };
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (int i = 0; i < 3; i++)
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2, Margin = new Padding(0, 0, 0, 6),
        };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var title = MakeLabel("DOCX / PDF 属性工具");
        title.Font = new Font(Font.FontFamily, 21f, FontStyle.Bold);
        title.ForeColor = Ink;

        var help = new Button { AccessibleName = "帮助与版权" };
        StyleButton(help, "帮助", false);
        help.ForeColor = Primary;
        help.FlatAppearance.BorderColor = Primary;
        help.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        help.Margin = new Padding(10, 0, 0, 0);
        help.Click += (_, _) => ShowHelp();
        top.Controls.Add(title, 0, 0);
        top.Controls.Add(help, 1, 0);
        panel.Controls.Add(top, 0, 0);

        var summary = MakeLabel("批量编辑 DOCX 属性，清除 PDF 文档元数据。");
        timeSummary.ForeColor = Primary;
        UpdateTimeSummary();
        panel.Controls.Add(summary, 0, 1);
        panel.Controls.Add(timeSummary, 0, 2);

        // Keep room for the right-aligned button when the system font is enlarged.
        void FitHeading()
        {
            if (panel.ClientSize.Width <= 0) return;
            summary.MaximumSize = timeSummary.MaximumSize = new Size(panel.ClientSize.Width, 0);
            title.MaximumSize = new Size(Math.Max(1, panel.ClientSize.Width - help.Width - help.Margin.Horizontal), 0);
        }
        panel.SizeChanged += (_, _) => FitHeading();
        help.SizeChanged += (_, _) => FitHeading();
        return panel;
    }

    /// <summary>Opens the same help dialog from the header button or F1.</summary>
    private void ShowHelp()
    {
        using var dialog = new HelpDialog(Font, executableIcon);
        dialog.ShowDialog(this);
    }

    protected override bool ProcessCmdKey(ref Message message, Keys keyData)
    {
        if (keyData != Keys.F1)
            return base.ProcessCmdKey(ref message, keyData);

        ShowHelp();
        return true;
    }

    private Control BuildActions()
    {
        var row = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, Margin = new Padding(0, 0, 0, 9) };
        StyleButton(addButton, "添加文件", false);
        StyleButton(clearButton, "清空列表", false);
        StyleButton(personnelButton, "人员设置", false);
        StyleButton(timeButton, "时间设置", false);
        personnelButton.Click += (_, _) => ChoosePersonnel();
        timeButton.Click += (_, _) => ChooseTimes();
        addButton.Click += (_, _) => ChooseFiles();
        clearButton.Click += (_, _) =>
        {
            queue.Items.Clear();
            UpdateControls();
        };
        row.Controls.Add(addButton);
        row.Controls.Add(clearButton);
        row.Controls.Add(personnelButton);
        row.Controls.Add(timeButton);
        return row;
    }

    private Control BuildQueue()
    {
        queue.Dock = DockStyle.Fill;
        queue.Margin = Padding.Empty;
        queue.View = View.Details;
        queue.BorderStyle = BorderStyle.FixedSingle;
        queue.FullRowSelect = true;
        queue.ShowItemToolTips = true;
        queue.HideSelection = false;
        queue.AccessibleName = "待处理及已处理文件";
        foreach (var title in new[] { "文件", "状态", "创建时间", "修改时间", "访问时间", "总编辑时间" })
            queue.Columns.Add(title);
        queue.Resize += (_, _) => SizeColumns();
        queue.FontChanged += (_, _) => SizeColumns();
        return queue;
    }

    private Control BuildOutput()
    {
        var row = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 10, 0, 8), ColumnCount = 4 };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var locationLabel = MakeLabel("输出位置");
        locationLabel.Anchor = AnchorStyles.Left;
        locationLabel.Margin = new Padding(0, 0, 10, 0);
        row.Controls.Add(locationLabel, 0, 0);
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
        outputBox.Text = Path.Combine(desktop, "DOCX处理结果");
        outputBox.ReadOnly = true;
        outputBox.BackColor = Color.White;
        outputBox.AccessibleName = "输出位置";
        outputBox.Dock = DockStyle.Fill;
        outputBox.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        outputBox.Margin = new Padding(0, 0, 8, 0);
        row.Controls.Add(outputBox, 1, 0);
        StyleButton(outputButton, "更改位置", false);
        StyleButton(openButton, "打开位置", false);
        openButton.Margin = Padding.Empty;
        outputButton.Click += (_, _) => ChooseOutput();
        openButton.Click += (_, _) => OpenOutput();
        row.Controls.Add(outputButton, 2, 0);
        row.Controls.Add(openButton, 3, 0);
        return row;
    }

    private Control BuildFooter()
    {
        var row = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty, ColumnCount = 2 };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        status.Dock = DockStyle.Fill;
        status.TextAlign = ContentAlignment.MiddleLeft;
        status.ForeColor = Secondary;
        status.AutoEllipsis = true;
        status.AccessibleName = "处理结果";
        StyleButton(runButton, "开始处理", true);
        runButton.Margin = new Padding(10, 0, 0, 0);
        runButton.Anchor = AnchorStyles.Right;
        runButton.Click += async (_, _) => await ProcessQueue();
        row.Controls.Add(status, 0, 0);
        row.Controls.Add(runButton, 1, 0);
        AcceptButton = runButton;
        return row;
    }

    private static Label MakeLabel(string text) => new()
    {
        Text = text, Dock = DockStyle.Fill, AutoSize = true, TextAlign = ContentAlignment.MiddleLeft,
        ForeColor = Secondary, Margin = Padding.Empty,
    };

    internal static void StyleButton(Button button, string text, bool primary)
    {
        button.Text = text;
        button.AutoSize = true;
        button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        button.Padding = new Padding(12, 5, 12, 5);
        button.Anchor = AnchorStyles.Left;
        button.FlatStyle = FlatStyle.Flat;
        button.Cursor = Cursors.Hand;
        button.BackColor = primary ? Primary : Color.White;
        button.ForeColor = primary ? Color.White : Ink;
        button.FlatAppearance.BorderColor = primary ? Primary : Color.FromArgb(193, 207, 217);
        button.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(0, 84, 89) : Color.FromArgb(226, 237, 243);
        button.Margin = new Padding(0, 0, 7, 0);
    }

    /// <summary>Measures localized headers and typical values. The list scrolls if the columns cannot fit.</summary>
    private void SizeColumns()
    {
        const int padding = 20;
        int usable = queue.ClientSize.Width - SystemInformation.VerticalScrollBarWidth;
        if (usable <= 0 || queue.Columns.Count != 6) return;

        int Measure(string text) => TextRenderer.MeasureText(text, queue.Font).Width + padding;

        int state = Measure("处理中");
        int timestamp = Measure("2026-12-31 23:59:59");
        int duration = Math.Max(Measure("总编辑时间"), Measure("10 小时 59 分"));
        queue.Columns[0].Width = Math.Max(Measure("文件名称"), usable - state - 3 * timestamp - duration);
        queue.Columns[1].Width = state;
        for (int i = 2; i <= 4; i++)
            queue.Columns[i].Width = Math.Max(timestamp, Measure(queue.Columns[i].Text));
        queue.Columns[5].Width = duration;
    }
    private void AcceptFileDrop(object? sender, DragEventArgs e)
    {
        e.Effect = !busy && e.Data?.GetDataPresent(DataFormats.FileDrop) == true
            ? DragDropEffects.Copy : DragDropEffects.None;
    }

    private void DropFiles(object? sender, DragEventArgs e)
    {
        if (!busy && e.Data?.GetData(DataFormats.FileDrop) is string[] paths)
            AddFiles(paths);
    }

    private void ChooseFiles()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "支持的文件 (*.docx;*.pdf)|*.docx;*.pdf|Word 文档 (*.docx)|*.docx|PDF 文档 (*.pdf)|*.pdf",
            Multiselect = true,
            CheckFileExists = true,
            Title = "添加要处理的 DOCX 或 PDF",
        };
        if (dialog.ShowDialog(this) == DialogResult.OK)
            AddFiles(dialog.FileNames);
    }

    private void AddFiles(string[] paths)
    {
        int skipped = 0;
        foreach (string path in paths)
        {
            if (!File.Exists(path) || (!HasExtension(path, ".docx") && !HasExtension(path, ".pdf")))
            {
                skipped++;
                continue;
            }

            string fullPath = Path.GetFullPath(path);
            if (queue.Items.Cast<ListViewItem>().Any(item => string.Equals((string)item.Tag!, fullPath, StringComparison.OrdinalIgnoreCase)))
                continue;
            var row = new ListViewItem(new[] { Path.GetFileName(fullPath), "待处理", "—", "—", "—", "—" })
            {
                Tag = fullPath,
                ToolTipText = fullPath,
            };
            queue.Items.Add(row);
        }
        SizeColumns();
        UpdateControls(skipped == 0 ? null : $"已跳过 {skipped} 个格式不支持或不可读取的文件。");
    }

    /// <summary>Applies the selected names to subsequent batches when the settings dialog is confirmed.</summary>
    private void ChoosePersonnel()
    {
        using var dialog = new PersonnelDialog(personnel, Font);
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        personnel = dialog.Settings;
        UpdateControls("人员设置已应用。");
    }

    /// <summary>Applies the selected time policy to subsequent batches after confirmation.</summary>
    private void ChooseTimes()
    {
        using var dialog = new TimeDialog(timing, Font);
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        timing = dialog.Settings;
        UpdateTimeSummary();
        UpdateControls("时间设置已应用。");
    }

    /// <summary>Shows the active mode or range using date-only labels to keep the heading compact.</summary>
    private void UpdateTimeSummary()
    {
        timeSummary.Text = timing.Randomize
            ? $"DOCX 随机范围 {timing.RangeStart.ToOffset(FileTimes.Beijing):yyyy-MM-dd} 至 {timing.RangeEnd.ToOffset(FileTimes.Beijing):yyyy-MM-dd}（北京时间）"
            : "DOCX 使用指定时间（北京时间）";
    }

    private void ChooseOutput()
    {
        using var dialog = new FolderBrowserDialog { Description = "选择保存处理后副本的文件夹", ShowNewFolderButton = true };
        if (Directory.Exists(outputBox.Text)) dialog.SelectedPath = outputBox.Text;
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        outputBox.Text = dialog.SelectedPath;
        UpdateControls();
    }

    private void OpenOutput()
    {
        try
        {
            Process.Start(new ProcessStartInfo(outputBox.Text) { UseShellExecute = true });
        }
        catch (Exception error)
        {
            MessageBox.Show(this, error.Message, "无法打开输出位置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void UpdateControls(string? message = null)
    {
        int waiting = queue.Items.Cast<ListViewItem>().Count(row => row.SubItems[1].Text != "已完成");
        addButton.Enabled = !busy;
        clearButton.Enabled = !busy && queue.Items.Count > 0;
        personnelButton.Enabled = !busy;
        timeButton.Enabled = !busy;
        outputButton.Enabled = !busy;
        openButton.Enabled = !busy && Directory.Exists(outputBox.Text);
        runButton.Enabled = !busy && waiting > 0;
        status.Text = message ?? (queue.Items.Count == 0 ? "选择或拖入 DOCX、PDF 文件。" : $"列表中有 {queue.Items.Count} 份文件，待处理 {waiting} 份。");
    }

    private async Task ProcessQueue()
    {
        var pending = queue.Items.Cast<ListViewItem>().Where(row => row.SubItems[1].Text != "已完成").ToArray();
        if (busy || pending.Length == 0) return;
        string folder = outputBox.Text;
        PersonnelSettings batchPersonnel = personnel;
        TimeSettings batchTiming = timing;
        busy = true;
        int successful = 0;
        string? lastError = null;
        try
        {
            for (int i = 0; i < pending.Length; i++)
            {
                var row = pending[i];
                string path = (string)row.Tag!;
                row.SubItems[1].Text = "处理中";
                row.ForeColor = Ink;
                UpdateControls($"正在处理第 {i + 1}/{pending.Length} 份文件");
                try
                {
                    if (HasExtension(path, ".pdf"))
                        row.ToolTipText = await Task.Run(() => pdfCleaner.Process(path, folder));
                    else
                    {
                        var result = await Task.Run(() => processor.Process(path, folder, batchPersonnel, batchTiming));
                        row.SubItems[2].Text = Display(result.Times.Created);
                        row.SubItems[3].Text = Display(result.Times.Modified);
                        row.SubItems[4].Text = Display(result.Times.Accessed);
                        row.SubItems[5].Text = $"{result.EditMinutes / 60} 小时 {result.EditMinutes % 60} 分";
                        row.ToolTipText = result.Path;
                    }
                    row.SubItems[1].Text = "已完成";
                    successful++;
                }
                catch (Exception error)
                {
                    row.SubItems[1].Text = "失败";
                    row.ForeColor = Color.FromArgb(137, 49, 26);
                    row.ToolTipText = error.Message;
                    lastError = error.Message;
                }
            }
        }
        finally
        {
            busy = false;
            UpdateControls(lastError is null
                ? $"已完成 {successful} 份。"
                : $"已完成 {successful} 份，失败 {pending.Length - successful} 份。{lastError}");
        }
    }

    private static bool HasExtension(string path, string extension) =>
        string.Equals(Path.GetExtension(path), extension, StringComparison.OrdinalIgnoreCase);

    private static string Display(DateTimeOffset value) => value.ToOffset(FileTimes.Beijing).ToString("yyyy-MM-dd HH:mm:ss");
}

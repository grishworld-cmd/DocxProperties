using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;

namespace DocxProperties;

/// <summary>Shows usage help, build metadata, and the repository's open-source license.</summary>
internal sealed class HelpDialog : Form
{
    private const string Repository = "https://github.com/grishworld-cmd/DocxProperties";
    private readonly Bitmap? logo;

    internal HelpDialog(Font uiFont, Icon? icon)
    {
        var assembly = typeof(HelpDialog).Assembly;
        string developer = assembly.GetCustomAttribute<AssemblyCompanyAttribute>()?.Company ?? "";
        string version = assembly.GetName().Version?.ToString(3) ?? "";
        Text = "帮助与版权";
        Font = uiFont;
        ForeColor = MainForm.Ink;
        BackColor = MainForm.Canvas;
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        var content = new TableLayoutPanel
        {
            ColumnCount = 1, Padding = new Padding(22, 18, 22, 18),
            Dock = DockStyle.Fill, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
        };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Controls.Add(content);

        var brand = Flow();
        brand.Margin = new Padding(0, 0, 0, 14);
        logo = icon?.ToBitmap();
        if (logo is not null)
            brand.Controls.Add(new PictureBox
            {
                Image = logo, Size = new Size(38, 38), SizeMode = PictureBoxSizeMode.Zoom,
                Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 11, 0),
            });
        var name = LabelFor("DocxProperties", MainForm.Ink);
        name.Font = new Font(uiFont.FontFamily, uiFont.SizeInPoints * 1.6f, FontStyle.Bold);
        brand.Controls.Add(name);
        content.Controls.Add(brand);

        AddSection(content, "使用说明");
        content.Controls.Add(LabelFor("添加或拖入 DOCX、PDF，选好输出位置后点击「开始处理」。", MainForm.Secondary));
        content.Controls.Add(LabelFor("DOCX 按设置写入人员和时间，并清除其他文档属性。", MainForm.Secondary));
        content.Controls.Add(LabelFor("PDF 清除作者、日期等文档属性。处理结果另存为副本。", MainForm.Secondary));

        AddSection(content, "开发与许可");
        content.Controls.Add(LabelFor($"开发者　{developer}", MainForm.Ink));
        content.Controls.Add(LabelFor($"版本　{version}", MainForm.Ink));
        content.Controls.Add(LabelFor("开源许可　GNU GPL v3", MainForm.Ink));

        var footer = new TableLayoutPanel
        {
            ColumnCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var links = Flow();
        links.Controls.Add(CreateLink("源码仓库", Repository));
        links.Controls.Add(CreateLink("许可证全文", Repository + "/blob/main/LICENSE"));
        footer.Controls.Add(links, 0, 0);

        var close = new Button { DialogResult = DialogResult.Cancel };
        MainForm.StyleButton(close, "关闭", true);
        close.Anchor = AnchorStyles.Right;
        close.Margin = new Padding(10, 0, 0, 0);
        footer.Controls.Add(close, 1, 0);
        content.Controls.Add(footer);
        AcceptButton = CancelButton = close;
        ActiveControl = close;
    }

    /// <summary>Releases the raster copy owned by this window.</summary>
    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);
        if (disposing)
            logo?.Dispose();
    }

    private void AddSection(TableLayoutPanel layout, string title)
    {
        var label = LabelFor(title, MainForm.Primary);
        label.Font = new Font(Font, FontStyle.Bold);
        label.Margin = new Padding(0, 7, 0, 5);
        layout.Controls.Add(label);
    }

    private static Label LabelFor(string text, Color color) => new()
    {
        Text = text, ForeColor = color, AutoSize = true, MaximumSize = new Size(650, 0),
        Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 0, 5),
    };

    private static FlowLayoutPanel Flow() => new()
    {
        AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
        Dock = DockStyle.Fill, Margin = Padding.Empty,
    };

    /// <summary>Opens the corresponding public page on an explicit user click.</summary>
    private LinkLabel CreateLink(string title, string url)
    {
        var link = new LinkLabel
        {
            Text = title, LinkColor = MainForm.Primary, ActiveLinkColor = MainForm.Ink,
            AutoSize = true, Margin = new Padding(0, 10, 16, 0),
        };
        link.LinkClicked += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch (Win32Exception)
            {
                MessageBox.Show(this, url, "无法打开网页", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        };
        return link;
    }
}

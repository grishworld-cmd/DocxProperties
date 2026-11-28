using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;

internal static class LayoutSmoke
{
    [STAThread]
    private static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Assembly assembly = Assembly.LoadFrom(args[0]);
        var formType = assembly.GetType("DocxProperties.MainForm", true);
        var reports = new List<string>();
        foreach (var scenario in new[] { (Dpi: 96, Width: 970, Height: 560), (Dpi: 192, Width: 970, Height: 560), (Dpi: 192, Width: 860, Height: 520) })
        {
            using var form = (Form)Activator.CreateInstance(formType, new object[] { Array.Empty<string>() });
            form.ShowInTaskbar = false;
            form.Opacity = 0;
            form.Show();
            using var graphics = form.CreateGraphics();
            float scale = Math.Max(1, scenario.Dpi / graphics.DpiY);
            var children = Descendants(form).ToList();
            if (scale > 1)
            {
                foreach (Control control in children.Where(control => control is Label || control is Button || control is ListView || control is TextBox))
                    control.Font = new Font(control.Font.FontFamily, control.Font.SizeInPoints * scale, control.Font.Style);
            }

            form.ClientSize = new Size(scenario.Width, scenario.Height);
            form.PerformLayout();
            foreach (Control control in children)
                control.PerformLayout();
            Application.DoEvents();

            var expected = new HashSet<string>
            {
                "DOCX / PDF 属性工具", "添加文件", "清空列表", "输出位置", "更改位置", "打开位置", "开始处理",
                "人员设置", "时间设置", "帮助",
            };
            var testedControls = children.Where(control => (control is Label || control is Button) && expected.Contains(control.Text)).ToArray();
            if (testedControls.Length != expected.Count)
                reports.Add($"{scenario.Dpi} DPI / key controls missing");
            foreach (Control control in testedControls)
            {
                using var dc = control.CreateGraphics();
                Size text = TextRenderer.MeasureText(dc, control.Text, control.Font, Size.Empty, TextFormatFlags.SingleLine);
                if (control.Width < text.Width || control.Height < text.Height)
                    reports.Add($"{scenario.Dpi} DPI / {control.Text}: text {text.Width}x{text.Height}, control {control.Width}x{control.Height}");
            }

            var help = testedControls.OfType<Button>().SingleOrDefault(button => button.Text == "帮助");
            var title = testedControls.OfType<Label>().Single(label => label.Text == "DOCX / PDF 属性工具");
            var add = testedControls.OfType<Button>().Single(button => button.Text == "添加文件");
            if (help is not null)
            {
                Rectangle helpBounds = form.RectangleToClient(help.RectangleToScreen(help.ClientRectangle));
                Rectangle heading = form.RectangleToClient(title.RectangleToScreen(title.ClientRectangle));
                Rectangle actions = form.RectangleToClient(add.RectangleToScreen(add.ClientRectangle));
                if (helpBounds.Right < form.ClientSize.Width - 38 || helpBounds.Left < heading.Right || helpBounds.Top >= actions.Top)
                    reports.Add($"{scenario.Dpi} DPI / help must sit at the top right, before the action row");
            }

            var list = children.OfType<ListView>().Single();
            int minimumListHeight = 2 * list.Font.Height + SystemInformation.HorizontalScrollBarHeight + 8;
            if (list.Height < minimumListHeight)
                reports.Add($"{scenario.Dpi} DPI / result list must leave room for its header and a data row");
            using var listGraphics = list.CreateGraphics();
            Size column = TextRenderer.MeasureText(listGraphics, "总编辑时间", list.Font);
            if (list.Columns[5].Width < column.Width + 8)
                reports.Add($"{scenario.Dpi} DPI / 总编辑时间: header text width {column.Width}, column {list.Columns[5].Width}");
            for (int i = 0; i < form.Controls.Count; i++)
            {
                if (form.Controls[i].Bottom > form.ClientSize.Height)
                    reports.Add($"{scenario.Dpi} DPI / root extends below client area");
            }
            for (int a = 0; a < testedControls.Length; a++)
            {
                Rectangle first = testedControls[a].RectangleToScreen(testedControls[a].ClientRectangle);
                for (int b = a + 1; b < testedControls.Length; b++)
                {
                    Rectangle second = testedControls[b].RectangleToScreen(testedControls[b].ClientRectangle);
                    if (first.IntersectsWith(second))
                        reports.Add($"{scenario.Dpi} DPI / overlap: {testedControls[a].Text} and {testedControls[b].Text}");
                }
            }
            var path = children.OfType<TextBox>().Single();
            if (path.Height < path.PreferredHeight)
                reports.Add($"{scenario.Dpi} DPI / output path input clipped");

            if (args.Length == 2)
            {
                using var preview = new Bitmap(form.Width, form.Height);
                form.DrawToBitmap(preview, new Rectangle(Point.Empty, preview.Size));
                preview.Save(Path.Combine(args[1], $"preview-{scenario.Dpi}-{scenario.Width}.png"));
            }

            Console.WriteLine($"Checked a {scenario.Width}x{scenario.Height} client area at {scenario.Dpi} DPI equivalent (desktop graphics {graphics.DpiY.ToString(CultureInfo.InvariantCulture)}).");
        }

        VerifyPersonnelDialog(assembly, 96, reports, args.Length == 2 ? args[1] : null);
        VerifyPersonnelDialog(assembly, 192, reports, args.Length == 2 ? args[1] : null);
        VerifyTimeDialog(assembly, 96, reports, args.Length == 2 ? args[1] : null);
        VerifyTimeDialog(assembly, 192, reports, args.Length == 2 ? args[1] : null);
        VerifyHelpDialog(assembly, 96, reports, args.Length == 2 ? args[1] : null);
        VerifyHelpDialog(assembly, 192, reports, args.Length == 2 ? args[1] : null);
        foreach (string report in reports)
            Console.WriteLine(report);
        return reports.Count == 0 ? 0 : 1;
    }

    private static void VerifyPersonnelDialog(Assembly assembly, int scenarioDpi, List<string> reports, string previewDirectory)
    {
        Type settingsType = assembly.GetType("DocxProperties.PersonnelSettings", true);
        Type dialogType = assembly.GetType("DocxProperties.PersonnelDialog", true);
        object defaults = settingsType.GetProperty("Default").GetValue(null);
        using var screen = Graphics.FromHwnd(IntPtr.Zero);
        using var font = new Font("Microsoft YaHei UI", 10f * Math.Max(1, scenarioDpi / screen.DpiY));
        using var dialog = (Form)Activator.CreateInstance(dialogType, BindingFlags.Instance | BindingFlags.NonPublic,
            null, new[] { defaults, font }, CultureInfo.InvariantCulture);
        dialog.Opacity = 0;
        dialog.Show();
        dialog.PerformLayout();
        Application.DoEvents();

        var controls = Descendants(dialog).ToArray();
        var inputs = controls.OfType<TextBox>().ToArray();
        if (inputs.Length != 5 || inputs.Any(input => input.Text != "admin"))
            reports.Add($"{scenarioDpi} DPI / personnel inputs did not initialize to admin");
        foreach (var input in inputs)
        {
            if (input.Height < input.PreferredHeight || input.Width < 180)
                reports.Add($"{scenarioDpi} DPI / personnel input {input.AccessibleName} clipped");
        }

        foreach (Control control in controls.Where(control => control is Label || control is Button))
        {
            using var dc = control.CreateGraphics();
            Size preferred = TextRenderer.MeasureText(dc, control.Text, control.Font,
                new Size(control.Width, 0), TextFormatFlags.WordBreak);
            if (control.Height + 1 < preferred.Height)
                reports.Add($"{scenarioDpi} DPI / personnel control {control.Text} clipped");
            Rectangle bounds = dialog.RectangleToClient(control.RectangleToScreen(control.ClientRectangle));
            if (!dialog.ClientRectangle.Contains(bounds))
                reports.Add($"{scenarioDpi} DPI / personnel control {control.Text} exceeds dialog bounds");
        }

        if (previewDirectory is not null)
        {
            using var preview = new Bitmap(dialog.Width, dialog.Height);
            dialog.DrawToBitmap(preview, new Rectangle(Point.Empty, preview.Size));
            preview.Save(Path.Combine(previewDirectory, $"personnel-{scenarioDpi}.png"));
        }

        var buttons = controls.OfType<Button>().ToArray();
        inputs[0].Text = "故意改动";
        buttons.Single(button => button.Text == "恢复默认").PerformClick();
        if (inputs.Any(input => input.Text != "admin"))
            reports.Add($"{scenarioDpi} DPI / personnel defaults were not restored");

        inputs[0].Text = "自定义作者";
        inputs[1].Text = "『保存人员』";
        inputs[2].Text = "";
        buttons.Single(button => button.Text == "应用").PerformClick();
        object applied = dialogType.GetProperty("Settings", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(dialog);
        if ((string)settingsType.GetProperty("Author").GetValue(applied) != "自定义作者"
            || (string)settingsType.GetProperty("LastSavedBy").GetValue(applied) != "『保存人员』"
            || (string)settingsType.GetProperty("Manager").GetValue(applied) != "")
            reports.Add($"{scenarioDpi} DPI / configured names were not applied verbatim");
        Console.WriteLine($"Checked personnel settings at {scenarioDpi} DPI equivalent.");
    }

    private static void VerifyTimeDialog(Assembly assembly, int scenarioDpi, List<string> reports, string previewDirectory)
    {
        Type settingsType = assembly.GetType("DocxProperties.TimeSettings", true);
        Type dialogType = assembly.GetType("DocxProperties.TimeDialog", true);
        object defaults = settingsType.GetProperty("Default").GetValue(null);
        using var screen = Graphics.FromHwnd(IntPtr.Zero);
        using var font = new Font("Microsoft YaHei UI", 10f * Math.Max(1, scenarioDpi / screen.DpiY));
        using var dialog = (Form)Activator.CreateInstance(dialogType, BindingFlags.Instance | BindingFlags.NonPublic,
            null, new[] { defaults, font }, CultureInfo.InvariantCulture);
        dialog.Opacity = 0;
        dialog.Show();

        var controls = Descendants(dialog).ToArray();
        var randomMode = controls.OfType<RadioButton>().Single(control => control.Text == "范围内随机生成");
        var specifiedMode = controls.OfType<RadioButton>().Single(control => control.Text == "指定三个时间");
        var pickers = controls.OfType<DateTimePicker>().ToDictionary(control => control.AccessibleName);
        var apply = controls.OfType<Button>().Single(control => control.Text == "应用");
        var reset = controls.OfType<Button>().Single(control => control.Text == "恢复默认");
        var settingsProperty = dialogType.GetProperty("Settings", BindingFlags.Instance | BindingFlags.NonPublic);

        if (!randomMode.Checked || pickers["范围开始"].Value != new DateTime(2025, 10, 1)
            || pickers["范围结束"].Value != new DateTime(2026, 6, 30, 23, 59, 59))
            reports.Add($"{scenarioDpi} DPI / original time window wasn't pre-filled");

        void VerifyVisible(bool random, params string[] required)
        {
            dialog.PerformLayout();
            Application.DoEvents();
            var active = pickers.Values.Where(control => control.Visible).Select(control => control.AccessibleName);
            if (!active.OrderBy(name => name).SequenceEqual(required.OrderBy(name => name)))
                reports.Add($"{scenarioDpi} DPI / wrong date inputs in {(random ? "random" : "specified")} mode");
            foreach (var control in controls.Where(control => control.Visible && (control is Label || control is Button || control is DateTimePicker || control is RadioButton)))
            {
                Rectangle bounds = dialog.RectangleToClient(control.RectangleToScreen(control.ClientRectangle));
                if (!dialog.ClientRectangle.Contains(bounds))
                    reports.Add($"{scenarioDpi} DPI / {control.AccessibleName ?? control.Text} exceeds time dialog bounds");
                using var dc = control.CreateGraphics();
                string text = control is DateTimePicker ? "2026-12-31 23:59:59" : control.Text;
                Size preferred = TextRenderer.MeasureText(dc, text, control.Font, new Size(control.Width, 0),
                    control is Label ? TextFormatFlags.WordBreak : TextFormatFlags.SingleLine);
                int arrow = control is DateTimePicker || control is RadioButton ? 20 : 0;
                if (control.Width < preferred.Width + arrow || control.Height + 1 < preferred.Height)
                    reports.Add($"{scenarioDpi} DPI / {control.AccessibleName ?? control.Text} needs {preferred.Width + arrow}x{preferred.Height}, has {control.Width}x{control.Height} in time settings");
            }
            if (previewDirectory is not null)
            {
                using var preview = new Bitmap(dialog.Width, dialog.Height);
                dialog.DrawToBitmap(preview, new Rectangle(Point.Empty, preview.Size));
                preview.Save(Path.Combine(previewDirectory, $"time-{scenarioDpi}-{(random ? "range" : "exact")}.png"));
            }
        }

        VerifyVisible(true, "范围开始", "范围结束");
        var start = new DateTime(2024, 8, 1, 9, 10, 11);
        pickers["范围开始"].Value = start;
        pickers["范围结束"].Value = start.AddDays(2);
        apply.PerformClick();
        object configuredRange = settingsProperty.GetValue(dialog);
        if (!(bool)settingsType.GetProperty("Randomize").GetValue(configuredRange)
            || (DateTimeOffset)settingsType.GetProperty("RangeStart").GetValue(configuredRange) != new DateTimeOffset(start, TimeSpan.FromHours(8))
            || (DateTimeOffset)settingsType.GetProperty("RangeEnd").GetValue(configuredRange) != new DateTimeOffset(start.AddDays(2), TimeSpan.FromHours(8)))
            reports.Add($"{scenarioDpi} DPI / the entered time window was not applied");

        specifiedMode.Checked = true;
        VerifyVisible(false, "创建时间", "修改时间", "访问时间");
        pickers["创建时间"].Value = start;
        pickers["修改时间"].Value = start.AddHours(1);
        pickers["访问时间"].Value = start.AddDays(1);
        apply.PerformClick();
        object configuredExact = settingsProperty.GetValue(dialog);
        object specified = settingsType.GetProperty("Specified").GetValue(configuredExact);
        if ((bool)settingsType.GetProperty("Randomize").GetValue(configuredExact)
            || (DateTimeOffset)specified.GetType().GetProperty("Created").GetValue(specified) != new DateTimeOffset(start, TimeSpan.FromHours(8))
            || (DateTimeOffset)specified.GetType().GetProperty("Modified").GetValue(specified) != new DateTimeOffset(start.AddHours(1), TimeSpan.FromHours(8))
            || (DateTimeOffset)specified.GetType().GetProperty("Accessed").GetValue(specified) != new DateTimeOffset(start.AddDays(1), TimeSpan.FromHours(8)))
            reports.Add($"{scenarioDpi} DPI / the exact selected values were not applied");

        reset.PerformClick();
        if (!randomMode.Checked || pickers["范围开始"].Value != new DateTime(2025, 10, 1))
            reports.Add($"{scenarioDpi} DPI / time defaults were not restored");
        Console.WriteLine($"Checked both time modes at {scenarioDpi} DPI equivalent.");
    }

    private static void VerifyHelpDialog(Assembly assembly, int scenarioDpi, List<string> reports, string previewDirectory)
    {
        var formType = assembly.GetType("DocxProperties.MainForm", true);
        using var owner = (Form)Activator.CreateInstance(formType, new object[] { Array.Empty<string>() });
        using var device = Graphics.FromHwnd(IntPtr.Zero);
        using var font = new Font("Microsoft YaHei UI", 10f * Math.Max(1, scenarioDpi / device.DpiY));
        owner.ShowInTaskbar = false;
        owner.Opacity = 0;
        owner.Font = font;
        owner.Show();

        bool observed = false;
        using var timer = new Timer { Interval = 40 };
        timer.Tick += (_, _) =>
        {
            var help = Application.OpenForms.Cast<Form>().SingleOrDefault(form => form.Text == "帮助与版权");
            if (help is null) return;
            timer.Stop();
            observed = true;
            try
            {
                help.Opacity = 0;
                help.PerformLayout();
                var controls = Descendants(help).ToArray();
                var text = controls.OfType<Label>().Select(label => label.Text).ToArray();
                string version = assembly.GetName().Version.ToString(3);
                if (!text.Contains("版本与许可")
                    || text.Any(value => value.StartsWith("开发者", StringComparison.Ordinal))
                    || !text.Any(value => value.Contains(version))
                    || !text.Any(value => value.Contains("GNU GPL v3"))
                    || !text.Contains("使用说明"))
                    reports.Add($"{scenarioDpi} DPI / help has unexpected attribution or is missing the version, license, or instructions");
                if (!controls.OfType<PictureBox>().Any(picture => picture.Image is not null)
                    || controls.OfType<LinkLabel>().Count() != 2)
                    reports.Add($"{scenarioDpi} DPI / help is missing the icon or its repository links");

                foreach (Control control in controls.Where(control => control is Label || control is Button))
                {
                    Rectangle bounds = help.RectangleToClient(control.RectangleToScreen(control.ClientRectangle));
                    using var dc = control.CreateGraphics();
                    var required = TextRenderer.MeasureText(dc, control.Text, control.Font,
                        new Size(control.Width, 0), TextFormatFlags.WordBreak);
                    if (!help.ClientRectangle.Contains(bounds) || required.Height > control.Height + 1)
                        reports.Add($"{scenarioDpi} DPI / help dialog clips {control.Text}");
                }
                if (previewDirectory is not null)
                {
                    using var preview = new Bitmap(help.Width, help.Height);
                    help.DrawToBitmap(preview, new Rectangle(Point.Empty, preview.Size));
                    preview.Save(Path.Combine(previewDirectory, $"help-{scenarioDpi}.png"));
                }
            }
            finally { help.Close(); }
        };

        timer.Start();
        if (scenarioDpi == 96)
            Descendants(owner).OfType<Button>().Single(button => button.Text == "帮助").PerformClick();
        else
        {
            var handleKey = formType.GetMethod("ProcessCmdKey", BindingFlags.NonPublic | BindingFlags.Instance);
            if (!(bool)handleKey.Invoke(owner, new object[] { new Message(), Keys.F1 }))
                reports.Add($"{scenarioDpi} DPI / F1 did not invoke help");
        }
        timer.Stop();
        if (!observed)
            reports.Add($"{scenarioDpi} DPI / help did not open");
        Console.WriteLine($"Checked the Help dialog and its entry point at {scenarioDpi} DPI equivalent.");
    }

    private static IEnumerable<Control> Descendants(Control parent)
    {
        foreach (Control child in parent.Controls)
        {
            yield return child;
            foreach (Control descendant in Descendants(child))
                yield return descendant;
        }
    }
}

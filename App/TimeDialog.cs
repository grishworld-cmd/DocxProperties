using System;
using System.Drawing;
using System.Windows.Forms;

namespace DocxProperties;

/// <summary>Lets the user choose exact file timestamps or the inclusive range used to generate them.</summary>
internal sealed class TimeDialog : Form
{
    private const string TimestampFormat = "yyyy-MM-dd HH:mm:ss";
    private readonly RadioButton specifiedMode = new();
    private readonly RadioButton randomMode = new();
    private readonly DateTimePicker created;
    private readonly DateTimePicker modified;
    private readonly DateTimePicker accessed;
    private readonly DateTimePicker from;
    private readonly DateTimePicker to;
    private readonly Control specifiedFields;
    private readonly Control rangeFields;

    /// <summary>Supplied settings until a valid selection is applied.</summary>
    internal TimeSettings Settings { get; private set; }

    /// <summary>Builds the time editor using the active UI font and Beijing calendar values.</summary>
    internal TimeDialog(TimeSettings current, Font uiFont)
    {
        Settings = current;
        Text = "时间设置";
        Font = uiFont;
        ForeColor = Color.FromArgb(19, 32, 44);
        BackColor = Color.FromArgb(242, 246, 249);
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        var layout = CreateTable(1, 5);
        layout.Padding = new Padding(20);
        Controls.Add(layout);
        int pickerWidth = Math.Max(280, TextRenderer.MeasureText("2026-12-31 23:59:59", uiFont).Width + 46);
        created = DateInput("创建时间", pickerWidth);
        modified = DateInput("修改时间", pickerWidth);
        accessed = DateInput("访问时间", pickerWidth);
        from = DateInput("范围开始", pickerWidth);
        to = DateInput("范围结束", pickerWidth);

        var modeRow = CreateTable(2, 1);
        modeRow.Margin = new Padding(0, 0, 0, 12);
        var modes = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = Padding.Empty,
        };
        specifiedMode.Text = "指定三个时间";
        randomMode.Text = "范围内随机生成";
        specifiedMode.AutoSize = randomMode.AutoSize = true;
        specifiedMode.Padding = randomMode.Padding = new Padding(0, 0, 4, 0);
        specifiedMode.Margin = new Padding(0, 0, 14, 0);
        randomMode.Margin = Padding.Empty;
        modes.Controls.AddRange(new Control[] { specifiedMode, randomMode });
        modeRow.Controls.Add(FieldLabel("设置方式"), 0, 0);
        modeRow.Controls.Add(modes, 1, 0);
        layout.Controls.Add(modeRow, 0, 0);

        specifiedFields = DateRows(created, modified, accessed);
        rangeFields = DateRows(from, to);
        layout.Controls.Add(specifiedFields, 0, 1);
        layout.Controls.Add(rangeFields, 0, 2);

        var note = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(590, 0),
            Margin = new Padding(0, 0, 0, 13),
            ForeColor = Color.FromArgb(65, 85, 101),
        };
        layout.Controls.Add(note, 0, 3);

        var actions = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = Padding.Empty,
        };
        var apply = new Button();
        var cancel = new Button { DialogResult = DialogResult.Cancel };
        var reset = new Button();
        MainForm.StyleButton(apply, "应用", true);
        MainForm.StyleButton(cancel, "取消", false);
        MainForm.StyleButton(reset, "恢复默认", false);
        apply.Margin = Padding.Empty;
        cancel.Margin = reset.Margin = new Padding(7, 0, 0, 0);
        apply.Click += (_, _) => ApplySettings();
        reset.Click += (_, _) => FillInputs(TimeSettings.Default);
        actions.Controls.AddRange(new Control[] { apply, cancel, reset });
        layout.Controls.Add(actions, 0, 4);
        AcceptButton = apply;
        CancelButton = cancel;

        void UpdateMode()
        {
            bool random = randomMode.Checked;
            layout.SuspendLayout();
            specifiedFields.Visible = !random;
            rangeFields.Visible = random;
            note.Text = random
                ? "北京时间，包含起止时间。每份文件单独随机生成，三个时间严格递增。"
                : "北京时间。创建要早于修改，修改要早于访问。";
            layout.ResumeLayout(true);
        }

        randomMode.CheckedChanged += (_, _) => UpdateMode();
        FillInputs(current);
        UpdateMode();
        ActiveControl = current.Randomize ? randomMode : specifiedMode;
    }
    /// <summary>Creates an autosizing layout for date rows and action controls.</summary>
    private static TableLayoutPanel CreateTable(int columns, int rows)
    {
        var table = new TableLayoutPanel
        {
            ColumnCount = columns,
            RowCount = rows,
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty,
        };
        if (columns == 2)
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (int i = 0; i < rows; i++)
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        return table;
    }

    private static Label FieldLabel(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Anchor = AnchorStyles.Left,
        Margin = new Padding(0, 0, 14, 0),
    };

    private static DateTimePicker DateInput(string label, int width) => new()
    {
        AccessibleName = label,
        Format = DateTimePickerFormat.Custom,
        CustomFormat = TimestampFormat,
        MinimumSize = new Size(width, 0),
        Anchor = AnchorStyles.Left | AnchorStyles.Right,
        Margin = Padding.Empty,
    };

    /// <summary>Groups the date pickers for one mode with labels at their natural widths.</summary>
    private static Control DateRows(params DateTimePicker[] inputs)
    {
        var fields = CreateTable(2, inputs.Length);
        for (int i = 0; i < inputs.Length; i++)
        {
            var picker = inputs[i];
            picker.Margin = new Padding(0, 0, 0, 8);
            var label = FieldLabel(picker.AccessibleName!);
            label.Margin = new Padding(0, 0, 14, 8);
            fields.Controls.Add(label, 0, i);
            fields.Controls.Add(picker, 1, i);
        }
        return fields;
    }

    /// <summary>Refreshes both sets of values without committing changes.</summary>
    private void FillInputs(TimeSettings settings)
    {
        created.Value = settings.Specified.Created.ToOffset(FileTimes.Beijing).DateTime;
        modified.Value = settings.Specified.Modified.ToOffset(FileTimes.Beijing).DateTime;
        accessed.Value = settings.Specified.Accessed.ToOffset(FileTimes.Beijing).DateTime;
        from.Value = settings.RangeStart.ToOffset(FileTimes.Beijing).DateTime;
        to.Value = settings.RangeEnd.ToOffset(FileTimes.Beijing).DateTime;
        if (settings.Randomize)
            randomMode.Checked = true;
        else
            specifiedMode.Checked = true;
    }

    /// <summary>Reads the local picker value as Beijing time and drops invisible subseconds.</summary>
    private static DateTimeOffset Read(DateTimePicker picker)
    {
        long ticks = picker.Value.Ticks;
        return new DateTimeOffset(ticks - ticks % TimeSpan.TicksPerSecond, FileTimes.Beijing);
    }

    /// <summary>Validates the active mode and applies it when it can produce ordered timestamps.</summary>
    private void ApplySettings()
    {
        var draft = new TimeSettings(randomMode.Checked,
            new FileTimes(Read(created), Read(modified), Read(accessed)), Read(from), Read(to));
        try
        {
            draft.Validate();
        }
        catch (ArgumentException error)
        {
            MessageBox.Show(this, error.Message, "时间设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        Settings = draft;
        DialogResult = DialogResult.OK;
    }
}

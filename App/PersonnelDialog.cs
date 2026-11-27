using System;
using System.Drawing;
using System.Windows.Forms;
using System.Xml;

namespace DocxProperties;

/// <summary>Edits the names for the current app run. Cancel leaves the caller's settings untouched.</summary>
internal sealed class PersonnelDialog : Form
{
    private static readonly string[] FieldLabels =
    {
        "作者", "最后保存者", "负责人", "批注与修订作者", "其他人员",
    };

    private readonly TextBox[] inputs = new TextBox[FieldLabels.Length];

    /// <summary>The supplied settings until the user confirms valid changes.</summary>
    internal PersonnelSettings Settings { get; private set; }

    /// <summary>Builds a dialog whose labels and buttons fit the active Windows font size.</summary>
    internal PersonnelDialog(PersonnelSettings current, Font uiFont)
    {
        Settings = current;
        Text = "人员设置";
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

        var layout = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = FieldLabels.Length + 3,
            Padding = new Padding(20),
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (int row = 0; row < layout.RowCount; row++)
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(layout);

        var hint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(520, 0),
            Margin = new Padding(0, 0, 0, 12),
            Text = "留空可清除该字段。设置在本次运行中有效。",
        };
        layout.Controls.Add(hint, 0, 0);
        layout.SetColumnSpan(hint, 2);

        for (int i = 0; i < inputs.Length; i++)
        {
            var label = new Label
            {
                Text = FieldLabels[i],
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 0, 14, 8),
            };
            var input = new TextBox
            {
                AccessibleName = FieldLabels[i],
                MinimumSize = new Size(280, 0),
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = new Padding(0, 0, 0, 8),
            };
            inputs[i] = input;
            layout.Controls.Add(label, 0, i + 1);
            layout.Controls.Add(input, 1, i + 1);
        }
        FillInputs(current);

        var note = new Label
        {
            Text = "其他人员用于贡献者、审核人等已有字段。",
            AutoSize = true,
            MaximumSize = new Size(520, 0),
            Margin = new Padding(0, 0, 0, 12),
            ForeColor = Color.FromArgb(65, 85, 101),
        };
        layout.Controls.Add(note, 0, inputs.Length + 1);
        layout.SetColumnSpan(note, 2);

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
        reset.Click += (_, _) => FillInputs(PersonnelSettings.Default);
        actions.Controls.AddRange(new Control[] { apply, cancel, reset });

        layout.Controls.Add(actions, 0, inputs.Length + 2);
        layout.SetColumnSpan(actions, 2);
        AcceptButton = apply;
        CancelButton = cancel;
        ActiveControl = inputs[0];
    }

    /// <summary>Refreshes all edit boxes without committing changes to the caller.</summary>
    private void FillInputs(PersonnelSettings settings)
    {
        string[] values = { settings.Author, settings.LastSavedBy, settings.Manager, settings.RevisionAuthor, settings.Other };
        for (int i = 0; i < inputs.Length; i++)
            inputs[i].Text = values[i];
    }

    /// <summary>Commits the field values verbatim if they can be written to Word XML.</summary>
    private void ApplySettings()
    {
        var values = new PersonnelSettings(inputs[0].Text, inputs[1].Text, inputs[2].Text, inputs[3].Text, inputs[4].Text);
        try
        {
            values.Validate();
        }
        catch (XmlException)
        {
            MessageBox.Show(this, "姓名中包含 Word 属性无法保存的字符。", "人员设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        Settings = values;
        DialogResult = DialogResult.OK;
    }
}

using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordAiAddin.TaskPane;

public sealed class CustomPromptDialog : Form
{
    private readonly TextBox _instructionTextBox;
    private readonly Label _statusLabel;
    private readonly Button _runButton;
    private readonly Button _cancelButton;

    public CustomPromptDialog()
    {
        Text = "Custom Prompt";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = SystemFonts.MessageBoxFont;
        ClientSize = new Size(640, 420);
        MinimumSize = new Size(560, 360);

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12),
            GrowStyle = TableLayoutPanelGrowStyle.FixedSize,
        };
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var descriptionLabel = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(580, 0),
            Text = "Enter the instruction to apply to the selected text. The selected text will be sent to the configured OpenRouter model.",
            Margin = new Padding(0, 0, 0, 8),
        };

        _instructionTextBox = new TextBox
        {
            Multiline = true,
            AcceptsReturn = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };

        _statusLabel = new Label
        {
            AutoSize = true,
            ForeColor = Color.DarkRed,
            MaximumSize = new Size(580, 0),
            Margin = new Padding(0, 8, 0, 8),
        };

        var buttonLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            AutoSize = true,
            Margin = new Padding(0),
        };
        buttonLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        buttonLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        buttonLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _cancelButton = new Button
        {
            Text = "Cancel",
            AutoSize = false,
            Width = 100,
            Height = 32,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0, 0, 8, 0),
        };
        _cancelButton.Click += (_, _) =>
        {
            DialogResult = DialogResult.Cancel;
            Close();
        };

        _runButton = new Button
        {
            Text = "Run",
            AutoSize = false,
            Width = 100,
            Height = 32,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        _runButton.Click += HandleRunClick;

        buttonLayout.Controls.Add(new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) }, 0, 0);
        buttonLayout.Controls.Add(_cancelButton, 1, 0);
        buttonLayout.Controls.Add(_runButton, 2, 0);

        layout.Controls.Add(descriptionLabel, 0, 0);
        layout.Controls.Add(_instructionTextBox, 0, 1);
        layout.Controls.Add(_statusLabel, 0, 2);
        layout.Controls.Add(buttonLayout, 0, 3);

        Controls.Add(layout);

        AcceptButton = _runButton;
        CancelButton = _cancelButton;
    }

    public string InstructionText => _instructionTextBox.Text.Trim();

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        _instructionTextBox.Focus();
    }

    private void HandleRunClick(object? sender, EventArgs e)
    {
        if (string.IsNullOrWhiteSpace(InstructionText))
        {
            _statusLabel.Text = "Enter a custom instruction before running the request.";
            _instructionTextBox.Focus();
            return;
        }

        _statusLabel.Text = string.Empty;
        DialogResult = DialogResult.OK;
        Close();
    }
}

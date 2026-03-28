using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using WordAiAddin.Models;

namespace WordAiAddin.TaskPane;

public sealed class SettingsControl : UserControl
{
    private readonly Label _storedApiKeyValueLabel;
    private readonly TextBox _newApiKeyTextBox;
    private readonly TextBox _baseUrlTextBox;
    private readonly TextBox _pathTextBox;
    private readonly TextBox _modelTextBox;
    private readonly TextBox _timeoutTextBox;
    private readonly TextBox _maxInputCharactersTextBox;
    private readonly TextBox _httpRefererTextBox;
    private readonly TextBox _xTitleTextBox;
    private readonly ComboBox _defaultModeComboBox;
    private readonly TextBox _temperatureTextBox;
    private readonly TextBox _topPTextBox;
    private readonly TextBox _maxTokensTextBox;
    private readonly CheckBox _debugLoggingCheckBox;
    private readonly Label _statusValueLabel;
    private readonly Button _saveButton;
    private readonly Button _testConnectionButton;
    private readonly Button _reloadButton;
    private readonly Button _resetButton;

    public SettingsControl()
    {
        this.Dock = DockStyle.Fill;
        this.Padding = new Padding(8);
        this.BackColor = SystemColors.Window;

        var rootLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = SystemColors.Window,
        };
        rootLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        rootLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var scrollPanel = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            BackColor = SystemColors.Window,
        };

        var formLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(0, 0, 0, 8),
        };
        formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150F));
        formLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        _storedApiKeyValueLabel = CreateValueLabel();
        _newApiKeyTextBox = CreateTextBox();
        _newApiKeyTextBox.UseSystemPasswordChar = true;
        _baseUrlTextBox = CreateTextBox();
        _pathTextBox = CreateTextBox();
        _modelTextBox = CreateTextBox();
        _timeoutTextBox = CreateTextBox();
        _maxInputCharactersTextBox = CreateTextBox();
        _httpRefererTextBox = CreateTextBox();
        _xTitleTextBox = CreateTextBox();
        _temperatureTextBox = CreateTextBox();
        _topPTextBox = CreateTextBox();
        _maxTokensTextBox = CreateTextBox();
        _defaultModeComboBox = new ComboBox
        {
            Dock = DockStyle.Top,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Margin = new Padding(0, 0, 0, 8),
        };
        _defaultModeComboBox.Items.AddRange(Enum.GetNames(typeof(AiPromptMode)));
        _debugLoggingCheckBox = new CheckBox
        {
            Text = "Enable developer-only debug previews",
            Dock = DockStyle.Top,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 8),
        };

        AddRow(formLayout, 0, "Stored API Key", WrapWithHelpText(_storedApiKeyValueLabel, "The API key is stored separately using Windows user-scoped protection."));
        AddRow(formLayout, 1, "New API Key", WrapWithHelpText(_newApiKeyTextBox, "Leave blank to keep the existing stored key. Enter a new value to replace it."));
        AddRow(formLayout, 2, "Base URL", _baseUrlTextBox);
        AddRow(formLayout, 3, "Chat Path", _pathTextBox);
        AddRow(formLayout, 4, "Default Model", _modelTextBox);
        AddRow(formLayout, 5, "Timeout Seconds", _timeoutTextBox);
        AddRow(formLayout, 6, "Max Input Chars", _maxInputCharactersTextBox);
        AddRow(formLayout, 7, "HTTP-Referer", _httpRefererTextBox);
        AddRow(formLayout, 8, "X-Title", _xTitleTextBox);
        AddRow(formLayout, 9, "Default Mode", _defaultModeComboBox);
        AddRow(formLayout, 10, "Temperature", _temperatureTextBox);
        AddRow(formLayout, 11, "Top P", _topPTextBox);
        AddRow(formLayout, 12, "Max Tokens", WrapWithHelpText(_maxTokensTextBox, "Use 0 to leave max tokens unspecified."));
        AddRow(
            formLayout,
            13,
            "Debug Logging",
            WrapWithHelpText(
                _debugLoggingCheckBox,
                "Disabled by default. When enabled for local troubleshooting, logs may include truncated document text, prompts, and AI responses."));

        scrollPanel.Controls.Add(formLayout);

        var footerLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 1,
            Padding = new Padding(0, 8, 0, 0),
        };

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            Padding = new Padding(0, 0, 0, 6),
        };

        _saveButton = CreateActionButton("Save", HandleSaveClick);
        _testConnectionButton = CreateActionButton("Test Connection", HandleTestConnectionClick);
        _reloadButton = CreateActionButton("Reload", HandleReloadClick);
        _resetButton = CreateActionButton("Reset Defaults", HandleResetClick);
        buttonPanel.Controls.Add(_saveButton);
        buttonPanel.Controls.Add(_testConnectionButton);
        buttonPanel.Controls.Add(_reloadButton);
        buttonPanel.Controls.Add(_resetButton);

        var statusPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 2,
        };
        statusPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        statusPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        statusPanel.Controls.Add(
            new Label
            {
                Text = "Status:",
                AutoSize = true,
                Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
                Margin = new Padding(0, 2, 8, 0),
            },
            0,
            0);
        _statusValueLabel = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(360, 0),
            Margin = new Padding(0, 2, 0, 0),
        };
        statusPanel.Controls.Add(_statusValueLabel, 1, 0);

        footerLayout.Controls.Add(buttonPanel, 0, 0);
        footerLayout.Controls.Add(statusPanel, 0, 1);

        rootLayout.Controls.Add(scrollPanel, 0, 0);
        rootLayout.Controls.Add(footerLayout, 0, 1);
        Controls.Add(rootLayout);

        LoadSettings(AppSettings.CreateDefaults());
        SetStatus("Settings pane ready.");
    }

    public event EventHandler? SaveRequested;

    public event EventHandler? TestConnectionRequested;

    public event EventHandler? ReloadRequested;

    public event EventHandler? ResetRequested;

    public AppSettings BuildSettings()
    {
        return new AppSettings
        {
            OpenRouterBaseUrl = _baseUrlTextBox.Text,
            ChatCompletionsPath = _pathTextBox.Text,
            DefaultModel = _modelTextBox.Text,
            TimeoutSeconds = ParseInteger(_timeoutTextBox.Text),
            MaxInputCharacters = ParseInteger(_maxInputCharactersTextBox.Text),
            HttpReferer = _httpRefererTextBox.Text,
            XTitle = _xTitleTextBox.Text,
            DefaultMode = ParsePromptMode(),
            Temperature = ParseDouble(_temperatureTextBox.Text),
            TopP = ParseDouble(_topPTextBox.Text),
            MaxTokens = ParseInteger(_maxTokensTextBox.Text),
            DebugLoggingEnabled = _debugLoggingCheckBox.Checked,
            HasStoredApiKey = _storedApiKeyValueLabel.Tag as bool? ?? false,
            MaskedApiKey = _storedApiKeyValueLabel.Text,
        };
    }

    public string GetPendingApiKey()
    {
        return _newApiKeyTextBox.Text.Trim();
    }

    public bool HasPendingApiKey()
    {
        return !string.IsNullOrWhiteSpace(GetPendingApiKey());
    }

    public void LoadSettings(AppSettings settings)
    {
        _storedApiKeyValueLabel.Text = settings.HasStoredApiKey
            ? settings.MaskedApiKey
            : "Not configured";
        _storedApiKeyValueLabel.Tag = settings.HasStoredApiKey;
        _newApiKeyTextBox.Text = string.Empty;
        _baseUrlTextBox.Text = settings.OpenRouterBaseUrl;
        _pathTextBox.Text = settings.ChatCompletionsPath;
        _modelTextBox.Text = settings.DefaultModel;
        _timeoutTextBox.Text = settings.TimeoutSeconds.ToString(CultureInfo.InvariantCulture);
        _maxInputCharactersTextBox.Text = settings.MaxInputCharacters.ToString(CultureInfo.InvariantCulture);
        _httpRefererTextBox.Text = settings.HttpReferer;
        _xTitleTextBox.Text = settings.XTitle;
        _defaultModeComboBox.SelectedItem = settings.DefaultMode.ToString();
        _temperatureTextBox.Text = settings.Temperature.ToString("0.###", CultureInfo.InvariantCulture);
        _topPTextBox.Text = settings.TopP.ToString("0.###", CultureInfo.InvariantCulture);
        _maxTokensTextBox.Text = settings.MaxTokens.ToString(CultureInfo.InvariantCulture);
        _debugLoggingCheckBox.Checked = settings.DebugLoggingEnabled;
    }

    public void FocusPrimaryField()
    {
        _modelTextBox.Focus();
    }

    public void SetBusyState(bool isBusy, string? status = null)
    {
        _saveButton.Enabled = !isBusy;
        _testConnectionButton.Enabled = !isBusy;
        _reloadButton.Enabled = !isBusy;
        _resetButton.Enabled = !isBusy;
        if (!string.IsNullOrWhiteSpace(status))
        {
            _statusValueLabel.Text = status;
            _statusValueLabel.ForeColor = SystemColors.HotTrack;
        }
    }

    public void SetStatus(string text, bool isError = false)
    {
        _statusValueLabel.Text = text;
        _statusValueLabel.ForeColor = isError ? Color.DarkRed : Color.DarkGreen;
    }

    private void HandleSaveClick(object? sender, EventArgs e)
    {
        SaveRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleTestConnectionClick(object? sender, EventArgs e)
    {
        TestConnectionRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleReloadClick(object? sender, EventArgs e)
    {
        ReloadRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleResetClick(object? sender, EventArgs e)
    {
        ResetRequested?.Invoke(this, EventArgs.Empty);
    }

    private AiPromptMode ParsePromptMode()
    {
        string value = _defaultModeComboBox.SelectedItem as string ?? AiPromptMode.ImproveWriting.ToString();
        return Enum.TryParse(value, out AiPromptMode mode)
            ? mode
            : AiPromptMode.ImproveWriting;
    }

    private static int ParseInteger(string value)
    {
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedValue)
            ? parsedValue
            : -1;
    }

    private static double ParseDouble(string value)
    {
        return double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double parsedValue)
            ? parsedValue
            : double.NaN;
    }

    private static Control WrapWithHelpText(Control control, string helpText)
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 1,
            Margin = new Padding(0),
        };
        panel.Controls.Add(control, 0, 0);
        panel.Controls.Add(
            new Label
            {
                Text = helpText,
                AutoSize = true,
                ForeColor = SystemColors.GrayText,
                Margin = new Padding(0, 2, 0, 8),
                MaximumSize = new Size(340, 0),
            },
            0,
            1);
        return panel;
    }

    private static void AddRow(TableLayoutPanel layout, int rowIndex, string labelText, Control control)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.Controls.Add(
            new Label
            {
                Text = labelText,
                AutoSize = true,
                Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
                Margin = new Padding(0, 4, 12, 8),
            },
            0,
            rowIndex);
        layout.Controls.Add(control, 1, rowIndex);
    }

    private static Label CreateValueLabel()
    {
        return new Label
        {
            AutoSize = true,
            Margin = new Padding(0, 4, 0, 2),
        };
    }

    private static TextBox CreateTextBox()
    {
        return new TextBox
        {
            Dock = DockStyle.Top,
            Margin = new Padding(0, 0, 0, 8),
        };
    }

    private static Button CreateActionButton(string text, EventHandler clickHandler)
    {
        var button = new Button
        {
            AutoSize = true,
            Text = text,
            Margin = new Padding(0, 0, 8, 0),
            Padding = new Padding(10, 4, 10, 4),
        };
        button.Click += clickHandler;
        return button;
    }
}

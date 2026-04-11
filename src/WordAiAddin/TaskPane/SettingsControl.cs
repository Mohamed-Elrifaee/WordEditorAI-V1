using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using WordAiAddin.Models;

namespace WordAiAddin.TaskPane;

public sealed class SettingsControl : UserControl
{
    private AppSettings _loadedSettings = AppSettings.CreateDefaults();
    private readonly Label _storedApiKeyValueLabel;
    private readonly Label _storedApiKeyHelpLabel;
    private readonly TextBox _newApiKeyTextBox;
    private readonly Label _newApiKeyHelpLabel;
    private readonly ComboBox _providerComboBox;
    private readonly TextBox _baseUrlTextBox;
    private readonly TextBox _pathTextBox;
    private readonly TextBox _modelTextBox;
    private readonly TextBox _timeoutTextBox;
    private readonly TextBox _maxInputCharactersTextBox;
    private readonly Label _httpRefererLabel;
    private readonly TextBox _httpRefererTextBox;
    private readonly Label _httpRefererHelpLabel;
    private readonly Label _xTitleLabel;
    private readonly TextBox _xTitleTextBox;
    private readonly Label _xTitleHelpLabel;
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
        Dock = DockStyle.Fill;
        Padding = new Padding(8);
        BackColor = SystemColors.Window;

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
        _storedApiKeyHelpLabel = CreateHelpLabel();
        _newApiKeyTextBox = CreateTextBox();
        _newApiKeyTextBox.UseSystemPasswordChar = true;
        _newApiKeyHelpLabel = CreateHelpLabel();
        _providerComboBox = new ComboBox
        {
            Dock = DockStyle.Top,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Margin = new Padding(0, 0, 0, 8),
        };
        _providerComboBox.Items.AddRange(Enum.GetNames(typeof(AiProviderType)));
        _providerComboBox.SelectedIndexChanged += HandleProviderSelectionChanged;

        _baseUrlTextBox = CreateTextBox();
        _pathTextBox = CreateTextBox();
        _modelTextBox = CreateTextBox();
        _timeoutTextBox = CreateTextBox();
        _maxInputCharactersTextBox = CreateTextBox();
        _httpRefererLabel = CreateFieldLabel("HTTP-Referer");
        _httpRefererTextBox = CreateTextBox();
        _httpRefererHelpLabel = CreateHelpLabel();
        _xTitleLabel = CreateFieldLabel("X-Title");
        _xTitleTextBox = CreateTextBox();
        _xTitleHelpLabel = CreateHelpLabel();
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

        AddRow(formLayout, 0, "Provider", WrapWithHelpText(_providerComboBox, CreateHelpLabel("Choose OpenRouter or Local. Local expects an already running OpenAI-compatible server.")));
        AddRow(formLayout, 1, "Stored API Key", WrapWithHelpText(_storedApiKeyValueLabel, _storedApiKeyHelpLabel));
        AddRow(formLayout, 2, "New API Key", WrapWithHelpText(_newApiKeyTextBox, _newApiKeyHelpLabel));
        AddRow(formLayout, 3, "Base URL", WrapWithHelpText(_baseUrlTextBox, CreateHelpLabel("Examples: https://openrouter.ai/api/v1 or http://127.0.0.1:1234/v1")));
        AddRow(formLayout, 4, "Chat Path", WrapWithHelpText(_pathTextBox, CreateHelpLabel("Usually /chat/completions for both OpenRouter and Local OpenAI-compatible servers.")));
        AddRow(formLayout, 5, "Model Name", WrapWithHelpText(_modelTextBox, CreateHelpLabel("Examples: openai/gpt-4.1-mini or unsloth/gemma-4-E4B-it-GGUF")));
        AddRow(formLayout, 6, "Timeout Seconds", _timeoutTextBox);
        AddRow(formLayout, 7, "Max Input Chars", _maxInputCharactersTextBox);
        AddRow(formLayout, 8, _httpRefererLabel, WrapWithHelpText(_httpRefererTextBox, _httpRefererHelpLabel));
        AddRow(formLayout, 9, _xTitleLabel, WrapWithHelpText(_xTitleTextBox, _xTitleHelpLabel));
        AddRow(formLayout, 10, "Default Mode", _defaultModeComboBox);
        AddRow(formLayout, 11, "Temperature", _temperatureTextBox);
        AddRow(formLayout, 12, "Top P", _topPTextBox);
        AddRow(formLayout, 13, "Max Tokens", WrapWithHelpText(_maxTokensTextBox, CreateHelpLabel("Use 0 to leave max tokens unspecified.")));
        AddRow(
            formLayout,
            14,
            "Debug Logging",
            WrapWithHelpText(
                _debugLoggingCheckBox,
                CreateHelpLabel("Disabled by default. When enabled for local troubleshooting, logs may include truncated document text, prompts, and AI responses.")));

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
            Provider = ParseProvider(),
            BaseUrl = _baseUrlTextBox.Text,
            ChatCompletionsPath = _pathTextBox.Text,
            ModelName = _modelTextBox.Text,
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
        _loadedSettings = settings.Clone();
        _providerComboBox.SelectedItem = settings.Provider.ToString();
        _newApiKeyTextBox.Text = string.Empty;
        _baseUrlTextBox.Text = settings.BaseUrl;
        _pathTextBox.Text = settings.ChatCompletionsPath;
        _modelTextBox.Text = settings.ModelName;
        _timeoutTextBox.Text = settings.TimeoutSeconds.ToString(CultureInfo.InvariantCulture);
        _maxInputCharactersTextBox.Text = settings.MaxInputCharacters.ToString(CultureInfo.InvariantCulture);
        _httpRefererTextBox.Text = settings.HttpReferer;
        _xTitleTextBox.Text = settings.XTitle;
        _defaultModeComboBox.SelectedItem = settings.DefaultMode.ToString();
        _temperatureTextBox.Text = settings.Temperature.ToString("0.###", CultureInfo.InvariantCulture);
        _topPTextBox.Text = settings.TopP.ToString("0.###", CultureInfo.InvariantCulture);
        _maxTokensTextBox.Text = settings.MaxTokens.ToString(CultureInfo.InvariantCulture);
        _debugLoggingCheckBox.Checked = settings.DebugLoggingEnabled;
        UpdateProviderFieldState(settings.Provider);
    }

    public void FocusPrimaryField()
    {
        _providerComboBox.Focus();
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

    private void HandleProviderSelectionChanged(object? sender, EventArgs e)
    {
        UpdateProviderFieldState(ParseProvider());
    }

    private void UpdateProviderFieldState(AiProviderType provider)
    {
        ApplyStoredApiKeyDisplay(provider);
        bool usingOpenRouter = provider == AiProviderType.OpenRouter;
        _storedApiKeyHelpLabel.Text = usingOpenRouter
            ? "The OpenRouter API key is stored separately using Windows user-scoped protection."
            : "The Local provider API key is optional and stored separately using Windows user-scoped protection.";
        _newApiKeyHelpLabel.Text = usingOpenRouter
            ? "Leave blank to keep the existing stored OpenRouter key. Enter a new value to replace it."
            : "Leave blank to keep the existing stored Local key. Enter a new value only if your local server requires bearer authentication.";
        _httpRefererLabel.Enabled = usingOpenRouter;
        _httpRefererTextBox.Enabled = usingOpenRouter;
        _httpRefererHelpLabel.Enabled = usingOpenRouter;
        _httpRefererHelpLabel.Text = usingOpenRouter
            ? "Optional OpenRouter application-identification header."
            : "Used only for OpenRouter. This field is ignored in Local mode.";
        _xTitleLabel.Enabled = usingOpenRouter;
        _xTitleTextBox.Enabled = usingOpenRouter;
        _xTitleHelpLabel.Enabled = usingOpenRouter;
        _xTitleHelpLabel.Text = usingOpenRouter
            ? "Optional OpenRouter application-identification header."
            : "Used only for OpenRouter. This field is ignored in Local mode.";
    }

    private void ApplyStoredApiKeyDisplay(AiProviderType provider)
    {
        bool hasStoredApiKey = provider == AiProviderType.Local
            ? _loadedSettings.HasLocalStoredApiKey
            : _loadedSettings.HasOpenRouterStoredApiKey;
        string maskedApiKey = provider == AiProviderType.Local
            ? _loadedSettings.MaskedLocalApiKey
            : _loadedSettings.MaskedOpenRouterApiKey;

        _storedApiKeyValueLabel.Text = hasStoredApiKey
            ? maskedApiKey
            : "Not configured";
        _storedApiKeyValueLabel.Tag = hasStoredApiKey;
    }

    private AiPromptMode ParsePromptMode()
    {
        string value = _defaultModeComboBox.SelectedItem as string ?? AiPromptMode.ImproveWriting.ToString();
        return Enum.TryParse(value, out AiPromptMode mode)
            ? mode
            : AiPromptMode.ImproveWriting;
    }

    private AiProviderType ParseProvider()
    {
        string value = _providerComboBox.SelectedItem as string ?? AiProviderType.OpenRouter.ToString();
        return Enum.TryParse(value, out AiProviderType provider)
            ? provider
            : AiProviderType.OpenRouter;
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

    private static Control WrapWithHelpText(Control control, Label helpLabel)
    {
        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 1,
            Margin = new Padding(0),
        };
        panel.Controls.Add(control, 0, 0);
        panel.Controls.Add(helpLabel, 0, 1);
        return panel;
    }

    private static Label CreateHelpLabel(string text = "")
    {
        return new Label
        {
            Text = text,
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 2, 0, 8),
            MaximumSize = new Size(340, 0),
        };
    }

    private static void AddRow(TableLayoutPanel layout, int rowIndex, string labelText, Control control)
    {
        AddRow(layout, rowIndex, CreateFieldLabel(labelText), control);
    }

    private static void AddRow(TableLayoutPanel layout, int rowIndex, Label label, Control control)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.Controls.Add(label, 0, rowIndex);
        layout.Controls.Add(control, 1, rowIndex);
    }

    private static Label CreateFieldLabel(string labelText)
    {
        return new Label
        {
            Text = labelText,
            AutoSize = true,
            Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
            Margin = new Padding(0, 4, 12, 8),
        };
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

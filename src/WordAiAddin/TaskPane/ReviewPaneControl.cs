using System;
using System.Drawing;
using System.Windows.Forms;
using WordAiAddin.Models;

namespace WordAiAddin.TaskPane;

public sealed class ReviewPaneControl : UserControl
{
    private readonly Label _actionValueLabel;
    private readonly Label _modelValueLabel;
    private readonly Label _documentValueLabel;
    private readonly Label _scopeValueLabel;
    private readonly Label _updatedValueLabel;
    private readonly Label _privacyNoticeLabel;
    private readonly ProgressBar _requestProgressBar;
    private readonly Label _statusValueLabel;
    private readonly Label _contextValueLabel;
    private readonly TextBox _sourceTextBox;
    private readonly TextBox _generatedTextBox;
    private readonly Button _startImproveWritingButton;
    private readonly Button _replaceSelectionButton;
    private readonly Button _insertBelowButton;
    private readonly Button _copyButton;
    private readonly Button _openNewDocumentButton;
    private readonly Button _retryButton;
    private readonly Button _cancelButton;
    private ReviewSessionState _state = new ReviewSessionState();

    public ReviewPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        Dock = DockStyle.Fill;
        BackColor = SystemColors.Window;
        Padding = new Padding(0);

        var scrollPanel = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            Padding = new Padding(10),
            BackColor = SystemColors.Window,
        };

        var rootLayout = new TableLayoutPanel
        {
            ColumnCount = 1,
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            GrowStyle = TableLayoutPanelGrowStyle.AddRows,
            BackColor = SystemColors.Window,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        rootLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        Panel privacyPanel = CreateBannerPanel(Color.FromArgb(243, 248, 255));
        _privacyNoticeLabel = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Text = "Only the selected text for the current request is sent to your configured OpenRouter model. Review the result before applying changes.",
            Margin = new Padding(0),
        };
        privacyPanel.Controls.Add(_privacyNoticeLabel);

        var summaryPanel = new TableLayoutPanel
        {
            ColumnCount = 2,
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(0, 0, 0, 8),
            Margin = new Padding(0),
        };
        summaryPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        summaryPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        _actionValueLabel = CreateValueLabel();
        _modelValueLabel = CreateValueLabel();
        _documentValueLabel = CreateValueLabel();
        _scopeValueLabel = CreateValueLabel();
        _updatedValueLabel = CreateValueLabel();

        AddSummaryRow(summaryPanel, 0, "Action:", _actionValueLabel);
        AddSummaryRow(summaryPanel, 1, "Model:", _modelValueLabel);
        AddSummaryRow(summaryPanel, 2, "Document:", _documentValueLabel);
        AddSummaryRow(summaryPanel, 3, "Scope:", _scopeValueLabel);
        AddSummaryRow(summaryPanel, 4, "Updated:", _updatedValueLabel);

        Panel activityPanel = CreateBannerPanel(Color.FromArgb(247, 249, 252));
        var activityLayout = new TableLayoutPanel
        {
            ColumnCount = 1,
            RowCount = 2,
            Dock = DockStyle.Fill,
            AutoSize = true,
            Margin = new Padding(0),
        };
        activityLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        activityLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        _statusValueLabel = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Margin = new Padding(0, 0, 0, 6),
            Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
        };
        _requestProgressBar = new ProgressBar
        {
            Dock = DockStyle.Top,
            Height = 10,
            Style = ProgressBarStyle.Marquee,
            MarqueeAnimationSpeed = 28,
            Visible = false,
            Margin = new Padding(0),
        };

        activityLayout.Controls.Add(_statusValueLabel, 0, 0);
        activityLayout.Controls.Add(_requestProgressBar, 0, 1);
        activityPanel.Controls.Add(activityLayout);

        _sourceTextBox = CreateReadOnlyTextBox("Select text in Word to preview it here before running Improve Writing.");
        GroupBox sourceGroup = CreateGroup("Source Text", _sourceTextBox, 170);

        _generatedTextBox = CreateReadOnlyTextBox("Generated AI output will appear here after you run an AI command.");
        GroupBox generatedGroup = CreateGroup("Generated Text", _generatedTextBox, 190);

        Panel contextPanel = CreateBannerPanel(Color.FromArgb(252, 252, 252));
        _contextValueLabel = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Margin = new Padding(0),
        };
        contextPanel.Controls.Add(_contextValueLabel);

        var buttonGrid = new TableLayoutPanel
        {
            ColumnCount = 1,
            RowCount = 7,
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(0, 2, 0, 0),
            Margin = new Padding(0),
        };
        buttonGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        _startImproveWritingButton = CreateActionButton("Improve Writing", HandleStartImproveWritingClick);
        _replaceSelectionButton = CreateActionButton("Replace Selection", HandleReplaceSelectionClick);
        _insertBelowButton = CreateActionButton("Insert Below", HandleInsertBelowClick);
        _copyButton = CreateActionButton("Copy", HandleCopyClick);
        _openNewDocumentButton = CreateActionButton("Open In New Document", HandleOpenNewDocumentClick);
        _retryButton = CreateActionButton("Retry", HandleRetryClick);
        _cancelButton = CreateActionButton("Cancel Request", HandleCancelClick);

        buttonGrid.Controls.Add(_startImproveWritingButton, 0, 0);
        buttonGrid.Controls.Add(_replaceSelectionButton, 0, 1);
        buttonGrid.Controls.Add(_insertBelowButton, 0, 2);
        buttonGrid.Controls.Add(_copyButton, 0, 3);
        buttonGrid.Controls.Add(_openNewDocumentButton, 0, 4);
        buttonGrid.Controls.Add(_retryButton, 0, 5);
        buttonGrid.Controls.Add(_cancelButton, 0, 6);

        rootLayout.Controls.Add(privacyPanel, 0, 0);
        rootLayout.Controls.Add(summaryPanel, 0, 1);
        rootLayout.Controls.Add(activityPanel, 0, 2);
        rootLayout.Controls.Add(sourceGroup, 0, 3);
        rootLayout.Controls.Add(generatedGroup, 0, 4);
        rootLayout.Controls.Add(contextPanel, 0, 5);
        rootLayout.Controls.Add(buttonGrid, 0, 6);

        scrollPanel.Controls.Add(rootLayout);
        Controls.Add(scrollPanel);
        LoadPlaceholderContent();
    }

    public event EventHandler? StartImproveWritingRequested;

    public event EventHandler? ReplaceSelectionRequested;

    public event EventHandler? InsertBelowRequested;

    public event EventHandler? CopyRequested;

    public event EventHandler? OpenInNewDocumentRequested;

    public event EventHandler? RetryRequested;

    public event EventHandler? CancelRequested;

    public void LoadPlaceholderContent()
    {
        LoadState(new ReviewSessionState
        {
            ActionName = "Review Result",
            ModelName = "Pending OpenRouter integration",
            SourcePreview = "Select text in Word to preview it here before running Improve Writing.",
            GeneratedPreview = "Generated AI output will appear here after you run an AI command.",
            StatusMessage = "Pane ready. Select text in Word or run an AI command from the ribbon.",
            ContextMessage = "The Source Text area updates from the current selection while no generated result is active in this pane.",
            SourceDocumentName = "No document context captured yet",
            SourceScopeLabel = "Waiting for a selection",
            LastUpdatedLabel = "Session start",
            HasGeneratedResult = false,
            CanRetry = false,
            CanCancel = false,
            CanApplyToSourceContext = false,
            IsBusy = false,
        });
    }

    public void LoadState(ReviewSessionState state)
    {
        _state = CloneState(state);
        SetActionName(_state.ActionName);
        SetModelName(_state.ModelName);
        SetSourceDocumentName(_state.SourceDocumentName);
        SetScopeLabel(_state.SourceScopeLabel);
        SetLastUpdatedLabel(_state.LastUpdatedLabel);
        SetSourcePreview(_state.SourcePreview);
        SetGeneratedPreview(_state.GeneratedPreview);
        SetStatus(_state.StatusMessage);
        SetContextMessage(_state.ContextMessage);
        UpdatePrimaryActionButton();
        UpdateApplyActionButtonLabels();
        UpdateVisualState();
        UpdateActionButtons();
    }

    public void SetActionName(string text)
    {
        _actionValueLabel.Text = Fallback(text, "Review Result");
    }

    public void SetModelName(string text)
    {
        _modelValueLabel.Text = Fallback(text, "No model used yet");
    }

    public void SetSourceDocumentName(string text)
    {
        _documentValueLabel.Text = Fallback(text, "No document context captured yet");
    }

    public void SetScopeLabel(string text)
    {
        _scopeValueLabel.Text = Fallback(text, "Waiting for a selection");
    }

    public void SetLastUpdatedLabel(string text)
    {
        _updatedValueLabel.Text = Fallback(text, "Not updated yet");
    }

    public void SetSourcePreview(string text)
    {
        _sourceTextBox.Text = string.IsNullOrWhiteSpace(text)
            ? "No source text is available for preview."
            : text;
    }

    public void SetGeneratedPreview(string text)
    {
        _generatedTextBox.Text = string.IsNullOrWhiteSpace(text)
            ? "No generated text is available yet."
            : text;
    }

    public void SetStatus(string text)
    {
        _statusValueLabel.Text = Fallback(text, "Pane ready.");
    }

    public void SetContextMessage(string text)
    {
        _contextValueLabel.Text = Fallback(text, "Preview before applying changes.");
    }

    public void FocusGeneratedPreview()
    {
        _generatedTextBox.Focus();
    }

    public ReviewPaneButtonState CaptureButtonState()
    {
        return new ReviewPaneButtonState
        {
            ReplaceSelectionEnabled = _replaceSelectionButton.Enabled,
            InsertBelowEnabled = _insertBelowButton.Enabled,
            CopyEnabled = _copyButton.Enabled,
            OpenInNewDocumentEnabled = _openNewDocumentButton.Enabled,
            RetryEnabled = _retryButton.Enabled,
            CancelEnabled = _cancelButton.Enabled,
        };
    }


    private void HandleStartImproveWritingClick(object? sender, EventArgs e)
    {
        StartImproveWritingRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleReplaceSelectionClick(object? sender, EventArgs e)
    {
        ReplaceSelectionRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleInsertBelowClick(object? sender, EventArgs e)
    {
        InsertBelowRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleCopyClick(object? sender, EventArgs e)
    {
        CopyRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleOpenNewDocumentClick(object? sender, EventArgs e)
    {
        OpenInNewDocumentRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleRetryClick(object? sender, EventArgs e)
    {
        RetryRequested?.Invoke(this, EventArgs.Empty);
    }

    private void HandleCancelClick(object? sender, EventArgs e)
    {
        CancelRequested?.Invoke(this, EventArgs.Empty);
    }

    private void UpdateVisualState()
    {
        _requestProgressBar.Visible = _state.IsBusy;

        if (_state.IsBusy)
        {
            _statusValueLabel.ForeColor = Color.FromArgb(0, 96, 160);
            _contextValueLabel.ForeColor = SystemColors.ControlText;
            return;
        }

        if (_state.HasGeneratedResult)
        {
            _statusValueLabel.ForeColor = Color.FromArgb(24, 110, 52);
        }
        else if (!string.IsNullOrWhiteSpace(_state.LastErrorCode))
        {
            _statusValueLabel.ForeColor = Color.FromArgb(166, 42, 42);
        }
        else
        {
            _statusValueLabel.ForeColor = SystemColors.ControlText;
        }

        _contextValueLabel.ForeColor = _state.CanApplyToSourceContext || !_state.HasGeneratedResult
            ? SystemColors.ControlText
            : Color.FromArgb(166, 90, 0);
    }

    private void UpdateActionButtons()
    {
        bool actionsEnabled = !_state.IsBusy;
        bool showPrimaryRequestButton = !_state.IsBusy && !_state.HasGeneratedResult && !_state.CanRetry;
        bool canStartImproveWriting = showPrimaryRequestButton && _state.SourceContext != null && _state.SourceContext.HasSelection;
        bool canApplyToSelection = _state.HasGeneratedResult && _state.CanApplyToSourceContext;

        _startImproveWritingButton.Visible = showPrimaryRequestButton;
        _startImproveWritingButton.Enabled = canStartImproveWriting;
        _replaceSelectionButton.Enabled = actionsEnabled && canApplyToSelection;
        _insertBelowButton.Enabled = actionsEnabled && canApplyToSelection;
        _copyButton.Enabled = actionsEnabled && _state.HasGeneratedResult;
        _openNewDocumentButton.Enabled = actionsEnabled && _state.HasGeneratedResult;
        _retryButton.Enabled = actionsEnabled && _state.CanRetry;
        _cancelButton.Enabled = _state.IsBusy && _state.CanCancel;
    }

    private void UpdatePrimaryActionButton()
    {
        _startImproveWritingButton.Text = ResolvePrimaryActionButtonText();
    }

    private void UpdateApplyActionButtonLabels()
    {
        if (_state.UsesEquationWorkflow)
        {
            _replaceSelectionButton.Text = "Replace Selection With Equation";
            _insertBelowButton.Text = "Insert Equation Below";
            return;
        }

        _replaceSelectionButton.Text = "Replace Selection";
        _insertBelowButton.Text = "Insert Below";
    }

    private string ResolvePrimaryActionButtonText()
    {
        string actionName = _state.PromptMode == AiPromptMode.ImproveWriting && string.Equals(_state.ActionName, "Review Result", StringComparison.Ordinal)
            ? "Improve Writing"
            : Fallback(_state.ActionName, "Improve Writing");

        return "Run " + actionName;
    }

    private static ReviewSessionState CloneState(ReviewSessionState state)
    {
        return new ReviewSessionState
        {
            PromptMode = state.PromptMode,
            ActionName = state.ActionName,
            ModelName = state.ModelName,
            SourcePreview = state.SourcePreview,
            GeneratedPreview = state.GeneratedPreview,
            StatusMessage = state.StatusMessage,
            ContextMessage = state.ContextMessage,
            SourceDocumentName = state.SourceDocumentName,
            SourceScopeLabel = state.SourceScopeLabel,
            LastUpdatedLabel = state.LastUpdatedLabel,
            CustomInstruction = state.CustomInstruction,
            LastErrorCode = state.LastErrorCode,
            IsBusy = state.IsBusy,
            HasGeneratedResult = state.HasGeneratedResult,
            CanRetry = state.CanRetry,
            CanCancel = state.CanCancel,
            CanApplyToSourceContext = state.CanApplyToSourceContext,
            UsesEquationWorkflow = state.UsesEquationWorkflow,
            SourceContext = state.SourceContext,
        };
    }

    private static Button CreateActionButton(string text, EventHandler clickHandler)
    {
        var button = new Button
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Text = text,
            Margin = new Padding(0, 0, 0, 8),
            Padding = new Padding(8, 6, 8, 6),
            MinimumSize = new Size(0, 34),
        };
        button.Click += clickHandler;
        return button;
    }

    private static GroupBox CreateGroup(string title, Control content, int minimumHeight)
    {
        var group = new GroupBox
        {
            Text = title,
            Dock = DockStyle.Top,
            Height = minimumHeight,
            MinimumSize = new Size(0, minimumHeight),
            Padding = new Padding(8),
            Margin = new Padding(0, 0, 0, 8),
        };
        group.Controls.Add(content);
        return group;
    }

    private static Panel CreateBannerPanel(Color backColor)
    {
        return new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(10, 8, 10, 8),
            Margin = new Padding(0, 0, 0, 8),
            BackColor = backColor,
            BorderStyle = BorderStyle.FixedSingle,
        };
    }

    private static TextBox CreateReadOnlyTextBox(string placeholder)
    {
        return new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            WordWrap = true,
            Dock = DockStyle.Fill,
            Text = placeholder,
            BackColor = SystemColors.Window,
            BorderStyle = BorderStyle.FixedSingle,
        };
    }

    private static void AddSummaryRow(TableLayoutPanel panel, int rowIndex, string labelText, Label valueLabel)
    {
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var label = new Label
        {
            Text = labelText,
            AutoSize = true,
            Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
            Margin = new Padding(0, 2, 8, 4),
        };

        panel.Controls.Add(label, 0, rowIndex);
        panel.Controls.Add(valueLabel, 1, rowIndex);
    }

    private static Label CreateValueLabel()
    {
        return new Label
        {
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Margin = new Padding(0, 2, 0, 4),
        };
    }

    private static string Fallback(string text, string fallback)
    {
        return string.IsNullOrWhiteSpace(text) ? fallback : text;
    }
}












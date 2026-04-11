using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using WordAiAddin.Models;
using WordAiAddin.TaskPane;

namespace WordAiAddin.Services;

public sealed class RibbonCommandService
{
    private const string DialogTitle = "AI Writing Assistant";
    private readonly LoggingService _loggingService;
    private readonly TaskPaneManagerService _taskPaneManagerService;
    private readonly WordDocumentService _wordDocumentService;
    private readonly SettingsService _settingsService;
    private readonly ChatCompletionService _chatCompletionService;
    private readonly PromptBuilderService _promptBuilderService;
    private readonly EquationService _equationService;
    private readonly object _requestSyncRoot = new object();
    private CancellationTokenSource? _activeRequestCancellation;
    private int _requestInProgress;

    public RibbonCommandService(
        LoggingService loggingService,
        TaskPaneManagerService taskPaneManagerService,
        WordDocumentService wordDocumentService,
        SettingsService settingsService,
        ChatCompletionService chatCompletionService,
        PromptBuilderService promptBuilderService,
        EquationService equationService)
    {
        _loggingService = loggingService;
        _taskPaneManagerService = taskPaneManagerService;
        _wordDocumentService = wordDocumentService;
        _settingsService = settingsService;
        _chatCompletionService = chatCompletionService;
        _promptBuilderService = promptBuilderService;
        _equationService = equationService;
    }

    public bool IsRequestInProgress => Interlocked.CompareExchange(ref _requestInProgress, 0, 0) != 0;

    public void ShowImproveWriting()
    {
        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.ImproveWriting));
    }

    public void ShowAcademicRewrite()
    {
        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.AcademicRewrite));
    }

    public void ShowShorten()
    {
        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.Shorten));
    }

    public void ShowExpand()
    {
        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.Expand));
    }

    public void ShowGrammarFix()
    {
        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.GrammarFix));
    }

    public void ShowCustomPrompt()
    {
        using var dialog = new CustomPromptDialog();
        DialogResult result = dialog.ShowDialog();
        if (result != DialogResult.OK)
        {
            _loggingService.LogInfo("Custom Prompt request cancelled before submission.");
            return;
        }

        ShowRequestStartResult(BeginPromptModeRequest(AiPromptMode.CustomPrompt, dialog.InstructionText));
    }

    public OperationResult BeginPromptModeRequest(AiPromptMode promptMode, string customInstruction = "", bool interactiveScopePrompt = true)
    {
        OperationResult gateResult = TryEnterRequestGate();
        if (!gateResult.Success)
        {
            return gateResult;
        }

        OperationResult<RequestExecutionContext> prepareResult = PrepareRequestFromActiveDocument(promptMode, customInstruction, interactiveScopePrompt);
        if (!prepareResult.Success || prepareResult.Data == null)
        {
            ExitRequestGate(null);
            return CreateFailure(prepareResult.Message);
        }

        return StartPreparedRequest(prepareResult.Data);
    }

    public OperationResult BeginInsertAiEquationRequest()
    {
        OperationResult gateResult = TryEnterRequestGate();
        if (!gateResult.Success)
        {
            return gateResult;
        }

        OperationResult<EquationRequestExecutionContext> prepareResult = PrepareEquationRequestFromActiveSelection();
        if (!prepareResult.Success || prepareResult.Data == null)
        {
            ExitRequestGate(null);
            return CreateFailure(prepareResult.Message);
        }

        return StartPreparedEquationRequest(prepareResult.Data);
    }

    public OperationResult RetryReviewState(ReviewSessionState state)
    {
        OperationResult gateResult = TryEnterRequestGate();
        if (!gateResult.Success)
        {
            return gateResult;
        }

        if (state.UsesEquationWorkflow)
        {
            OperationResult<EquationRequestExecutionContext> equationPrepareResult = PrepareEquationRequestFromReviewState(state);
            if (!equationPrepareResult.Success || equationPrepareResult.Data == null)
            {
                ExitRequestGate(null);
                return CreateFailure(equationPrepareResult.Message);
            }

            return StartPreparedEquationRequest(equationPrepareResult.Data);
        }

        OperationResult<RequestExecutionContext> prepareResult = PrepareRequestFromReviewState(state);
        if (!prepareResult.Success || prepareResult.Data == null)
        {
            ExitRequestGate(null);
            return CreateFailure(prepareResult.Message);
        }

        return StartPreparedRequest(prepareResult.Data);
    }

    public OperationResult CancelActiveRequest()
    {
        lock (_requestSyncRoot)
        {
            if (_activeRequestCancellation == null || _activeRequestCancellation.IsCancellationRequested)
            {
                return CreateFailure("There is no AI request in progress.");
            }

            _activeRequestCancellation.Cancel();
        }

        _loggingService.LogInfo("Active AI request cancellation requested.");
        return CreateSuccess("Cancelling the active AI request...");
    }

    public Task RunImproveWritingAsync()
    {
        return RunPromptModeAsync(AiPromptMode.ImproveWriting);
    }

    public Task RunInsertAiEquationAsync()
    {
        return RunInsertAiEquationAsyncCore();
    }

    public async Task RunPromptModeAsync(AiPromptMode promptMode, string customInstruction = "")
    {
        OperationResult gateResult = TryEnterRequestGate();
        if (!gateResult.Success)
        {
            _loggingService.LogInfo("Prompt-mode request skipped: " + gateResult.Message);
            return;
        }

        CancellationTokenSource? requestCancellation = null;
        try
        {
            OperationResult<RequestExecutionContext> prepareResult = PrepareRequestFromActiveDocument(promptMode, customInstruction, false);
            if (!prepareResult.Success || prepareResult.Data == null)
            {
                _loggingService.LogInfo("Prompt-mode request blocked: " + prepareResult.Message);
                return;
            }

            requestCancellation = RegisterActiveRequestCancellation();
            await ExecutePreparedRequestAsync(prepareResult.Data, requestCancellation.Token).ConfigureAwait(false);
        }
        finally
        {
            ExitRequestGate(requestCancellation);
        }
    }

    public void ShowReviewPane()
    {
        _loggingService.LogInfo("Ribbon command executed: Review Result");

        OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
        if (!contextResult.Success || contextResult.Data == null)
        {
            ShowWarning(contextResult.Message);
            return;
        }

        OperationResult result = _taskPaneManagerService.ShowOrFocusReviewPane(contextResult.Data);
        if (!result.Success)
        {
            ShowWarning(result.Message);
        }
    }

    public void ShowSettingsPane()
    {
        _loggingService.LogInfo("Ribbon command executed: Settings");

        OperationResult result = _taskPaneManagerService.ShowOrFocusSettingsPane();
        if (!result.Success)
        {
            ShowWarning(result.Message);
        }
    }

    public void ShowInsertAiEquation()
    {
        ShowRequestStartResult(BeginInsertAiEquationRequest());
    }

    public void ShowConvertSelectedTextToEquation()
    {
        _loggingService.LogInfo("Ribbon command executed: Convert Selected Text to Equation");

        OperationResult result = _equationService.ConvertActiveSelectionToEquation();
        if (result.Success)
        {
            ShowInformation(result.Message);
            return;
        }

        ShowWarning(result.Message);
    }

    private OperationResult StartPreparedRequest(RequestExecutionContext requestContext)
    {
        CancellationTokenSource requestCancellation = RegisterActiveRequestCancellation();
        _ = ExecutePreparedRequestSafelyAsync(requestContext, requestCancellation);
        return CreateSuccess(requestContext.ActionName + " started.");
    }

    private OperationResult StartPreparedEquationRequest(EquationRequestExecutionContext requestContext)
    {
        CancellationTokenSource requestCancellation = RegisterActiveRequestCancellation();
        _ = ExecutePreparedEquationRequestSafelyAsync(requestContext, requestCancellation);
        return CreateSuccess(requestContext.ActionName + " started.");
    }
    private async Task ExecutePreparedRequestSafelyAsync(RequestExecutionContext requestContext, CancellationTokenSource requestCancellation)
    {
        try
        {
            await ExecutePreparedRequestAsync(requestContext, requestCancellation.Token).ConfigureAwait(false);
        }
        finally
        {
            ExitRequestGate(requestCancellation);
        }
    }

    private async Task ExecutePreparedEquationRequestSafelyAsync(EquationRequestExecutionContext requestContext, CancellationTokenSource requestCancellation)
    {
        try
        {
            await ExecutePreparedEquationRequestAsync(requestContext, requestCancellation.Token).ConfigureAwait(false);
        }
        finally
        {
            ExitRequestGate(requestCancellation);
        }
    }

    private async Task ExecutePreparedRequestAsync(RequestExecutionContext requestContext, CancellationToken cancellationToken)
    {
        Stopwatch duration = Stopwatch.StartNew();
        _loggingService.LogInfo("Ribbon command executed: " + requestContext.ActionName);
        _loggingService.LogAiRequestStarted(
            requestContext.ActionName,
            requestContext.ScopeName,
            requestContext.Settings.DefaultModel,
            requestContext.SourceText.Length,
            requestContext.Prompt.SystemPrompt.Length,
            requestContext.Prompt.UserPrompt.Length,
            requestContext.SourceText,
            requestContext.Prompt.UserPrompt);

        try
        {
            OperationResult pendingPaneResult = _taskPaneManagerService.ShowOrFocusReviewPane(CreatePendingReviewState(requestContext));
            if (!pendingPaneResult.Success)
            {
                _loggingService.LogError(requestContext.ActionName + " could not show the pending review pane: " + pendingPaneResult.Message);
            }

            AiResult aiResult = await _chatCompletionService.SendChatCompletionAsync(
                requestContext.Settings,
                requestContext.ApiKey,
                requestContext.Prompt.SystemPrompt,
                requestContext.Prompt.UserPrompt,
                cancellationToken).ConfigureAwait(false);

            duration.Stop();
            _loggingService.LogInfo(requestContext.ActionName + " request completed. Success=" + aiResult.Success + "; ErrorCode=" + aiResult.ErrorCode + ".");
            _loggingService.LogAiRequestCompleted(requestContext.ActionName, requestContext.ScopeName, requestContext.Settings.DefaultModel, duration.Elapsed, aiResult);

            ReviewSessionState completedState = aiResult.Success
                ? CreateSuccessReviewState(requestContext, aiResult)
                : CreateFailureReviewState(requestContext, aiResult);

            OperationResult reviewPaneResult = _taskPaneManagerService.ShowOrFocusReviewPane(completedState);
            if (!reviewPaneResult.Success)
            {
                _loggingService.LogError(requestContext.ActionName + " completed, but the review pane could not be updated: " + reviewPaneResult.Message);
                return;
            }

            _loggingService.LogInfo(requestContext.ActionName + " review pane updated with the latest AI result.");
        }
        catch (Exception exception)
        {
            if (duration.IsRunning)
            {
                duration.Stop();
            }

            _loggingService.LogError(requestContext.ActionName + " failed unexpectedly during the request pipeline.", exception);

            var failedResult = new AiResult
            {
                Success = false,
                ErrorCode = "unexpected_error",
                ErrorMessage = "The AI request failed unexpectedly. See the local logs for details.",
                ModelUsed = requestContext.Settings.DefaultModel,
            };

            _loggingService.LogAiRequestCompleted(requestContext.ActionName, requestContext.ScopeName, requestContext.Settings.DefaultModel, duration.Elapsed, failedResult);
            _taskPaneManagerService.ShowOrFocusReviewPane(CreateFailureReviewState(requestContext, failedResult));
        }
    }

    private async Task ExecutePreparedEquationRequestAsync(EquationRequestExecutionContext requestContext, CancellationToken cancellationToken)
    {
        Stopwatch duration = Stopwatch.StartNew();
        string userPrompt = _equationService.BuildEquationUserPrompt(requestContext.SourceText);
        _loggingService.LogInfo("Ribbon command executed: " + requestContext.ActionName);
        _loggingService.LogAiRequestStarted(
            requestContext.ActionName,
            requestContext.ScopeName,
            requestContext.Settings.DefaultModel,
            requestContext.SourceText.Length,
            0,
            userPrompt.Length,
            requestContext.SourceText,
            userPrompt);

        try
        {
            OperationResult pendingPaneResult = _taskPaneManagerService.ShowOrFocusReviewPane(CreatePendingEquationReviewState(requestContext));
            if (!pendingPaneResult.Success)
            {
                _loggingService.LogError(requestContext.ActionName + " could not show the pending review pane: " + pendingPaneResult.Message);
            }

            AiResult aiResult = await _equationService.GenerateEquationFromSelectionAsync(
                requestContext.Settings,
                requestContext.ApiKey,
                requestContext.SourceText,
                cancellationToken).ConfigureAwait(false);

            duration.Stop();
            _loggingService.LogAiRequestCompleted(requestContext.ActionName, requestContext.ScopeName, requestContext.Settings.DefaultModel, duration.Elapsed, aiResult);

            ReviewSessionState completedState = aiResult.Success
                ? CreateSuccessEquationReviewState(requestContext, aiResult)
                : CreateFailureEquationReviewState(requestContext, aiResult);

            OperationResult reviewPaneResult = _taskPaneManagerService.ShowOrFocusReviewPane(completedState);
            if (!reviewPaneResult.Success)
            {
                _loggingService.LogError(requestContext.ActionName + " completed, but the review pane could not be updated: " + reviewPaneResult.Message);
                return;
            }

            _loggingService.LogInfo(requestContext.ActionName + " review pane updated with the latest equation suggestion.");
        }
        catch (Exception exception)
        {
            if (duration.IsRunning)
            {
                duration.Stop();
            }

            _loggingService.LogError(requestContext.ActionName + " failed unexpectedly during the equation request pipeline.", exception);

            var failedResult = new AiResult
            {
                Success = false,
                ErrorCode = "unexpected_error",
                ErrorMessage = "The equation conversion failed unexpectedly. See the local logs for details.",
                ModelUsed = requestContext.Settings.DefaultModel,
            };

            _loggingService.LogAiRequestCompleted(requestContext.ActionName, requestContext.ScopeName, requestContext.Settings.DefaultModel, duration.Elapsed, failedResult);
            _taskPaneManagerService.ShowOrFocusReviewPane(CreateFailureEquationReviewState(requestContext, failedResult));
        }
    }

    private OperationResult<RequestExecutionContext> PrepareRequestFromActiveDocument(AiPromptMode promptMode, string customInstruction, bool interactiveScopePrompt)
    {
        string actionName = _promptBuilderService.GetActionName(promptMode);

        OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
        if (!contextResult.Success || contextResult.Data == null)
        {
            return CreateFailure<RequestExecutionContext>(contextResult.Message);
        }

        OperationResult<string> sourceTextResult = ResolveSourceText(contextResult.Data, actionName, interactiveScopePrompt);
        if (!sourceTextResult.Success || string.IsNullOrWhiteSpace(sourceTextResult.Data))
        {
            return CreateFailure<RequestExecutionContext>(sourceTextResult.Message);
        }

        return PrepareRequestCore(promptMode, customInstruction, actionName, contextResult.Data, sourceTextResult.Data!);
    }

    private OperationResult<EquationRequestExecutionContext> PrepareEquationRequestFromActiveSelection()
    {
        const string ActionName = "Insert AI Equation";

        OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
        if (!contextResult.Success || contextResult.Data == null)
        {
            return CreateFailure<EquationRequestExecutionContext>(contextResult.Message);
        }

        DocumentContext context = contextResult.Data;
        if (!context.HasSelection || string.IsNullOrWhiteSpace(context.SelectedText))
        {
            return CreateFailure<EquationRequestExecutionContext>("Please select the text you want to convert into an equation.");
        }

        OperationResult<AppSettings> settingsResult = _settingsService.LoadSettings();
        if (!settingsResult.Success || settingsResult.Data == null)
        {
            return CreateFailure<EquationRequestExecutionContext>(settingsResult.Message);
        }

        AppSettings settings = settingsResult.Data;
        OperationResult<string> apiKeyResult = _settingsService.GetApiKey(settings);
        bool apiKeyAvailable = apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
        OperationResult validationResult = _settingsService.Validate(settings, apiKeyAvailable);
        if (!validationResult.Success)
        {
            _taskPaneManagerService.ShowOrFocusSettingsPane();
            return CreateFailure<EquationRequestExecutionContext>(validationResult.Message);
        }

        OperationResult privacyResult = EnsurePrivacyNoticeAcknowledged(settings);
        if (!privacyResult.Success)
        {
            return CreateFailure<EquationRequestExecutionContext>(privacyResult.Message);
        }

        OperationResult guardrailResult = ValidateSourceLength(context.SelectedText, settings, ActionName);
        if (!guardrailResult.Success)
        {
            return CreateFailure<EquationRequestExecutionContext>(guardrailResult.Message);
        }

        return CreateSuccess(
            new EquationRequestExecutionContext(ActionName, "Selection", settings, apiKeyResult.Data!, context, context.SelectedText),
            ActionName + " request prepared.");
    }

    private OperationResult<RequestExecutionContext> PrepareRequestFromReviewState(ReviewSessionState state)
    {
        if (state == null)
        {
            return CreateFailure<RequestExecutionContext>("There is no review request available to retry.");
        }

        string actionName = _promptBuilderService.GetActionName(state.PromptMode);
        string sourceText = string.IsNullOrWhiteSpace(state.SourcePreview)
            ? state.SourceContext?.SelectedText ?? string.Empty
            : state.SourcePreview;

        if (string.IsNullOrWhiteSpace(sourceText))
        {
            return CreateFailure<RequestExecutionContext>("The original source text is no longer available. Select the text again and rerun the AI command.");
        }

        DocumentContext sourceContext = state.SourceContext ?? new DocumentContext
        {
            SelectedText = sourceText,
            CurrentParagraphText = sourceText,
            HasSelection = false,
            DocumentName = state.SourceDocumentName,
        };

        return PrepareRequestCore(state.PromptMode, state.CustomInstruction, actionName, sourceContext, sourceText);
    }
    private OperationResult<EquationRequestExecutionContext> PrepareEquationRequestFromReviewState(ReviewSessionState state)
    {
        if (state == null)
        {
            return CreateFailure<EquationRequestExecutionContext>("There is no review request available to retry.");
        }

        string sourceText = string.IsNullOrWhiteSpace(state.SourcePreview)
            ? state.SourceContext?.SelectedText ?? string.Empty
            : state.SourcePreview;
        if (string.IsNullOrWhiteSpace(sourceText))
        {
            return CreateFailure<EquationRequestExecutionContext>("The original source text is no longer available. Select the text again and rerun the equation command.");
        }

        OperationResult<AppSettings> settingsResult = _settingsService.LoadSettings();
        if (!settingsResult.Success || settingsResult.Data == null)
        {
            return CreateFailure<EquationRequestExecutionContext>(settingsResult.Message);
        }

        AppSettings settings = settingsResult.Data;
        OperationResult<string> apiKeyResult = _settingsService.GetApiKey(settings);
        bool apiKeyAvailable = apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
        OperationResult validationResult = _settingsService.Validate(settings, apiKeyAvailable);
        if (!validationResult.Success)
        {
            _taskPaneManagerService.ShowOrFocusSettingsPane();
            return CreateFailure<EquationRequestExecutionContext>(validationResult.Message);
        }

        OperationResult privacyResult = EnsurePrivacyNoticeAcknowledged(settings);
        if (!privacyResult.Success)
        {
            return CreateFailure<EquationRequestExecutionContext>(privacyResult.Message);
        }

        OperationResult guardrailResult = ValidateSourceLength(sourceText, settings, "Insert AI Equation");
        if (!guardrailResult.Success)
        {
            return CreateFailure<EquationRequestExecutionContext>(guardrailResult.Message);
        }

        DocumentContext sourceContext = state.SourceContext ?? new DocumentContext
        {
            SelectedText = sourceText,
            CurrentParagraphText = sourceText,
            HasSelection = false,
            DocumentName = state.SourceDocumentName,
        };

        return CreateSuccess(
            new EquationRequestExecutionContext("Insert AI Equation", state.SourceScopeLabel, settings, apiKeyResult.Data!, sourceContext, sourceText),
            "Insert AI Equation request prepared.");
    }

    private OperationResult<RequestExecutionContext> PrepareRequestCore(
        AiPromptMode promptMode,
        string customInstruction,
        string actionName,
        DocumentContext sourceContext,
        string sourceText)
    {
        OperationResult<AppSettings> settingsResult = _settingsService.LoadSettings();
        if (!settingsResult.Success || settingsResult.Data == null)
        {
            return CreateFailure<RequestExecutionContext>(settingsResult.Message);
        }

        AppSettings settings = settingsResult.Data;
        OperationResult<string> apiKeyResult = _settingsService.GetApiKey(settings);
        bool apiKeyAvailable = apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
        OperationResult validationResult = _settingsService.Validate(settings, apiKeyAvailable);
        if (!validationResult.Success)
        {
            _taskPaneManagerService.ShowOrFocusSettingsPane();
            return CreateFailure<RequestExecutionContext>(validationResult.Message);
        }

        OperationResult privacyResult = EnsurePrivacyNoticeAcknowledged(settings);
        if (!privacyResult.Success)
        {
            return CreateFailure<RequestExecutionContext>(privacyResult.Message);
        }

        OperationResult guardrailResult = ValidateSourceLength(sourceText, settings, actionName);
        if (!guardrailResult.Success)
        {
            return CreateFailure<RequestExecutionContext>(guardrailResult.Message);
        }

        var requestOptions = new AiRequestOptions
        {
            PromptMode = promptMode,
            CustomInstruction = customInstruction,
        };

        OperationResult<PromptBuildResult> promptResult = _promptBuilderService.BuildPrompt(requestOptions, sourceText);
        if (!promptResult.Success || promptResult.Data == null)
        {
            return CreateFailure<RequestExecutionContext>(promptResult.Message);
        }

        bool largeInputWarning = IsLargeInput(sourceText, settings);
        if (largeInputWarning)
        {
            _loggingService.LogInfo(
                actionName +
                " is processing a large input (chars=" +
                sourceText.Length +
                ", limit=" +
                settings.MaxInputCharacters +
                ").");
        }

        return CreateSuccess(
            new RequestExecutionContext(
                promptMode,
                customInstruction,
                actionName,
                GetScopeName(sourceContext),
                settings,
                apiKeyResult.Data!,
                sourceContext,
                sourceText,
                promptResult.Data,
                largeInputWarning),
            actionName + " request prepared.");
    }

    private async Task RunInsertAiEquationAsyncCore()
    {
        OperationResult gateResult = TryEnterRequestGate();
        if (!gateResult.Success)
        {
            _loggingService.LogInfo("Equation request skipped: " + gateResult.Message);
            return;
        }

        CancellationTokenSource? requestCancellation = null;
        try
        {
            OperationResult<EquationRequestExecutionContext> prepareResult = PrepareEquationRequestFromActiveSelection();
            if (!prepareResult.Success || prepareResult.Data == null)
            {
                _loggingService.LogInfo("Equation request blocked: " + prepareResult.Message);
                return;
            }

            requestCancellation = RegisterActiveRequestCancellation();
            await ExecutePreparedEquationRequestAsync(prepareResult.Data, requestCancellation.Token).ConfigureAwait(false);
        }
        finally
        {
            ExitRequestGate(requestCancellation);
        }
    }

    private static OperationResult<string> ResolveSourceText(DocumentContext context, string actionName, bool interactiveScopePrompt)
    {
        if (context.HasSelection && !string.IsNullOrWhiteSpace(context.SelectedText))
        {
            return CreateSuccess(context.SelectedText, "Source text captured from the active selection.");
        }

        if (!string.IsNullOrWhiteSpace(context.CurrentParagraphText))
        {
            if (!interactiveScopePrompt)
            {
                return CreateFailure<string>(
                    "Please select some text first before using " + actionName + ". A current paragraph is available, but this flow requires an explicit selection.");
            }

            DialogResult useParagraph = MessageBox.Show(
                "No text is selected. Use the current paragraph instead?",
                DialogTitle,
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (useParagraph == DialogResult.Yes)
            {
                return CreateSuccess(context.CurrentParagraphText, "Source text captured from the current paragraph.");
            }

            return CreateFailure<string>("No text was sent. Select text first, or choose the current paragraph when prompted.");
        }

        return CreateFailure<string>("Please select some text first before using " + actionName + ".");
    }

    private OperationResult EnsurePrivacyNoticeAcknowledged(AppSettings settings)
    {
        if (settings.PrivacyNoticeAcknowledged)
        {
            return CreateSuccess("First-use privacy notice already acknowledged.");
        }

        DialogResult result = MessageBox.Show(
            BuildPrivacyNoticeMessage(settings),
            DialogTitle,
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Information);
        if (result != DialogResult.Yes)
        {
            return CreateFailure("The first-use privacy notice was declined. No document text was sent.");
        }

        OperationResult acknowledgeResult = _settingsService.AcknowledgePrivacyNotice();
        if (!acknowledgeResult.Success)
        {
            return acknowledgeResult;
        }

        settings.PrivacyNoticeAcknowledged = true;
        return CreateSuccess("First-use privacy notice acknowledged.");
    }

    private static OperationResult ValidateSourceLength(string sourceText, AppSettings settings, string actionName)
    {
        if (string.IsNullOrWhiteSpace(sourceText))
        {
            return CreateFailure("There is no text available for " + actionName + ".");
        }

        if (sourceText.Length > settings.MaxInputCharacters)
        {
            return CreateFailure(
                "The selected text is " +
                sourceText.Length +
                " characters, which exceeds the configured Max input characters limit of " +
                settings.MaxInputCharacters +
                ". Reduce the selection size, choose a smaller scope, or raise the limit in Settings.");
        }

        return CreateSuccess("Source text passed input-size guardrails.");
    }

    private static bool IsLargeInput(string sourceText, AppSettings settings)
    {
        int warningThreshold = Math.Max(1000, (int)(settings.MaxInputCharacters * 0.75D));
        return sourceText.Length >= warningThreshold;
    }

    private static string GetScopeName(DocumentContext sourceContext)
    {
        return sourceContext.HasSelection ? "Selection" : "Current Paragraph";
    }

    private OperationResult TryEnterRequestGate()
    {
        if (Interlocked.CompareExchange(ref _requestInProgress, 1, 0) != 0)
        {
            return CreateFailure("An AI request is already in progress.");
        }

        return CreateSuccess("Request gate entered.");
    }

    private CancellationTokenSource RegisterActiveRequestCancellation()
    {
        var requestCancellation = new CancellationTokenSource();
        lock (_requestSyncRoot)
        {
            _activeRequestCancellation?.Dispose();
            _activeRequestCancellation = requestCancellation;
        }

        return requestCancellation;
    }

    private void ExitRequestGate(CancellationTokenSource? requestCancellation)
    {
        lock (_requestSyncRoot)
        {
            if (requestCancellation != null && ReferenceEquals(_activeRequestCancellation, requestCancellation))
            {
                _activeRequestCancellation = null;
            }
        }

        requestCancellation?.Dispose();
        Interlocked.Exchange(ref _requestInProgress, 0);
    }
    private static ReviewSessionState CreatePendingReviewState(RequestExecutionContext requestContext)
    {
        string statusMessage = requestContext.LargeInputWarning
            ? "Preparing a large request. Sending the selected text to the configured provider now; the response may take longer than usual."
            : "Preparing the request and waiting for the model response...";

        return new ReviewSessionState
        {
            PromptMode = requestContext.PromptMode,
            ActionName = requestContext.Prompt.ActionName,
            ModelName = requestContext.Settings.DefaultModel,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = "Waiting for model response...",
            StatusMessage = statusMessage,
            ContextMessage = requestContext.SourceContext.HasSelection
                ? "The original selection is preserved for this review. You can preview the result before choosing Replace Selection or Insert Below."
                : "This request is using the current paragraph because no explicit text selection was available.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Sending request"),
            CustomInstruction = requestContext.CustomInstruction,
            LastErrorCode = string.Empty,
            IsBusy = true,
            HasGeneratedResult = false,
            CanRetry = false,
            CanCancel = true,
            CanApplyToSourceContext = false,
            SourceContext = requestContext.SourceContext,
        };
    }
    private static ReviewSessionState CreatePendingEquationReviewState(EquationRequestExecutionContext requestContext)
    {
        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.CustomPrompt,
            ActionName = requestContext.ActionName,
            ModelName = requestContext.Settings.DefaultModel,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = "Waiting for model response...",
            StatusMessage = "Converting the selected text into a suggested Word equation...",
            ContextMessage = "The selected text is being sent through the dedicated equation workflow. Review the suggested LaTeX result before applying it.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Sending equation request"),
            CustomInstruction = "Convert the selected content into a single-line LaTeX equation.",
            LastErrorCode = string.Empty,
            IsBusy = true,
            HasGeneratedResult = false,
            CanRetry = false,
            CanCancel = true,
            CanApplyToSourceContext = false,
            UsesEquationWorkflow = true,
            SourceContext = requestContext.SourceContext,
        };
    }


    private static ReviewSessionState CreateSuccessReviewState(RequestExecutionContext requestContext, AiResult result)
    {
        string modelName = string.IsNullOrWhiteSpace(result.ModelUsed)
            ? requestContext.Settings.DefaultModel
            : result.ModelUsed;

        return new ReviewSessionState
        {
            PromptMode = requestContext.PromptMode,
            ActionName = requestContext.Prompt.ActionName,
            ModelName = modelName,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = result.OutputText,
            StatusMessage = "Ready to review. No document text has been changed yet.",
            ContextMessage = requestContext.SourceContext.HasSelection
                ? "Replace Selection and Insert Below stay available while the original source text remains unchanged in this document."
                : "This result is preview-only because it was generated without a captured selection.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Result ready"),
            CustomInstruction = requestContext.CustomInstruction,
            LastErrorCode = string.Empty,
            IsBusy = false,
            HasGeneratedResult = true,
            CanRetry = true,
            CanCancel = false,
            CanApplyToSourceContext = requestContext.SourceContext.HasSelection,
            SourceContext = requestContext.SourceContext,
        };
    }
    private static ReviewSessionState CreateSuccessEquationReviewState(EquationRequestExecutionContext requestContext, AiResult result)
    {
        string modelName = string.IsNullOrWhiteSpace(result.ModelUsed)
            ? requestContext.Settings.DefaultModel
            : result.ModelUsed;

        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.CustomPrompt,
            ActionName = requestContext.ActionName,
            ModelName = modelName,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = result.OutputText,
            StatusMessage = "Equation suggestion ready. No document text has been changed yet.",
            ContextMessage = requestContext.SourceContext.HasSelection
                ? "Use Replace Selection or Insert Below to insert the suggested content as a real Word equation."
                : "This equation suggestion is preview-only because no original selection is available.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Equation ready"),
            CustomInstruction = "Convert the selected content into a single-line LaTeX equation.",
            LastErrorCode = string.Empty,
            IsBusy = false,
            HasGeneratedResult = true,
            CanRetry = true,
            CanCancel = false,
            CanApplyToSourceContext = requestContext.SourceContext.HasSelection,
            UsesEquationWorkflow = true,
            SourceContext = requestContext.SourceContext,
        };
    }


    private static ReviewSessionState CreateFailureReviewState(RequestExecutionContext requestContext, AiResult result)
    {
        string modelName = string.IsNullOrWhiteSpace(result.ModelUsed)
            ? requestContext.Settings.DefaultModel
            : result.ModelUsed;

        return new ReviewSessionState
        {
            PromptMode = requestContext.PromptMode,
            ActionName = requestContext.Prompt.ActionName,
            ModelName = modelName,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = string.Empty,
            StatusMessage = BuildFailureStatusMessage(result),
            ContextMessage = requestContext.SourceContext.HasSelection
                ? "The original source text is still shown so you can review what was sent before retrying."
                : "Retry after choosing a clearer source scope if needed.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Request failed"),
            CustomInstruction = requestContext.CustomInstruction,
            LastErrorCode = result.ErrorCode,
            IsBusy = false,
            HasGeneratedResult = false,
            CanRetry = true,
            CanCancel = false,
            CanApplyToSourceContext = false,
            SourceContext = requestContext.SourceContext,
        };
    }
    private static ReviewSessionState CreateFailureEquationReviewState(EquationRequestExecutionContext requestContext, AiResult result)
    {
        string modelName = string.IsNullOrWhiteSpace(result.ModelUsed)
            ? requestContext.Settings.DefaultModel
            : result.ModelUsed;

        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.CustomPrompt,
            ActionName = requestContext.ActionName,
            ModelName = modelName,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = string.Empty,
            StatusMessage = BuildFailureStatusMessage(result),
            ContextMessage = "The selected source text is still shown so you can retry the equation suggestion.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Equation request failed"),
            CustomInstruction = "Convert the selected content into a single-line LaTeX equation.",
            LastErrorCode = result.ErrorCode,
            IsBusy = false,
            HasGeneratedResult = false,
            CanRetry = true,
            CanCancel = false,
            CanApplyToSourceContext = false,
            UsesEquationWorkflow = true,
            SourceContext = requestContext.SourceContext,
        };
    }


    private static ReviewSessionState CreateEquationFallbackReviewState(EquationRequestExecutionContext requestContext, string latexOutput, string insertionFailureMessage)
    {
        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.CustomPrompt,
            ActionName = requestContext.ActionName,
            ModelName = requestContext.Settings.DefaultModel,
            SourcePreview = requestContext.SourceText,
            GeneratedPreview = latexOutput,
            StatusMessage = insertionFailureMessage + " The generated LaTeX is shown here so you can copy it manually.",
            ContextMessage = "Equation insertion failed, but the returned LaTeX was preserved in this review pane.",
            SourceDocumentName = ResolveSourceDocumentName(requestContext.SourceContext),
            SourceScopeLabel = requestContext.ScopeName,
            LastUpdatedLabel = BuildUpdatedLabel("Equation fallback"),
            CustomInstruction = "Convert the selected content into a single-line LaTeX equation.",
            LastErrorCode = "equation_insertion_failed",
            IsBusy = false,
            HasGeneratedResult = true,
            CanRetry = false,
            CanCancel = false,
            CanApplyToSourceContext = false,
            SourceContext = requestContext.SourceContext,
        };
    }

    private static string ResolveSourceDocumentName(DocumentContext sourceContext)
    {
        return string.IsNullOrWhiteSpace(sourceContext.DocumentName)
            ? "Unsaved Word document"
            : sourceContext.DocumentName;
    }

    private static string BuildUpdatedLabel(string prefix)
    {
        return prefix + " at " + DateTime.Now.ToString("HH:mm:ss");
    }

    private static string BuildFailureStatusMessage(AiResult result)
    {
        if (string.Equals(result.ErrorCode, "cancelled", StringComparison.OrdinalIgnoreCase))
        {
            return "The request was cancelled. Retry when you are ready.";
        }

        if (string.Equals(result.ErrorCode, "timeout", StringComparison.OrdinalIgnoreCase))
        {
            return "The request timed out. Retry, reduce the selected text length, or increase the timeout in Settings.";
        }

        if (string.Equals(result.ErrorCode, "empty_or_malformed_response", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(result.ErrorCode, "response_parse_failed", StringComparison.OrdinalIgnoreCase))
        {
            return "The model returned an invalid response. Retry the request or try another model. " + result.ErrorMessage;
        }

        return result.ErrorMessage;
    }

    private static string BuildPrivacyNoticeMessage(AppSettings settings)
    {
        return settings.Provider == AiProviderType.Local
            ? "The selected text for this request will be sent to your configured Local model through the local OpenAI-compatible server. Continue?"
            : "The selected text for this request will be sent to your configured OpenRouter model through OpenRouter. Continue?";
    }

    private static void ShowRequestStartResult(OperationResult result)
    {
        if (result.Success)
        {
            return;
        }

        if (string.Equals(result.Message, "An AI request is already in progress.", StringComparison.Ordinal))
        {
            ShowInformation(result.Message);
            return;
        }

        ShowWarning(result.Message);
    }

    private static void ShowInformation(string message)
    {
        MessageBox.Show(
            message,
            DialogTitle,
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    private static void ShowWarning(string message)
    {
        MessageBox.Show(
            message,
            DialogTitle,
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning);
    }

    private static OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message,
        };
    }

    private static OperationResult CreateFailure(string message)
    {
        return new OperationResult
        {
            Success = false,
            Message = message,
        };
    }

    private static OperationResult<T> CreateSuccess<T>(T data, string message)
    {
        return new OperationResult<T>
        {
            Success = true,
            Message = message,
            Data = data,
        };
    }

    private static OperationResult<T> CreateFailure<T>(string message)
    {
        return new OperationResult<T>
        {
            Success = false,
            Message = message,
        };
    }
    private sealed class RequestExecutionContext
    {
        public RequestExecutionContext(
            AiPromptMode promptMode,
            string customInstruction,
            string actionName,
            string scopeName,
            AppSettings settings,
            string apiKey,
            DocumentContext sourceContext,
            string sourceText,
            PromptBuildResult prompt,
            bool largeInputWarning)
        {
            PromptMode = promptMode;
            CustomInstruction = customInstruction;
            ActionName = actionName;
            ScopeName = scopeName;
            Settings = settings;
            ApiKey = apiKey;
            SourceContext = sourceContext;
            SourceText = sourceText;
            Prompt = prompt;
            LargeInputWarning = largeInputWarning;
        }

        public AiPromptMode PromptMode { get; }

        public string CustomInstruction { get; }

        public string ActionName { get; }

        public string ScopeName { get; }

        public AppSettings Settings { get; }

        public string ApiKey { get; }

        public DocumentContext SourceContext { get; }

        public string SourceText { get; }

        public PromptBuildResult Prompt { get; }

        public bool LargeInputWarning { get; }
    }

    private sealed class EquationRequestExecutionContext
    {
        public EquationRequestExecutionContext(
            string actionName,
            string scopeName,
            AppSettings settings,
            string apiKey,
            DocumentContext sourceContext,
            string sourceText)
        {
            ActionName = actionName;
            ScopeName = scopeName;
            Settings = settings;
            ApiKey = apiKey;
            SourceContext = sourceContext;
            SourceText = sourceText;
        }

        public string ActionName { get; }

        public string ScopeName { get; }

        public AppSettings Settings { get; }

        public string ApiKey { get; }

        public DocumentContext SourceContext { get; }

        public string SourceText { get; }
    }
}








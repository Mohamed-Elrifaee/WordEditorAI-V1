using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using WordAiAddin.Models;
using WordAiAddin.TaskPane;
using WordAiAddin.Utilities;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddin.Services;

public sealed class TaskPaneManagerService
{
    private const string ReviewPaneTitle = "AI Review";
    private const string SettingsPaneTitle = "AI Settings";
    private readonly CustomTaskPaneCollection _customTaskPanes;
    private readonly Word.Application _application;
    private readonly LoggingService _loggingService;
    private readonly SettingsService _settingsService;
    private readonly ChatCompletionService _chatCompletionService;
    private readonly EditApplicationService _editApplicationService;
    private readonly WordDocumentService _wordDocumentService;
    private readonly Control _uiInvoker;
    private readonly Dictionary<int, ReviewPaneRegistration> _reviewPanesByWindowHandle = new Dictionary<int, ReviewPaneRegistration>();
    private readonly Dictionary<int, SettingsPaneRegistration> _settingsPanesByWindowHandle = new Dictionary<int, SettingsPaneRegistration>();
    private Func<ReviewSessionState, OperationResult>? _retryReviewRequestHandler;
    private Func<OperationResult>? _cancelRequestHandler;
    private Func<ReviewSessionState, OperationResult>? _startReviewRequestHandler;

    public TaskPaneManagerService(
        CustomTaskPaneCollection customTaskPanes,
        Word.Application application,
        LoggingService loggingService,
        SettingsService settingsService,
        ChatCompletionService chatCompletionService,
        EditApplicationService editApplicationService,
        WordDocumentService wordDocumentService)
    {
        _customTaskPanes = customTaskPanes;
        _application = application;
        _loggingService = loggingService;
        _settingsService = settingsService;
        _chatCompletionService = chatCompletionService;
        _editApplicationService = editApplicationService;
        _wordDocumentService = wordDocumentService;
        _uiInvoker = new Control();
        _uiInvoker.CreateControl();
    }

    public void ConfigureRequestActions(Func<ReviewSessionState, OperationResult> retryReviewRequestHandler, Func<OperationResult> cancelRequestHandler, Func<ReviewSessionState, OperationResult> startReviewRequestHandler)
    {
        _retryReviewRequestHandler = retryReviewRequestHandler;
        _cancelRequestHandler = cancelRequestHandler;
        _startReviewRequestHandler = startReviewRequestHandler;
    }

    public OperationResult ShowOrFocusReviewPane()
    {
        return ShowOrFocusReviewPane((DocumentContext?)null);
    }

    public OperationResult ShowOrFocusReviewPane(DocumentContext? context)
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                ReviewSessionState state = ResolveReviewState(registration, context);
                return ShowOrFocusReviewPane(registration, state);
            }
            catch (Exception exception)
            {
                return CreateFailure(
                    "No active Word document window is available for the review pane.",
                    exception);
            }
        });
    }

    public OperationResult ShowOrFocusReviewPane(ReviewSessionState state)
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForState(state);
                return ShowOrFocusReviewPane(registration, state);
            }
            catch (Exception exception)
            {
                return CreateFailure(
                    "No active Word document window is available for the review pane.",
                    exception);
            }
        });
    }


    public OperationResult RefreshActiveWindowPaneState()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                PruneClosedWindowRegistrations();
                if (!TryGetReviewPaneForActiveWindow(out ReviewPaneRegistration registration))
                {
                    return CreateSuccess("No review pane is open for the active Word window.");
                }

                ReviewSessionState stateToRefresh = registration.State;
                if (!registration.State.IsBusy && !registration.State.HasGeneratedResult && !registration.State.CanRetry)
                {
                    OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
                    if (contextResult.Success && contextResult.Data != null)
                    {
                        stateToRefresh = CreateContextPreviewState(contextResult.Data);
                    }
                }

                ReviewSessionState normalizedState = NormalizeReviewState(stateToRefresh);
                registration.State = normalizedState;
                registration.Control.LoadState(normalizedState);
                return CreateSuccess("Review pane state refreshed.");
            }
            catch (Exception exception)
            {
                return CreateFailure("The review pane state could not be refreshed.", exception);
            }
        });
    }

    public OperationResult<ReviewSessionState> GetReviewStateForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                ReviewSessionState normalizedState = NormalizeReviewState(registration.State);
                registration.State = normalizedState;
                return new OperationResult<ReviewSessionState>
                {
                    Success = true,
                    Message = "Review state captured.",
                    Data = normalizedState,
                };
            }
            catch (Exception exception)
            {
                _loggingService.LogError("Failed to read review-pane state.", exception);
                return new OperationResult<ReviewSessionState>
                {
                    Success = false,
                    Message = "The review pane state is not available for the active Word window.",
                };
            }
        });
    }

    public OperationResult<ReviewPaneButtonState> GetReviewButtonStateForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                ReviewSessionState stateToRefresh = registration.State;
                if (!registration.State.IsBusy && !registration.State.HasGeneratedResult && !registration.State.CanRetry)
                {
                    OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
                    if (contextResult.Success && contextResult.Data != null)
                    {
                        stateToRefresh = CreateContextPreviewState(contextResult.Data);
                    }
                }

                ReviewSessionState normalizedState = NormalizeReviewState(stateToRefresh);
                registration.State = normalizedState;
                registration.Control.LoadState(normalizedState);
                return new OperationResult<ReviewPaneButtonState>
                {
                    Success = true,
                    Message = "Review button state captured.",
                    Data = registration.Control.CaptureButtonState(),
                };
            }
            catch (Exception exception)
            {
                _loggingService.LogError("Failed to read review-pane button state.", exception);
                return new OperationResult<ReviewPaneButtonState>
                {
                    Success = false,
                    Message = "The review pane button state is not available for the active Word window.",
                };
            }
        });
    }

    public OperationResult HideReviewPane()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetReviewPaneForActiveWindow();
                registration.Pane.Visible = false;
                _loggingService.LogInfo("Review pane hidden for window " + registration.WindowHandle + ".");
                RuntimeDiagnostics.Write("Review pane hidden for window " + registration.WindowHandle + ".");
                return CreateSuccess("Review pane hidden.");
            }
            catch (Exception exception)
            {
                return CreateFailure(
                    "The review pane is not available for the active Word window.",
                    exception);
            }
        });
    }

    public OperationResult FocusReviewPane()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                ReviewSessionState stateToRefresh = registration.State;
                if (!registration.State.IsBusy && !registration.State.HasGeneratedResult && !registration.State.CanRetry)
                {
                    OperationResult<DocumentContext> contextResult = _wordDocumentService.GetActiveDocumentContext();
                    if (contextResult.Success && contextResult.Data != null)
                    {
                        stateToRefresh = CreateContextPreviewState(contextResult.Data);
                    }
                }

                ReviewSessionState normalizedState = NormalizeReviewState(stateToRefresh);
                registration.State = normalizedState;
                registration.Control.LoadState(normalizedState);
                registration.Pane.Visible = true;
                registration.Control.FocusGeneratedPreview();
                _loggingService.LogInfo("Review pane focused for window " + registration.WindowHandle + ".");
                RuntimeDiagnostics.Write("Review pane focused for window " + registration.WindowHandle + ".");
                return CreateSuccess("Review pane focused.");
            }
            catch (Exception exception)
            {
                return CreateFailure(
                    "The review pane could not be focused because no active Word window is available.",
                    exception);
            }
        });
    }

    public OperationResult ShowOrFocusSettingsPane()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                SettingsPaneRegistration registration = GetOrCreateSettingsPaneForActiveWindow();
                LoadSettingsIntoControl(registration.Control, "Settings loaded.");
                registration.Pane.Visible = true;
                registration.Control.FocusPrimaryField();
                registration.Control.Select();
                registration.Control.Focus();
                _loggingService.LogInfo("Settings pane shown for window " + registration.WindowHandle + ".");
                RuntimeDiagnostics.Write("Settings pane shown for window " + registration.WindowHandle + ".");
                return CreateSuccess("Settings pane shown.");
            }
            catch (Exception exception)
            {
                return CreateFailure(
                    "No active Word document window is available for the settings pane.",
                    exception);
            }
        });
    }

    public OperationResult ApplyReplaceSelectionForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return ApplyReviewAction(registration, _editApplicationService.ReplaceSelection);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review result could not replace the original selection.", exception);
            }
        });
    }

    public OperationResult ApplyInsertBelowForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return ApplyReviewAction(registration, _editApplicationService.InsertBelow);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review result could not be inserted below the original selection.", exception);
            }
        });
    }

    public OperationResult CopyGeneratedTextForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return ApplyReviewAction(registration, _editApplicationService.CopyToClipboard);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review result could not be copied.", exception);
            }
        });
    }

    public OperationResult OpenGeneratedTextInNewDocumentForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return ApplyReviewAction(registration, _editApplicationService.OpenInNewDocument);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review result could not be opened in a new document.", exception);
            }
        });
    }

    public OperationResult RetryReviewRequestForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return RetryReviewRequest(registration);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review request could not be retried.", exception);
            }
        });
    }

    public OperationResult CancelReviewRequestForActiveWindow()
    {
        return ExecuteOnUiThread(() =>
        {
            try
            {
                ReviewPaneRegistration registration = GetOrCreateReviewPaneForActiveWindow();
                return CancelReviewRequest(registration);
            }
            catch (Exception exception)
            {
                return CreateFailure("The current review request could not be cancelled.", exception);
            }
        });
    }

    private T ExecuteOnUiThread<T>(Func<T> action)
    {
        return UiThreadHelpers.Invoke(_uiInvoker, action);
    }

    private OperationResult ShowOrFocusReviewPane(ReviewPaneRegistration registration, ReviewSessionState state)
    {
        ReviewSessionState normalizedState = NormalizeReviewState(state);
        registration.State = normalizedState;
        registration.Control.LoadState(normalizedState);
        registration.Pane.Visible = true;
        registration.Control.FocusGeneratedPreview();
        registration.Control.Select();
        registration.Control.Focus();
        _loggingService.LogInfo("Review pane shown for window " + registration.WindowHandle + ".");
        RuntimeDiagnostics.Write("Review pane shown for window " + registration.WindowHandle + ".");
        return CreateSuccess("Review pane shown.");
    }

    private ReviewSessionState ResolveReviewState(ReviewPaneRegistration registration, DocumentContext? context)
    {
        if (registration.State != null &&
            (registration.State.HasGeneratedResult || registration.State.IsBusy || registration.State.CanRetry))
        {
            return NormalizeReviewState(registration.State);
        }

        if (context == null)
        {
            return CreatePlaceholderReviewState();
        }

        return NormalizeReviewState(CreateContextPreviewState(context));
    }

    private ReviewSessionState NormalizeReviewState(ReviewSessionState state)
    {
        ReviewSessionState normalizedState = CloneReviewState(state);
        normalizedState.SourceDocumentName = ResolveSourceDocumentName(normalizedState);
        normalizedState.SourceScopeLabel = ResolveSourceScopeLabel(normalizedState);
        normalizedState.LastUpdatedLabel = ResolveLastUpdatedLabel(normalizedState);

        if (normalizedState.SourceContext == null)
        {
            normalizedState.CanApplyToSourceContext = false;
            normalizedState.ContextMessage = string.IsNullOrWhiteSpace(normalizedState.ContextMessage)
                ? "Preview before applying changes."
                : normalizedState.ContextMessage;
            return normalizedState;
        }

        if (!normalizedState.HasGeneratedResult)
        {
            normalizedState.CanApplyToSourceContext = false;
            normalizedState.ContextMessage = string.IsNullOrWhiteSpace(normalizedState.ContextMessage)
                ? "Run an AI command to generate a result for this Word window."
                : normalizedState.ContextMessage;
            return normalizedState;
        }

        if (!normalizedState.SourceContext.HasSelection)
        {
            normalizedState.CanApplyToSourceContext = false;
            normalizedState.ContextMessage = "This result is still available for Copy and Open In New Document, but Replace Selection and Insert Below need an original captured selection.";
            return normalizedState;
        }

        OperationResult contextValidation = _wordDocumentService.ValidateCapturedSelection(normalizedState.SourceContext);
        normalizedState.CanApplyToSourceContext = contextValidation.Success;
        normalizedState.ContextMessage = contextValidation.Success
            ? (normalizedState.UsesEquationWorkflow
                ? "The original selection is still available. Replace Selection and Insert Below will insert the reviewed result as a real Word equation."
                : "The original source selection is still available in this document.")
            : contextValidation.Message;
        return normalizedState;
    }

    private ReviewPaneRegistration GetOrCreateReviewPaneForActiveWindow()
    {
        return GetOrCreateReviewPaneForWindow(GetActiveWindow());
    }

    private ReviewPaneRegistration GetOrCreateReviewPaneForState(ReviewSessionState state)
    {
        PruneClosedWindowRegistrations();

        if (state.SourceContext != null &&
            state.SourceContext.WindowHandle > 0 &&
            TryGetWindowByHandle(state.SourceContext.WindowHandle, out Word.Window windowForSourceContext))
        {
            return GetOrCreateReviewPaneForWindow(windowForSourceContext);
        }

        return GetOrCreateReviewPaneForActiveWindow();
    }

    private ReviewPaneRegistration GetOrCreateReviewPaneForWindow(Word.Window window)
    {
        PruneClosedWindowRegistrations();

        int windowHandle = window.Hwnd;
        if (_reviewPanesByWindowHandle.TryGetValue(windowHandle, out ReviewPaneRegistration existingRegistration))
        {
            _loggingService.LogInfo("Reusing review pane for window " + windowHandle + ".");
            RuntimeDiagnostics.Write("Reusing review pane for window " + windowHandle + ".");
            return existingRegistration;
        }

        var control = new ReviewPaneControl();
        control.StartImproveWritingRequested += HandleReviewPaneStartImproveWritingRequested;
        control.ReplaceSelectionRequested += HandleReviewPaneReplaceSelectionRequested;
        control.InsertBelowRequested += HandleReviewPaneInsertBelowRequested;
        control.CopyRequested += HandleReviewPaneCopyRequested;
        control.OpenInNewDocumentRequested += HandleReviewPaneOpenInNewDocumentRequested;
        control.RetryRequested += HandleReviewPaneRetryRequested;
        control.CancelRequested += HandleReviewPaneCancelRequested;

        CustomTaskPane pane = _customTaskPanes.Add(control, ReviewPaneTitle, window);
        pane.Width = 460;
        pane.VisibleChanged += HandleReviewPaneVisibleChanged;

        var registration = new ReviewPaneRegistration(windowHandle, pane, control)
        {
            State = CreatePlaceholderReviewState(),
        };
        _reviewPanesByWindowHandle.Add(windowHandle, registration);
        _loggingService.LogInfo("Created review pane for window " + windowHandle + ".");
        RuntimeDiagnostics.Write("Created review pane for window " + windowHandle + ".");
        return registration;
    }

    private SettingsPaneRegistration GetOrCreateSettingsPaneForActiveWindow()
    {
        PruneClosedWindowRegistrations();

        Word.Window window = GetActiveWindow();
        int windowHandle = window.Hwnd;
        if (_settingsPanesByWindowHandle.TryGetValue(windowHandle, out SettingsPaneRegistration existingRegistration))
        {
            _loggingService.LogInfo("Reusing settings pane for window " + windowHandle + ".");
            RuntimeDiagnostics.Write("Reusing settings pane for window " + windowHandle + ".");
            return existingRegistration;
        }

        var control = new SettingsControl();
        control.SaveRequested += HandleSettingsSaveRequested;
        control.TestConnectionRequested += HandleSettingsTestConnectionRequested;
        control.ReloadRequested += HandleSettingsReloadRequested;
        control.ResetRequested += HandleSettingsResetRequested;

        CustomTaskPane pane = _customTaskPanes.Add(control, SettingsPaneTitle, window);
        pane.Width = 460;
        pane.VisibleChanged += HandleSettingsPaneVisibleChanged;

        var registration = new SettingsPaneRegistration(windowHandle, pane, control);
        _settingsPanesByWindowHandle.Add(windowHandle, registration);
        _loggingService.LogInfo("Created settings pane for window " + windowHandle + ".");
        RuntimeDiagnostics.Write("Created settings pane for window " + windowHandle + ".");
        return registration;
    }

    private ReviewPaneRegistration GetReviewPaneForActiveWindow()
    {
        PruneClosedWindowRegistrations();

        Word.Window window = GetActiveWindow();
        int windowHandle = window.Hwnd;
        if (_reviewPanesByWindowHandle.TryGetValue(windowHandle, out ReviewPaneRegistration registration))
        {
            return registration;
        }

        throw new InvalidOperationException("No review pane is registered for the active window.");
    }

    private bool TryGetReviewPaneForActiveWindow(out ReviewPaneRegistration registration)
    {
        registration = null!;
        try
        {
            Word.Window window = GetActiveWindow();
            return _reviewPanesByWindowHandle.TryGetValue(window.Hwnd, out registration);
        }
        catch
        {
            return false;
        }
    }

    private Word.Window GetActiveWindow()
    {
        Word.Window window = _application.ActiveWindow;
        if (window == null)
        {
            throw new InvalidOperationException("No active Word window is available.");
        }

        return window;
    }

    private bool TryGetWindowByHandle(int windowHandle, out Word.Window window)
    {
        foreach (Word.Window candidate in _application.Windows)
        {
            if (candidate.Hwnd == windowHandle)
            {
                window = candidate;
                return true;
            }
        }

        window = null!;
        return false;
    }

    private void LoadSettingsIntoControl(SettingsControl control, string successStatus)
    {
        OperationResult<AppSettings> loadResult = _settingsService.LoadSettings();
        if (!loadResult.Success || loadResult.Data == null)
        {
            control.SetStatus(loadResult.Message, true);
            return;
        }

        control.LoadSettings(loadResult.Data);
        control.SetStatus(successStatus);
    }

    private void HandleSettingsSaveRequested(object? sender, EventArgs e)
    {
        if (sender is not SettingsControl control)
        {
            return;
        }

        AppSettings settings = control.BuildSettings();
        string pendingApiKey = control.GetPendingApiKey();
        bool replaceStoredApiKey = control.HasPendingApiKey();

        OperationResult saveResult = _settingsService.SaveSettings(settings, pendingApiKey, replaceStoredApiKey);
        if (!saveResult.Success)
        {
            control.SetStatus(saveResult.Message, true);
            return;
        }

        LoadSettingsIntoControl(control, saveResult.Message);
    }

    private async void HandleSettingsTestConnectionRequested(object? sender, EventArgs e)
    {
        if (sender is not SettingsControl control)
        {
            return;
        }

        AppSettings settings = control.BuildSettings();
        string apiKey;
        if (control.HasPendingApiKey())
        {
            apiKey = control.GetPendingApiKey();
        }
        else
        {
            OperationResult<string> apiKeyResult = _settingsService.GetApiKey(settings);
            if (settings.RequiresApiKey && (!apiKeyResult.Success || string.IsNullOrWhiteSpace(apiKeyResult.Data)))
            {
                control.SetStatus(settings.GetProviderDisplayName() + " API key is missing. Enter it before testing the connection.", true);
                return;
            }

            apiKey = apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data)
                ? apiKeyResult.Data!
                : string.Empty;
        }

        OperationResult validationResult = _settingsService.Validate(settings, !string.IsNullOrWhiteSpace(apiKey));
        if (!validationResult.Success)
        {
            control.SetStatus(validationResult.Message, true);
            return;
        }

        control.SetBusyState(true, "Testing connection with " + settings.GetProviderDisplayName() + "...");
        try
        {
            AiResult result = await _chatCompletionService.TestConnectionAsync(settings, apiKey, CancellationToken.None);
            if (result.Success)
            {
                string modelUsed = string.IsNullOrWhiteSpace(result.ModelUsed) ? settings.ModelName : result.ModelUsed;
                control.SetStatus("Connection to " + settings.GetProviderDisplayName() + " succeeded. Model: " + modelUsed + ".");
                return;
            }

            control.SetStatus(result.ErrorMessage, true);
        }
        finally
        {
            control.SetBusyState(false);
        }
    }

    private void HandleSettingsReloadRequested(object? sender, EventArgs e)
    {
        if (sender is not SettingsControl control)
        {
            return;
        }

        LoadSettingsIntoControl(control, "Settings reloaded from disk.");
    }

    private void HandleSettingsResetRequested(object? sender, EventArgs e)
    {
        if (sender is not SettingsControl control)
        {
            return;
        }

        DialogResult confirmation = MessageBox.Show(
            "Reset the saved settings to defaults and clear the stored API key?",
            "AI Writing Assistant",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning);
        if (confirmation != DialogResult.Yes)
        {
            control.SetStatus("Reset cancelled.");
            return;
        }

        OperationResult resetResult = _settingsService.ResetToDefaults();
        if (!resetResult.Success)
        {
            control.SetStatus(resetResult.Message, true);
            return;
        }

        LoadSettingsIntoControl(control, resetResult.Message);
    }



    private void HandleReviewPaneStartImproveWritingRequested(object? sender, EventArgs e)
    {
        if (sender is not ReviewPaneControl control)
        {
            return;
        }

        if (!TryGetReviewPaneRegistration(control, out ReviewPaneRegistration registration))
        {
            control.SetStatus("The review pane session is no longer available.");
            return;
        }

        if (_startReviewRequestHandler == null)
        {
            control.SetStatus("The selected AI action is not available right now.");
            return;
        }

        OperationResult result = _startReviewRequestHandler(registration.State);
        if (!result.Success)
        {
            control.SetStatus(result.Message);
        }
    }

    private void HandleReviewPaneReplaceSelectionRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            ApplyReviewAction(control, _editApplicationService.ReplaceSelection);
        }
    }

    private void HandleReviewPaneInsertBelowRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            ApplyReviewAction(control, _editApplicationService.InsertBelow);
        }
    }

    private void HandleReviewPaneCopyRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            ApplyReviewAction(control, _editApplicationService.CopyToClipboard);
        }
    }

    private void HandleReviewPaneOpenInNewDocumentRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            ApplyReviewAction(control, _editApplicationService.OpenInNewDocument);
        }
    }

    private void HandleReviewPaneRetryRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            RetryReviewRequest(control);
        }
    }

    private void HandleReviewPaneCancelRequested(object? sender, EventArgs e)
    {
        if (sender is ReviewPaneControl control)
        {
            CancelReviewRequest(control);
        }
    }

    private OperationResult ApplyReviewAction(ReviewPaneRegistration registration, Func<ReviewSessionState, OperationResult> action)
    {
        ReviewSessionState state = NormalizeReviewState(registration.State);
        registration.State = state;
        registration.Control.LoadState(state);

        OperationResult result = action(state);
        ReviewSessionState updatedState = CloneReviewState(registration.State);
        updatedState.StatusMessage = result.Message;
        updatedState.LastUpdatedLabel = BuildUpdatedLabel(result.Success ? "Action completed" : "Action blocked");
        updatedState.IsBusy = false;
        updatedState.CanCancel = false;
        registration.State = NormalizeReviewState(updatedState);
        registration.Control.LoadState(registration.State);
        registration.Pane.Visible = true;

        string status = result.Success ? "completed" : "blocked";
        _loggingService.LogInfo("Review pane action " + status + " for window " + registration.WindowHandle + ": " + result.Message);
        RuntimeDiagnostics.Write("Review pane action " + status + " for window " + registration.WindowHandle + ": " + result.Message);
        return result;
    }

    private void ApplyReviewAction(ReviewPaneControl control, Func<ReviewSessionState, OperationResult> action)
    {
        if (!TryGetReviewPaneRegistration(control, out ReviewPaneRegistration registration))
        {
            control.SetStatus("The review pane session is no longer available.");
            return;
        }

        ApplyReviewAction(registration, action);
    }

    private OperationResult RetryReviewRequest(ReviewPaneRegistration registration)
    {
        if (_retryReviewRequestHandler == null)
        {
            return UpdateReviewActionState(registration, CreateClientFailure("Retry is not available right now."));
        }

        OperationResult result = _retryReviewRequestHandler(registration.State);
        if (!result.Success)
        {
            return UpdateReviewActionState(registration, result);
        }

        return result;
    }

    private void RetryReviewRequest(ReviewPaneControl control)
    {
        if (!TryGetReviewPaneRegistration(control, out ReviewPaneRegistration registration))
        {
            control.SetStatus("The review pane session is no longer available.");
            return;
        }

        RetryReviewRequest(registration);
    }

    private OperationResult CancelReviewRequest(ReviewPaneRegistration registration)
    {
        if (_cancelRequestHandler == null)
        {
            return UpdateReviewActionState(registration, CreateClientFailure("Cancel is not available right now."));
        }

        OperationResult result = _cancelRequestHandler();
        if (!result.Success)
        {
            return UpdateReviewActionState(registration, result);
        }

        ReviewSessionState updatedState = CloneReviewState(registration.State);
        updatedState.StatusMessage = result.Message;
        updatedState.LastUpdatedLabel = BuildUpdatedLabel("Cancellation requested");
        updatedState.IsBusy = true;
        updatedState.CanCancel = false;
        updatedState.CanRetry = false;
        registration.State = NormalizeReviewState(updatedState);
        registration.Control.LoadState(registration.State);
        registration.Pane.Visible = true;

        _loggingService.LogInfo("Review request cancellation started for window " + registration.WindowHandle + ".");
        RuntimeDiagnostics.Write("Review request cancellation started for window " + registration.WindowHandle + ".");
        return result;
    }

    private void CancelReviewRequest(ReviewPaneControl control)
    {
        if (!TryGetReviewPaneRegistration(control, out ReviewPaneRegistration registration))
        {
            control.SetStatus("The review pane session is no longer available.");
            return;
        }

        CancelReviewRequest(registration);
    }

    private OperationResult UpdateReviewActionState(ReviewPaneRegistration registration, OperationResult result)
    {
        ReviewSessionState updatedState = CloneReviewState(registration.State);
        updatedState.StatusMessage = result.Message;
        updatedState.LastUpdatedLabel = BuildUpdatedLabel("Status updated");
        updatedState.IsBusy = false;
        updatedState.CanCancel = false;
        registration.State = NormalizeReviewState(updatedState);
        registration.Control.LoadState(registration.State);
        registration.Pane.Visible = true;
        return result;
    }

    private bool TryGetReviewPaneRegistration(ReviewPaneControl control, out ReviewPaneRegistration registration)
    {
        PruneClosedWindowRegistrations();

        foreach (ReviewPaneRegistration candidate in _reviewPanesByWindowHandle.Values)
        {
            if (ReferenceEquals(candidate.Control, control))
            {
                registration = candidate;
                return true;
            }
        }

        registration = null!;
        return false;
    }

    private void PruneClosedWindowRegistrations()
    {
        if (!TryGetActiveWindowHandles(out HashSet<int> activeWindowHandles))
        {
            return;
        }

        RemoveClosedReviewRegistrations(activeWindowHandles);
        RemoveClosedSettingsRegistrations(activeWindowHandles);
    }

    private bool TryGetActiveWindowHandles(out HashSet<int> activeHandles)
    {
        activeHandles = new HashSet<int>();

        try
        {
            foreach (Word.Window window in _application.Windows)
            {
                activeHandles.Add(window.Hwnd);
            }

            return true;
        }
        catch (COMException exception)
        {
            _loggingService.LogInfo("Skipping pane-prune refresh because Word is closing windows: " + exception.Message);
            return false;
        }
    }

    private void RemoveClosedReviewRegistrations(HashSet<int> activeWindowHandles)
    {
        List<int> staleHandles = _reviewPanesByWindowHandle.Keys.Where(handle => !activeWindowHandles.Contains(handle)).ToList();
        foreach (int staleHandle in staleHandles)
        {
            ReviewPaneRegistration registration = _reviewPanesByWindowHandle[staleHandle];
            registration.Pane.VisibleChanged -= HandleReviewPaneVisibleChanged;
            _customTaskPanes.Remove(registration.Pane);
            _reviewPanesByWindowHandle.Remove(staleHandle);
            _loggingService.LogInfo("Removed stale review pane registration for closed window " + staleHandle + ".");
            RuntimeDiagnostics.Write("Removed stale review pane registration for closed window " + staleHandle + ".");
        }
    }

    private void RemoveClosedSettingsRegistrations(HashSet<int> activeWindowHandles)
    {
        List<int> staleHandles = _settingsPanesByWindowHandle.Keys.Where(handle => !activeWindowHandles.Contains(handle)).ToList();
        foreach (int staleHandle in staleHandles)
        {
            SettingsPaneRegistration registration = _settingsPanesByWindowHandle[staleHandle];
            registration.Pane.VisibleChanged -= HandleSettingsPaneVisibleChanged;
            _customTaskPanes.Remove(registration.Pane);
            _settingsPanesByWindowHandle.Remove(staleHandle);
            _loggingService.LogInfo("Removed stale settings pane registration for closed window " + staleHandle + ".");
            RuntimeDiagnostics.Write("Removed stale settings pane registration for closed window " + staleHandle + ".");
        }
    }

    private static string ResolveSourceDocumentName(ReviewSessionState state)
    {
        if (!string.IsNullOrWhiteSpace(state.SourceDocumentName))
        {
            return state.SourceDocumentName;
        }

        if (!string.IsNullOrWhiteSpace(state.SourceContext?.DocumentName))
        {
            return state.SourceContext!.DocumentName;
        }

        return "Unsaved Word document";
    }

    private static string ResolveSourceScopeLabel(ReviewSessionState state)
    {
        if (!string.IsNullOrWhiteSpace(state.SourceScopeLabel))
        {
            return state.SourceScopeLabel;
        }

        if (state.SourceContext == null)
        {
            return "Waiting for a request";
        }

        return state.SourceContext.HasSelection ? "Selection" : "Current Paragraph";
    }

    private static string ResolveLastUpdatedLabel(ReviewSessionState state)
    {
        if (!string.IsNullOrWhiteSpace(state.LastUpdatedLabel))
        {
            return state.LastUpdatedLabel;
        }

        if (state.IsBusy)
        {
            return BuildUpdatedLabel("Sending request");
        }

        if (state.HasGeneratedResult)
        {
            return BuildUpdatedLabel("Result ready");
        }

        return BuildUpdatedLabel("Pane refreshed");
    }

    private static string BuildUpdatedLabel(string prefix)
    {
        return prefix + " at " + DateTime.Now.ToString("HH:mm:ss");
    }

    private static ReviewSessionState CreatePlaceholderReviewState()
    {
        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.ImproveWriting,
            ActionName = "Review Result",
            ModelName = "No result generated yet",
            SourcePreview = "Selected source text will appear here after you run an AI command.",
            GeneratedPreview = "Generated AI output will appear here after you run an AI command.",
            StatusMessage = "Pane ready. Run an AI command to generate a review result for this Word window.",
            ContextMessage = "Results stay available in this pane for the current Word window until you replace them with a new request.",
            SourceDocumentName = "No document context captured yet",
            SourceScopeLabel = "Waiting for a request",
            LastUpdatedLabel = "Session start",
            IsBusy = false,
            HasGeneratedResult = false,
            CanRetry = false,
            CanCancel = false,
            CanApplyToSourceContext = false,
        };
    }

    private static ReviewSessionState CreateContextPreviewState(DocumentContext context)
    {
        return new ReviewSessionState
        {
            PromptMode = AiPromptMode.ImproveWriting,
            ActionName = "Review Result",
            ModelName = "No result generated yet",
            SourcePreview = context.HasSelection
                ? context.SelectedText
                : context.CurrentParagraphText,
            GeneratedPreview = "No generated text is available yet.",
            StatusMessage = context.HasSelection
                ? "Selection captured from Word. Choose an AI mode to generate a revised preview."
                : "No text is selected. Select text first, or run an AI mode and choose the current paragraph when prompted.",
            ContextMessage = context.HasSelection
                ? "This pane is showing the current selection from Word. No text will be changed until you explicitly apply a generated result."
                : "The current paragraph is available, but Replace Selection and Insert Below require a generated result with a captured source context.",
            SourceDocumentName = string.IsNullOrWhiteSpace(context.DocumentName) ? "Unsaved Word document" : context.DocumentName,
            SourceScopeLabel = context.HasSelection ? "Selection" : "Current Paragraph",
            LastUpdatedLabel = BuildUpdatedLabel("Preview refreshed"),
            IsBusy = false,
            HasGeneratedResult = false,
            CanRetry = false,
            CanCancel = false,
            CanApplyToSourceContext = false,
            SourceContext = context,
        };
    }

    private static ReviewSessionState CloneReviewState(ReviewSessionState state)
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

    private void HandleReviewPaneVisibleChanged(object sender, EventArgs e)
    {
        if (sender is not CustomTaskPane pane)
        {
            return;
        }

        if (pane.Visible)
        {
            RefreshActiveWindowPaneState();
        }

        string state = pane.Visible ? "visible" : "hidden";
        _loggingService.LogInfo("Review pane visibility changed to " + state + ".");
        RuntimeDiagnostics.Write("Review pane visibility changed to " + state + ".");
    }

    private void HandleSettingsPaneVisibleChanged(object sender, EventArgs e)
    {
        if (sender is not CustomTaskPane pane)
        {
            return;
        }

        string state = pane.Visible ? "visible" : "hidden";
        _loggingService.LogInfo("Settings pane visibility changed to " + state + ".");
        RuntimeDiagnostics.Write("Settings pane visibility changed to " + state + ".");
    }

    private OperationResult CreateFailure(string message, Exception exception)
    {
        _loggingService.LogError(message, exception);
        RuntimeDiagnostics.Write(message + " Exception: " + exception.Message);
        return new OperationResult
        {
            Success = false,
            Message = message
        };
    }

    private static OperationResult CreateClientFailure(string message)
    {
        return new OperationResult
        {
            Success = false,
            Message = message,
        };
    }

    private static OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message
        };
    }

    private sealed class ReviewPaneRegistration
    {
        public ReviewPaneRegistration(int windowHandle, CustomTaskPane pane, ReviewPaneControl control)
        {
            WindowHandle = windowHandle;
            Pane = pane;
            Control = control;
        }

        public int WindowHandle { get; }

        public CustomTaskPane Pane { get; }

        public ReviewPaneControl Control { get; }

        public ReviewSessionState State { get; set; } = CreatePlaceholderReviewState();
    }

    private sealed class SettingsPaneRegistration
    {
        public SettingsPaneRegistration(int windowHandle, CustomTaskPane pane, SettingsControl control)
        {
            WindowHandle = windowHandle;
            Pane = pane;
            Control = control;
        }

        public int WindowHandle { get; }

        public CustomTaskPane Pane { get; }

        public SettingsControl Control { get; }
    }
}


































using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Threading;
using WordAiAddin.Infrastructure;
using WordAiAddin.Models;
using WordAiAddin.Services;
using WordAiAddin.Utilities;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddin
{
    public partial class ThisAddIn
    {
        private LoggingService? _loggingService;
        private WordDocumentService? _wordDocumentService;
        private SettingsService? _settingsService;
        private ResponseParserService? _responseParserService;
        private PromptBuilderService? _promptBuilderService;
        private OpenRouterClient? _openRouterClient;
        private LocalChatCompletionProvider? _localChatCompletionProvider;
        private ChatCompletionService? _chatCompletionService;
        private EquationService? _equationService;
        private EditApplicationService? _editApplicationService;
        private TaskPaneManagerService? _taskPaneManagerService;
        private RibbonCommandService? _ribbonCommandService;

        internal LoggingService? LoggingService => _loggingService;

        internal WordDocumentService? WordDocumentService => _wordDocumentService;

        internal SettingsService? SettingsService => _settingsService;

        internal PromptBuilderService? PromptBuilderService => _promptBuilderService;

        internal OpenRouterClient? OpenRouterClient => _openRouterClient;

        internal ChatCompletionService? ChatCompletionService => _chatCompletionService;

        internal EquationService? EquationService => _equationService;

        internal EditApplicationService? EditApplicationService => _editApplicationService;

        internal TaskPaneManagerService? TaskPaneManagerService => _taskPaneManagerService;

        internal RibbonCommandService? RibbonCommandService => _ribbonCommandService;

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            RuntimeDiagnostics.Write("ThisAddIn_Startup entered.");

            var loggingService = new LoggingService();
            LoggingInitializationResult initialization = loggingService.Initialize();
            _loggingService = loggingService;

            var secureStorage = new SecureStorage();
            _settingsService = new SettingsService(loggingService, secureStorage);
            _responseParserService = new ResponseParserService();
            _promptBuilderService = new PromptBuilderService();
            _openRouterClient = new OpenRouterClient(loggingService, _responseParserService);
            _localChatCompletionProvider = new LocalChatCompletionProvider(loggingService, _responseParserService);
            _chatCompletionService = new ChatCompletionService(_openRouterClient, _localChatCompletionProvider);
            OperationResult<AppSettings> settingsLoadResult = _settingsService.LoadSettings();
            if (!settingsLoadResult.Success)
            {
                loggingService.LogError("Initial settings load failed: " + settingsLoadResult.Message);
            }

            _wordDocumentService = new WordDocumentService(this.Application, loggingService);
            _equationService = new EquationService(this.Application, loggingService, _wordDocumentService, _chatCompletionService);
            _editApplicationService = new EditApplicationService(loggingService, _wordDocumentService, _equationService!);
            _taskPaneManagerService = new TaskPaneManagerService(this.CustomTaskPanes, this.Application, loggingService, _settingsService, _chatCompletionService, _editApplicationService, _wordDocumentService);
            _ribbonCommandService = new RibbonCommandService(loggingService, _taskPaneManagerService, _wordDocumentService, _settingsService, _chatCompletionService, _promptBuilderService, _equationService!);
            _taskPaneManagerService.ConfigureRequestActions(_ribbonCommandService.RetryReviewState, _ribbonCommandService.CancelActiveRequest, state => state.UsesEquationWorkflow ? _ribbonCommandService.BeginInsertAiEquationRequest() : _ribbonCommandService.BeginPromptModeRequest(state.PromptMode, state.CustomInstruction, false));
            this.Application.WindowSelectionChange += Application_WindowSelectionChange;

            loggingService.LogInfo("ThisAddIn startup completed. Log path: " + initialization.SessionLogPath);
            RuntimeDiagnostics.Write("ThisAddIn_Startup completed.");

            RunTaskPaneVerificationIfRequested();
            RunDocumentServiceVerificationIfRequested();
            RunSettingsVerificationIfRequested();
            RunOpenRouterVerificationIfRequested();
            RunLocalProviderVerificationIfRequested();
            RunImproveWritingVerificationIfRequested();
            RunPromptModesVerificationIfRequested();
            RunApplyActionsVerificationIfRequested();
            RunGuardrailsVerificationIfRequested();
            RunLoggingVerificationIfRequested();
            RunUxStabilityVerificationIfRequested();
            RunEquationVerificationIfRequested();
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            this.Application.WindowSelectionChange -= Application_WindowSelectionChange;
            _loggingService?.LogInfo("ThisAddIn shutdown completed.");
            RuntimeDiagnostics.Write("ThisAddIn_Shutdown completed.");
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            RuntimeDiagnostics.Write("CreateRibbonExtensibilityObject invoked.");
            _loggingService?.LogInfo("Creating ribbon extensibility object.");

            return Globals.Factory.GetRibbonFactory().CreateRibbonManager(
                new Microsoft.Office.Tools.Ribbon.IRibbonExtension[]
                {
                    new Ribbon.AiRibbon()
                });
        }

        private void Application_WindowSelectionChange(Word.Selection selection)
        {
            _wordDocumentService?.CaptureSelectionSnapshot(selection);
            _taskPaneManagerService?.RefreshActiveWindowPaneState();
        }

        private void RunTaskPaneVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_TASK_PANE"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Task pane auto-verification requested.");
            _loggingService?.LogInfo("Task pane auto-verification requested.");

            EnsureVerificationDocumentExists();
            _taskPaneManagerService?.ShowOrFocusReviewPane();
            _taskPaneManagerService?.ShowOrFocusReviewPane();
            _taskPaneManagerService?.FocusReviewPane();
            CreateAdditionalVerificationDocument();
            _taskPaneManagerService?.ShowOrFocusReviewPane();
        }

        private void RunDocumentServiceVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_DOCUMENT_SERVICE"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Document service auto-verification requested.");
            _loggingService?.LogInfo("Document service auto-verification requested.");

            if (_wordDocumentService == null)
            {
                WriteDocumentVerificationResult("Initialization", false, "Word document service is not available.");
                return;
            }

            Word.Document? verificationDocument = null;
            Word.Document? resultDocument = null;

            try
            {
                verificationDocument = CreateDocumentServiceVerificationDocument();
                SeedDocumentServiceVerificationDocument(verificationDocument);

                if (SelectExactText(verificationDocument, "Milestone three selection."))
                {
                    VerifyDocumentResult(
                        "GetSelectedText single paragraph",
                        _wordDocumentService.GetSelectedText(),
                        result => result.Success && string.Equals(result.Data, "Milestone three selection.", StringComparison.Ordinal));
                }

                SelectFirstTwoParagraphs(verificationDocument);
                string expectedMultiParagraph = string.Join(
                    Environment.NewLine,
                    "Milestone three selection.",
                    "Second paragraph for fallback testing.");
                VerifyDocumentResult(
                    "GetSelectedText multi paragraph",
                    _wordDocumentService.GetSelectedText(),
                    result => result.Success && string.Equals(result.Data, expectedMultiParagraph, StringComparison.Ordinal));

                CollapseSelectionToParagraphStart(verificationDocument, 2);
                VerifyDocumentResult(
                    "GetSelectedText empty selection",
                    _wordDocumentService.GetSelectedText(),
                    result => !result.Success && result.Message.IndexOf("Please select some text first", StringComparison.Ordinal) >= 0);
                VerifyDocumentResult(
                    "GetCurrentParagraphText",
                    _wordDocumentService.GetCurrentParagraphText(),
                    result => result.Success && string.Equals(result.Data, "Second paragraph for fallback testing.", StringComparison.Ordinal));

                if (SelectExactText(verificationDocument, "Milestone three selection."))
                {
                    VerifyDocumentResult(
                        "ReplaceSelectedText",
                        _wordDocumentService.ReplaceSelectedText("Selection replaced successfully."),
                        result => result.Success);
                    VerifyDocumentContains(
                        verificationDocument,
                        "Selection replaced successfully.",
                        "ReplaceSelectedText content check");
                }

                if (SelectExactText(verificationDocument, "Selection replaced successfully."))
                {
                    VerifyDocumentResult(
                        "InsertTextBelowSelection",
                        _wordDocumentService.InsertTextBelowSelection("Inserted below selection."),
                        result => result.Success);
                    VerifyDocumentContains(
                        verificationDocument,
                        "Inserted below selection.",
                        "InsertTextBelowSelection content check");
                }

                if (SelectExactText(verificationDocument, "Second paragraph for fallback testing."))
                {
                    VerifyDocumentResult(
                        "Protected document preview",
                        _wordDocumentService.GetSelectedText(),
                        result => result.Success && string.Equals(result.Data, "Second paragraph for fallback testing.", StringComparison.Ordinal));
                }

                verificationDocument.Protect(Word.WdProtectionType.wdAllowOnlyReading);
                if (SelectExactText(verificationDocument, "Second paragraph for fallback testing."))
                {
                    VerifyDocumentResult(
                        "Protected document replace blocked",
                        _wordDocumentService.ReplaceSelectedText("This should not be applied."),
                        result => !result.Success && result.Message.IndexOf("previewed but not inserted", StringComparison.Ordinal) >= 0);
                    VerifyDocumentResult(
                        "Protected document insert blocked",
                        _wordDocumentService.InsertTextBelowSelection("This should not be inserted."),
                        result => !result.Success && result.Message.IndexOf("previewed but not inserted", StringComparison.Ordinal) >= 0);
                }

                OperationResult<DocumentContext> createDocumentResult = _wordDocumentService.CreateNewDocumentWithText("Fresh document output.");
                VerifyDocumentResult(
                    "CreateNewDocumentWithText",
                    createDocumentResult,
                    result => result.Success && result.Data != null);
                if (createDocumentResult.Success)
                {
                    resultDocument = this.Application.ActiveDocument;
                    VerifyDocumentContains(resultDocument, "Fresh document output.", "CreateNewDocumentWithText content check");
                }
            }
            catch (Exception exception)
            {
                WriteDocumentVerificationResult("Document service auto-verification", false, exception.Message);
                _loggingService?.LogError("Document service auto-verification failed.", exception);
            }
            finally
            {
                CloseVerificationDocument(resultDocument);
                CloseVerificationDocument(verificationDocument);
            }
        }

        private void RunSettingsVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_SETTINGS"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Settings auto-verification requested.");
            _loggingService?.LogInfo("Settings auto-verification requested.");

            if (_settingsService == null || _taskPaneManagerService == null || _loggingService == null)
            {
                WriteSettingsVerificationResult("Initialization", false, "Settings services are not available.");
                return;
            }

            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-SettingsVerification-" + Guid.NewGuid().ToString("N"));

            try
            {
                Directory.CreateDirectory(verificationRoot);
                EnsureVerificationDocumentExists();
                VerifySettingsResult(
                    "Settings pane opens",
                    _taskPaneManagerService.ShowOrFocusSettingsPane(),
                    result => result.Success);

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));

                const string TestApiKey = "milestone4-verification-placeholder";
                var candidate = AppSettings.CreateDefaults();
                candidate.DefaultModel = "openai/gpt-4.1-mini";
                candidate.TimeoutSeconds = 45;
                candidate.MaxInputCharacters = 8000;
                candidate.HttpReferer = "https://localhost/wordai";
                candidate.XTitle = "WordAiAddin Milestone 4";
                candidate.DefaultMode = AiPromptMode.GrammarFix;
                candidate.Temperature = 0.3D;
                candidate.TopP = 0.9D;
                candidate.MaxTokens = 1200;
                candidate.DebugLoggingEnabled = true;

                VerifySettingsResult(
                    "Save settings",
                    verificationSettingsService.SaveSettings(candidate, TestApiKey, true),
                    result => result.Success);

                VerifySettingsResult(
                    "Reload settings",
                    verificationSettingsService.LoadSettings(),
                    result =>
                        result.Success &&
                        result.Data != null &&
                        string.Equals(result.Data.OpenRouterBaseUrl, "https://openrouter.ai/api/v1", StringComparison.Ordinal) &&
                        string.Equals(result.Data.ChatCompletionsPath, "/chat/completions", StringComparison.Ordinal) &&
                        string.Equals(result.Data.DefaultModel, "openai/gpt-4.1-mini", StringComparison.Ordinal) &&
                        result.Data.TimeoutSeconds == 45 &&
                        result.Data.MaxInputCharacters == 8000 &&
                        string.Equals(result.Data.HttpReferer, "https://localhost/wordai", StringComparison.Ordinal) &&
                        string.Equals(result.Data.XTitle, "WordAiAddin Milestone 4", StringComparison.Ordinal) &&
                        result.Data.DefaultMode == AiPromptMode.GrammarFix &&
                        result.Data.DebugLoggingEnabled &&
                        result.Data.HasStoredApiKey &&
                        !string.IsNullOrWhiteSpace(result.Data.MaskedApiKey) &&
                        result.Data.MaskedApiKey.IndexOf(TestApiKey, StringComparison.Ordinal) < 0);

                AppSettings invalidBaseUrlSettings = candidate.Clone();
                invalidBaseUrlSettings.OpenRouterBaseUrl = "not-a-valid-url";
                VerifySettingsResult(
                    "Invalid base URL blocked",
                    verificationSettingsService.SaveSettings(invalidBaseUrlSettings, string.Empty, false),
                    result => !result.Success && result.Message.IndexOf("Base URL", StringComparison.Ordinal) >= 0);

                AppSettings missingRequiredSettings = candidate.Clone();
                missingRequiredSettings.DefaultModel = string.Empty;
                VerifySettingsResult(
                    "Required fields blocked",
                    verificationSettingsService.SaveSettings(missingRequiredSettings, string.Empty, false),
                    result => !result.Success && result.Message.IndexOf("Default model", StringComparison.Ordinal) >= 0);

                VerifySettingsResult(
                    "Reset settings",
                    verificationSettingsService.ResetToDefaults(),
                    result => result.Success);

                AppSettings defaults = AppSettings.CreateDefaults();
                VerifySettingsResult(
                    "Defaults restored",
                    verificationSettingsService.LoadSettings(),
                    result =>
                        result.Success &&
                        result.Data != null &&
                        string.Equals(result.Data.OpenRouterBaseUrl, defaults.OpenRouterBaseUrl, StringComparison.Ordinal) &&
                        string.Equals(result.Data.ChatCompletionsPath, defaults.ChatCompletionsPath, StringComparison.Ordinal) &&
                        result.Data.TimeoutSeconds == defaults.TimeoutSeconds &&
                        result.Data.MaxInputCharacters == defaults.MaxInputCharacters &&
                        result.Data.DebugLoggingEnabled == defaults.DebugLoggingEnabled &&
                        !result.Data.HasStoredApiKey);

                VerifySessionLogDoesNotContainSecret(TestApiKey);
            }
            catch (Exception exception)
            {
                WriteSettingsVerificationResult("Settings auto-verification", false, exception.Message);
                _loggingService.LogError("Settings auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService.LogError("Failed to clean up settings verification files.", cleanupException);
                }
            }
        }

        private void RunOpenRouterVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_OPENROUTER"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("OpenRouter auto-verification requested.");
            _loggingService?.LogInfo("OpenRouter auto-verification requested.");

            if (_openRouterClient == null || _loggingService == null)
            {
                WriteOpenRouterVerificationResult("Initialization", false, "OpenRouter services are not available.");
                return;
            }

            const string VerificationApiKey = "milestone5-verification-placeholder";

            try
            {
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"provider\":{\"name\":\"LocalProvider\"},\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"CONNECTED\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.Unauthorized, "{\"error\":{\"code\":\"invalid_api_key\",\"message\":\"Invalid credentials\"}}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"choices\":[]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"CONNECTED\"}}]}", 2500);
                server.EnqueueJsonResponse(HttpStatusCode.NotFound, "{\"error\":{\"message\":\"Not found\"}}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"CONNECTED\"}}]}", 2500);

                AppSettings settings = CreateOpenRouterVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));

                AiResult successResult = _openRouterClient.TestConnectionAsync(settings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Structured parsing of normal response",
                    successResult,
                    result =>
                        result.Success &&
                        string.Equals(result.OutputText, "CONNECTED", StringComparison.Ordinal) &&
                        string.Equals(result.ModelUsed, "openai/gpt-4.1-mini", StringComparison.Ordinal) &&
                        string.Equals(result.ProviderUsed, "LocalProvider", StringComparison.Ordinal));

                bool requestCaptured = server.CapturedRequests.Count > 0 &&
                    string.Equals(server.CapturedRequests[0].Method, "POST", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(server.CapturedRequests[0].RawUrl, "/chat/completions", StringComparison.Ordinal) &&
                    string.Equals(server.CapturedRequests[0].AuthorizationHeader, "Bearer " + VerificationApiKey, StringComparison.Ordinal) &&
                    string.Equals(server.CapturedRequests[0].HttpRefererHeader, settings.HttpReferer, StringComparison.Ordinal) &&
                    string.Equals(server.CapturedRequests[0].XTitleHeader, settings.XTitle, StringComparison.Ordinal) &&
                    server.CapturedRequests[0].Body.IndexOf("\"model\":\"openai/gpt-4.1-mini\"", StringComparison.Ordinal) >= 0 &&
                    server.CapturedRequests[0].Body.IndexOf("\"messages\"", StringComparison.Ordinal) >= 0;
                WriteOpenRouterVerificationResult(
                    "Request shape and headers",
                    requestCaptured,
                    requestCaptured ? "OpenAI-compatible request body and required headers were sent." : "Expected request body or headers were missing.");

                AiResult invalidKeyResult = _openRouterClient.TestConnectionAsync(settings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Invalid API key handled",
                    invalidKeyResult,
                    result => !result.Success && result.ErrorCode.IndexOf("invalid", StringComparison.OrdinalIgnoreCase) >= 0 && result.ErrorMessage.IndexOf("API key", StringComparison.OrdinalIgnoreCase) >= 0);

                AiResult malformedResponseResult = _openRouterClient.TestConnectionAsync(settings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Malformed response handled",
                    malformedResponseResult,
                    result => !result.Success && string.Equals(result.ErrorCode, "empty_or_malformed_response", StringComparison.Ordinal));

                AppSettings timeoutSettings = settings.Clone();
                timeoutSettings.TimeoutSeconds = 1;
                AiResult timeoutResult = _openRouterClient.TestConnectionAsync(timeoutSettings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Timeout handled",
                    timeoutResult,
                    result => !result.Success && string.Equals(result.ErrorCode, "timeout", StringComparison.Ordinal));

                AppSettings wrongPathSettings = settings.Clone();
                wrongPathSettings.ChatCompletionsPath = "/wrong-path";
                AiResult wrongPathResult = _openRouterClient.TestConnectionAsync(wrongPathSettings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Wrong base URL or path handled",
                    wrongPathResult,
                    result => !result.Success && result.ErrorMessage.IndexOf("endpoint", StringComparison.OrdinalIgnoreCase) >= 0);

                AppSettings unreachableSettings = settings.Clone();
                unreachableSettings.OpenRouterBaseUrl = "http://does-not-exist.invalid";
                AiResult unreachableResult = _openRouterClient.TestConnectionAsync(unreachableSettings, VerificationApiKey, CancellationToken.None).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Unreachable network endpoint handled",
                    unreachableResult,
                    result => !result.Success && (string.Equals(result.ErrorCode, "network_error", StringComparison.Ordinal) || string.Equals(result.ErrorCode, "timeout", StringComparison.Ordinal)));

                using var cancellationSource = new CancellationTokenSource();
                cancellationSource.CancelAfter(100);
                AiResult cancelledResult = _openRouterClient.TestConnectionAsync(timeoutSettings, VerificationApiKey, cancellationSource.Token).GetAwaiter().GetResult();
                VerifyAiResult(
                    "Caller cancellation handled",
                    cancelledResult,
                    result => !result.Success && string.Equals(result.ErrorCode, "cancelled", StringComparison.Ordinal));
            }
            catch (Exception exception)
            {
                WriteOpenRouterVerificationResult("OpenRouter auto-verification", false, exception.Message);
                _loggingService.LogError("OpenRouter auto-verification failed.", exception);
            }
        }

        private void RunLocalProviderVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_LOCAL_PROVIDER"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Local provider auto-verification requested.");
            _loggingService?.LogInfo("Local provider auto-verification requested.");

            if (_chatCompletionService == null ||
                _loggingService == null ||
                _wordDocumentService == null ||
                _taskPaneManagerService == null ||
                _promptBuilderService == null ||
                _equationService == null)
            {
                WriteLocalProviderVerificationResult("Initialization", false, "Local-provider services are not available.");
                return;
            }

            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-LocalProviderVerification-" + Guid.NewGuid().ToString("N"));

            Word.Document? verificationDocument = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"unsloth/gemma-4-E4B-it-GGUF\",\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"CONNECTED\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"unsloth/gemma-4-E4B-it-GGUF\",\"choices\":[{\"message\":{\"content\":\"CONNECTED\"}}]}", 2500);
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"unsloth/gemma-4-E4B-it-GGUF\",\"choices\":[{\"message\":{\"content\":\"This paragraph has improved clarity and structure through the local provider while preserving the original meaning.\"}}]}");

                AppSettings settings = CreateLocalVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                AiResult successResult = _chatCompletionService.TestConnectionAsync(settings, string.Empty, CancellationToken.None).GetAwaiter().GetResult();
                VerifyLocalProviderResult(
                    "Local test connection succeeded",
                    successResult,
                    result =>
                        result.Success &&
                        string.Equals(result.OutputText, "CONNECTED", StringComparison.Ordinal) &&
                        string.Equals(result.ModelUsed, "unsloth/gemma-4-E4B-it-GGUF", StringComparison.Ordinal));

                bool requestCaptured = server.CapturedRequests.Count > 0 &&
                    string.Equals(server.CapturedRequests[0].Method, "POST", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(server.CapturedRequests[0].RawUrl, "/chat/completions", StringComparison.Ordinal) &&
                    string.IsNullOrWhiteSpace(server.CapturedRequests[0].AuthorizationHeader) &&
                    server.CapturedRequests[0].Body.IndexOf("\"model\":\"unsloth/gemma-4-E4B-it-GGUF\"", StringComparison.Ordinal) >= 0 &&
                    server.CapturedRequests[0].Body.IndexOf("\"messages\"", StringComparison.Ordinal) >= 0;
                WriteLocalProviderVerificationResult(
                    "Local request shape and optional auth",
                    requestCaptured,
                    requestCaptured ? "OpenAI-compatible request body reached the local endpoint without a bearer token." : "The expected local request shape was not captured.");

                AppSettings timeoutSettings = settings.Clone();
                timeoutSettings.TimeoutSeconds = 1;
                AiResult timeoutResult = _chatCompletionService.TestConnectionAsync(timeoutSettings, string.Empty, CancellationToken.None).GetAwaiter().GetResult();
                VerifyLocalProviderResult(
                    "Local timeout handled",
                    timeoutResult,
                    result => !result.Success && string.Equals(result.ErrorCode, "timeout", StringComparison.Ordinal));

                AppSettings unreachableSettings = settings.Clone();
                unreachableSettings.BaseUrl = "http://127.0.0.1:1";
                AiResult unreachableResult = _chatCompletionService.TestConnectionAsync(unreachableSettings, string.Empty, CancellationToken.None).GetAwaiter().GetResult();
                VerifyLocalProviderResult(
                    "Local unavailable endpoint handled",
                    unreachableResult,
                    result => !result.Success && string.Equals(result.ErrorCode, "network_error", StringComparison.Ordinal));

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                VerifySettingsResult(
                    "Local verification settings save",
                    verificationSettingsService.SaveSettings(settings, string.Empty, false),
                    result => result.Success);

                verificationDocument = CreateImproveWritingVerificationDocument();
                SeedImproveWritingVerificationDocument(verificationDocument);
                bool selected = SelectExactText(verificationDocument, "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.");
                WriteLocalProviderVerificationResult(
                    "Local Improve Writing selection",
                    selected,
                    selected ? "Local-provider verification text selected." : "Could not select the Local-provider verification text.");
                if (!selected)
                {
                    return;
                }

                var verificationCommandService = new RibbonCommandService(
                    _loggingService,
                    _taskPaneManagerService,
                    _wordDocumentService,
                    verificationSettingsService,
                    _chatCompletionService,
                    _promptBuilderService,
                    _equationService);

                verificationCommandService.RunImproveWritingAsync().GetAwaiter().GetResult();

                bool improveWritingCaptured = server.CapturedRequests.Count > 2 &&
                    server.CapturedRequests[2].Body.IndexOf("Task: Improve Writing", StringComparison.Ordinal) >= 0 &&
                    server.CapturedRequests[2].Body.IndexOf("This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.", StringComparison.Ordinal) >= 0;
                WriteLocalProviderVerificationResult(
                    "Local Improve Writing prompt routing",
                    improveWritingCaptured,
                    improveWritingCaptured ? "Improve Writing prompt and selected source text reached the local endpoint." : "The Local Improve Writing request body did not contain the expected prompt and source text.");

                VerifyReviewState(
                    "Local Improve Writing review-pane update",
                    state =>
                        state.SourcePreview.IndexOf("This is the original paragraph for milestone six verification.", StringComparison.Ordinal) >= 0 &&
                        state.GeneratedPreview.IndexOf("local provider", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        string.Equals(state.ActionName, "Improve Writing", StringComparison.Ordinal));
            }
            catch (Exception exception)
            {
                WriteLocalProviderVerificationResult("Local provider auto-verification", false, exception.Message);
                _loggingService.LogError("Local provider auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService.LogError("Failed to clean up Local provider verification files.", cleanupException);
                }

                CloseVerificationDocument(verificationDocument);
            }
        }

        private void RunImproveWritingVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_IMPROVE_WRITING"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Improve Writing auto-verification requested.");
            _loggingService?.LogInfo("Improve Writing auto-verification requested.");

            if (_loggingService == null ||
                _wordDocumentService == null ||
                _taskPaneManagerService == null ||
                _openRouterClient == null ||
                _promptBuilderService == null)
            {
                WriteImproveWritingVerificationResult("Initialization", false, "Milestone 6 services are not available.");
                return;
            }

            const string VerificationApiKey = "milestone6-verification-placeholder";
            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-ImproveWritingVerification-" + Guid.NewGuid().ToString("N"));

            Word.Document? verificationDocument = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This paragraph has improved clarity, grammar, and flow while preserving the original meaning.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"choices\":[]}");

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                AppSettings settings = CreateImproveWritingVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                VerifySettingsResult(
                    "Milestone 6 settings save",
                    verificationSettingsService.SaveSettings(settings, VerificationApiKey, true),
                    result => result.Success);

                verificationDocument = CreateImproveWritingVerificationDocument();
                SeedImproveWritingVerificationDocument(verificationDocument);
                bool selected = SelectExactText(verificationDocument, "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.");
                WriteImproveWritingVerificationResult(
                    "Verification selection",
                    selected,
                    selected ? "Improve Writing verification text selected." : "Improve Writing verification text could not be selected.");
                if (!selected)
                {
                    return;
                }

                var verificationCommandService = new RibbonCommandService(
                    _loggingService,
                    _taskPaneManagerService,
                    _wordDocumentService,
                    verificationSettingsService,
                    _chatCompletionService!,
                    _promptBuilderService,
                    _equationService!);

                verificationCommandService.RunImproveWritingAsync().GetAwaiter().GetResult();

                bool requestBodyCaptured = server.CapturedRequests.Count > 0 &&
                    server.CapturedRequests[0].Body.IndexOf("Task: Improve Writing", StringComparison.Ordinal) >= 0 &&
                    server.CapturedRequests[0].Body.IndexOf("Return only the revised text.", StringComparison.Ordinal) >= 0 &&
                    server.CapturedRequests[0].Body.IndexOf("This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.", StringComparison.Ordinal) >= 0;
                WriteImproveWritingVerificationResult(
                    "Prompt construction",
                    requestBodyCaptured,
                    requestBodyCaptured ? "Improve Writing prompt and selected source text were sent to OpenRouter." : "Prompt body did not contain the expected Improve Writing content.");

                VerifyReviewState(
                    "Successful review-pane update",
                    state =>
                        state.SourcePreview.IndexOf("This is the original paragraph for milestone six verification.", StringComparison.Ordinal) >= 0 &&
                        state.GeneratedPreview.IndexOf("improved clarity, grammar, and flow", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        state.StatusMessage.IndexOf("Preview only", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        string.Equals(state.ActionName, "Improve Writing", StringComparison.Ordinal));

                SelectExactText(verificationDocument, "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.");
                verificationCommandService.RunImproveWritingAsync().GetAwaiter().GetResult();
                VerifyReviewState(
                    "Empty response handled safely",
                    state =>
                        string.IsNullOrWhiteSpace(state.GeneratedPreview) &&
                        state.StatusMessage.IndexOf("empty", StringComparison.OrdinalIgnoreCase) >= 0);
            }
            catch (Exception exception)
            {
                WriteImproveWritingVerificationResult("Milestone 6 auto-verification", false, exception.Message);
                _loggingService.LogError("Improve Writing auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService.LogError("Failed to clean up Improve Writing verification files.", cleanupException);
                }

                CloseVerificationDocument(verificationDocument);
            }
        }

        private void RunPromptModesVerificationIfRequested()
        {
            string markerPath = Path.Combine(Path.GetTempPath(), "WordAiAddin-PromptModesVerification.flag");
            bool requested = string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_PROMPT_MODES"), "1", StringComparison.Ordinal) ||
                File.Exists(markerPath);
            if (!requested)
            {
                return;
            }

            try
            {
                if (File.Exists(markerPath))
                {
                    File.Delete(markerPath);
                }
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to clear the Milestone 8 verification marker file.", exception);
            }

            RuntimeDiagnostics.Write("Prompt modes auto-verification requested.");
            _loggingService?.LogInfo("Prompt modes auto-verification requested.");

            if (_loggingService == null ||
                _wordDocumentService == null ||
                _taskPaneManagerService == null ||
                _openRouterClient == null ||
                _promptBuilderService == null)
            {
                WritePromptModesVerificationResult("Initialization", false, "Milestone 8 services are not available.");
                return;
            }

            const string VerificationApiKey = "milestone8-verification-placeholder";
            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-PromptModesVerification-" + Guid.NewGuid().ToString("N"));

            Word.Document? verificationDocument = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This paragraph now has improved clarity, grammar, and flow while preserving the original meaning.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"The present analysis demonstrates the same finding in a more formal academic style.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This revision states the same point with fewer words.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This revision adds a clearer explanation and a smoother transition while staying grounded in the source text.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This sentence needs better grammar and clearer flow.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This is now a concise academic note shaped by the custom instruction.\"}}]}");

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                AppSettings settings = CreatePromptModesVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                VerifySettingsResult(
                    "Milestone 8 settings save",
                    verificationSettingsService.SaveSettings(settings, VerificationApiKey, true),
                    result => result.Success);

                verificationDocument = CreateImproveWritingVerificationDocument();
                SeedImproveWritingVerificationDocument(verificationDocument);

                var verificationCommandService = new RibbonCommandService(
                    _loggingService,
                    _taskPaneManagerService,
                    _wordDocumentService,
                    verificationSettingsService,
                    _chatCompletionService!,
                    _promptBuilderService,
                    _equationService!);

                const string SourceText = "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.";
                var testCases = new[]
                {
                    new { Mode = AiPromptMode.ImproveWriting, ActionName = "Improve Writing", ExpectedTask = "Task: Improve Writing", ExpectedOutput = "improved clarity, grammar, and flow", CustomInstruction = string.Empty },
                    new { Mode = AiPromptMode.AcademicRewrite, ActionName = "Academic Rewrite", ExpectedTask = "Task: Academic Rewrite", ExpectedOutput = "formal academic style", CustomInstruction = string.Empty },
                    new { Mode = AiPromptMode.Shorten, ActionName = "Shorten", ExpectedTask = "Task: Shorten", ExpectedOutput = "fewer words", CustomInstruction = string.Empty },
                    new { Mode = AiPromptMode.Expand, ActionName = "Expand", ExpectedTask = "Task: Expand", ExpectedOutput = "clearer explanation", CustomInstruction = string.Empty },
                    new { Mode = AiPromptMode.GrammarFix, ActionName = "Grammar Fix", ExpectedTask = "Task: Grammar Fix", ExpectedOutput = "better grammar and clearer flow", CustomInstruction = string.Empty },
                    new { Mode = AiPromptMode.CustomPrompt, ActionName = "Custom Prompt", ExpectedTask = "Task: Custom Prompt", ExpectedOutput = "concise academic note", CustomInstruction = "Rewrite this as a concise academic note with a formal tone." },
                };

                for (int index = 0; index < testCases.Length; index++)
                {
                    bool selected = SelectExactText(verificationDocument, SourceText);
                    WritePromptModesVerificationResult(
                        testCases[index].ActionName + " selection",
                        selected,
                        selected ? testCases[index].ActionName + " source text selected." : "Could not select the shared verification text.");
                    if (!selected)
                    {
                        return;
                    }

                    verificationCommandService.RunPromptModeAsync(testCases[index].Mode, testCases[index].CustomInstruction).GetAwaiter().GetResult();

                    bool requestCaptured = server.CapturedRequests.Count > index &&
                        server.CapturedRequests[index].Body.IndexOf(testCases[index].ExpectedTask, StringComparison.Ordinal) >= 0 &&
                        server.CapturedRequests[index].Body.IndexOf(SourceText, StringComparison.Ordinal) >= 0 &&
                        (string.IsNullOrWhiteSpace(testCases[index].CustomInstruction) || server.CapturedRequests[index].Body.IndexOf(testCases[index].CustomInstruction, StringComparison.Ordinal) >= 0);
                    WritePromptModesVerificationResult(
                        testCases[index].ActionName + " prompt routing",
                        requestCaptured,
                        requestCaptured ? testCases[index].ActionName + " prompt and source text reached OpenRouter." : testCases[index].ActionName + " prompt body did not match expectations.");

                    VerifyPromptModesReviewState(
                        testCases[index].ActionName + " review-pane update",
                        state =>
                            state.PromptMode == testCases[index].Mode &&
                            string.Equals(state.ActionName, testCases[index].ActionName, StringComparison.Ordinal) &&
                            state.SourcePreview.IndexOf("milestone six verification", StringComparison.OrdinalIgnoreCase) >= 0 &&
                            state.GeneratedPreview.IndexOf(testCases[index].ExpectedOutput, StringComparison.OrdinalIgnoreCase) >= 0 &&
                            state.StatusMessage.IndexOf("Preview only", StringComparison.OrdinalIgnoreCase) >= 0);
                }

                bool switchingStable = server.CapturedRequests.Count == testCases.Length;
                WritePromptModesVerificationResult(
                    "Mode switching stability",
                    switchingStable,
                    switchingStable ? "All prompt modes completed sequentially in one session." : "One or more prompt modes did not complete in sequence.");
            }
            catch (Exception exception)
            {
                WritePromptModesVerificationResult("Milestone 8 auto-verification", false, exception.Message);
                _loggingService.LogError("Prompt modes auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService.LogError("Failed to clean up prompt modes verification files.", cleanupException);
                }

                CloseVerificationDocument(verificationDocument);
            }
        }

        private void RunApplyActionsVerificationIfRequested()
        {
            if (!string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_APPLY_ACTIONS"), "1", StringComparison.Ordinal))
            {
                return;
            }

            RuntimeDiagnostics.Write("Apply actions auto-verification requested.");
            _loggingService?.LogInfo("Apply actions auto-verification requested.");

            if (_loggingService == null || _wordDocumentService == null || _taskPaneManagerService == null)
            {
                WriteApplyActionsVerificationResult("Initialization", false, "Milestone 7 services are not available.");
                return;
            }

            Word.Document? verificationDocument = null;
            Word.Document? resultDocument = null;

            try
            {
                verificationDocument = CreateApplyActionsVerificationDocument();
                SeedApplyActionsVerificationDocument(verificationDocument);

                bool replaceSelected = SelectExactText(verificationDocument, "Milestone seven original selection.");
                WriteApplyActionsVerificationResult(
                    "Replace source selection",
                    replaceSelected,
                    replaceSelected ? "Milestone 7 replace source selected." : "Could not select the replace source text.");
                if (!replaceSelected)
                {
                    return;
                }

                OperationResult<DocumentContext> replaceContextResult = _wordDocumentService.GetActiveDocumentContext();
                VerifyApplyActionsResult(
                    "Context capture for replace",
                    replaceContextResult,
                    result => result.Success && result.Data != null && result.Data.HasSelection);
                if (!replaceContextResult.Success || replaceContextResult.Data == null)
                {
                    return;
                }

                ReviewSessionState replaceState = CreateApplyActionsReviewState(replaceContextResult.Data, "Milestone seven replacement output.");
                VerifyApplyActionsResult(
                    "Show review pane for replace",
                    _taskPaneManagerService.ShowOrFocusReviewPane(replaceState),
                    result => result.Success);
                VerifyApplyActionsResult(
                    "Replace Selection",
                    _taskPaneManagerService.ApplyReplaceSelectionForActiveWindow(),
                    result => result.Success);
                VerifyDocumentContains(
                    verificationDocument,
                    "Milestone seven replacement output.",
                    "Milestone 7 Replace Selection content check");

                VerifyApplyActionsResult(
                    "Invalid source context blocked",
                    _taskPaneManagerService.ShowOrFocusReviewPane(replaceState),
                    result => result.Success);
                VerifyApplyActionsResult(
                    "Stale replace blocked",
                    _taskPaneManagerService.ApplyReplaceSelectionForActiveWindow(),
                    result => !result.Success && result.Message.IndexOf("changed after the AI result was generated", StringComparison.OrdinalIgnoreCase) >= 0);

                bool insertSelected = SelectExactText(verificationDocument, "Second paragraph for insert verification.");
                WriteApplyActionsVerificationResult(
                    "Insert source selection",
                    insertSelected,
                    insertSelected ? "Milestone 7 insert source selected." : "Could not select the insert source text.");
                if (!insertSelected)
                {
                    return;
                }

                OperationResult<DocumentContext> insertContextResult = _wordDocumentService.GetActiveDocumentContext();
                VerifyApplyActionsResult(
                    "Context capture for insert",
                    insertContextResult,
                    result => result.Success && result.Data != null && result.Data.HasSelection);
                if (!insertContextResult.Success || insertContextResult.Data == null)
                {
                    return;
                }

                ReviewSessionState insertState = CreateApplyActionsReviewState(insertContextResult.Data, "Milestone seven inserted output.");
                VerifyApplyActionsResult(
                    "Show review pane for insert",
                    _taskPaneManagerService.ShowOrFocusReviewPane(insertState),
                    result => result.Success);
                VerifyApplyActionsResult(
                    "Insert Below",
                    _taskPaneManagerService.ApplyInsertBelowForActiveWindow(),
                    result => result.Success);
                VerifyDocumentContains(
                    verificationDocument,
                    "Milestone seven inserted output.",
                    "Milestone 7 Insert Below content check");

                ReviewSessionState copyState = CreateApplyActionsReviewState(insertContextResult.Data, "Milestone seven copied output.");
                VerifyApplyActionsResult(
                    "Show review pane for copy",
                    _taskPaneManagerService.ShowOrFocusReviewPane(copyState),
                    result => result.Success);
                VerifyApplyActionsResult(
                    "Copy to clipboard",
                    _taskPaneManagerService.CopyGeneratedTextForActiveWindow(),
                    result => result.Success);
                string clipboardText = System.Windows.Forms.Clipboard.ContainsText()
                    ? System.Windows.Forms.Clipboard.GetText()
                    : string.Empty;
                WriteApplyActionsVerificationResult(
                    "Clipboard content check",
                    string.Equals(clipboardText, "Milestone seven copied output.", StringComparison.Ordinal),
                    string.IsNullOrWhiteSpace(clipboardText) ? "Clipboard text was empty." : "Clipboard text captured.");

                ReviewSessionState newDocumentState = CreateApplyActionsReviewState(insertContextResult.Data, "Milestone seven new document output.");
                VerifyApplyActionsResult(
                    "Show review pane for new document",
                    _taskPaneManagerService.ShowOrFocusReviewPane(newDocumentState),
                    result => result.Success);
                VerifyApplyActionsResult(
                    "Open in new document",
                    _taskPaneManagerService.OpenGeneratedTextInNewDocumentForActiveWindow(),
                    result => result.Success);
                resultDocument = this.Application.ActiveDocument;
                VerifyDocumentContains(
                    resultDocument,
                    "Milestone seven new document output.",
                    "Milestone 7 New document content check");
            }
            catch (Exception exception)
            {
                WriteApplyActionsVerificationResult("Milestone 7 auto-verification", false, exception.Message);
                _loggingService.LogError("Milestone 7 auto-verification failed.", exception);
            }
            finally
            {
                CloseVerificationDocument(resultDocument);
                CloseVerificationDocument(verificationDocument);
            }
        }
        private void RunGuardrailsVerificationIfRequested()
        {
            string markerPath = Path.Combine(Path.GetTempPath(), "WordAiAddin-GuardrailsVerification.flag");
            bool requested = string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_GUARDRAILS"), "1", StringComparison.Ordinal) ||
                File.Exists(markerPath);
            RuntimeDiagnostics.Write("Guardrails verification marker path: " + markerPath + "; requested=" + requested + ".");
            if (!requested)
            {
                return;
            }

            if (File.Exists(markerPath))
            {
                try
                {
                    File.Delete(markerPath);
                }
                catch (Exception markerException)
                {
                    _loggingService?.LogError("Failed to delete the guardrails verification marker file.", markerException);
                }
            }

            RuntimeDiagnostics.Write("Guardrails auto-verification requested.");
            _loggingService?.LogInfo("Guardrails auto-verification requested.");

            if (_loggingService == null ||
                _wordDocumentService == null ||
                _taskPaneManagerService == null ||
                _openRouterClient == null ||
                _promptBuilderService == null)
            {
                WriteGuardrailsVerificationResult("Initialization", false, "Milestone 9 services are not available.");
                return;
            }

            const string VerificationApiKey = "milestone9-verification-placeholder";
            const string SourceText = "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.";
            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-GuardrailsVerification-" + Guid.NewGuid().ToString("N"));

            Word.Document? verificationDocument = null;
            RibbonCommandService? verificationCommandService = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This cancelled request would have completed later.\"}}]}", 7000);
                server.EnqueueJsonResponse(HttpStatusCode.InternalServerError, "{\"error\":{\"code\":\"provider_failure\",\"message\":\"Temporary provider failure\"}}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This retried request completed successfully after the earlier provider failure.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"This request should time out before the delayed response arrives.\"}}]}", 7000);

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                verificationCommandService = new RibbonCommandService(
                    _loggingService,
                    _taskPaneManagerService,
                    _wordDocumentService,
                    verificationSettingsService,
                    _chatCompletionService!,
                    _promptBuilderService,
                    _equationService!);
                _taskPaneManagerService.ConfigureRequestActions(verificationCommandService.RetryReviewState, verificationCommandService.CancelActiveRequest, state => verificationCommandService.BeginPromptModeRequest(state.PromptMode, state.CustomInstruction, false));

                AppSettings oversizeSettings = CreateGuardrailsVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                oversizeSettings.MaxInputCharacters = 40;
                VerifySettingsResult(
                    "Milestone 9 oversize settings save",
                    verificationSettingsService.SaveSettings(oversizeSettings, VerificationApiKey, true),
                    result => result.Success);

                verificationDocument = CreateImproveWritingVerificationDocument();
                SeedImproveWritingVerificationDocument(verificationDocument);
                CollapseSelectionToParagraphStart(verificationDocument, 1);
                OperationResult noSelectionResult = verificationCommandService.BeginPromptModeRequest(AiPromptMode.ImproveWriting, string.Empty, false);
                WriteGuardrailsVerificationResult(
                    "No selection message",
                    !noSelectionResult.Success && noSelectionResult.Message.IndexOf("select some text first", StringComparison.OrdinalIgnoreCase) >= 0,
                    noSelectionResult.Message);

                bool oversizeSelected = SelectExactText(verificationDocument, SourceText);
                WriteGuardrailsVerificationResult(
                    "Oversize selection ready",
                    oversizeSelected,
                    oversizeSelected ? "Oversize verification text selected." : "Could not select the oversize verification text.");
                if (!oversizeSelected)
                {
                    return;
                }

                OperationResult oversizeResult = verificationCommandService.BeginPromptModeRequest(AiPromptMode.ImproveWriting, string.Empty, false);
                WriteGuardrailsVerificationResult(
                    "Oversize selection blocked",
                    !oversizeResult.Success && oversizeResult.Message.IndexOf("exceeds the configured Max input characters limit", StringComparison.OrdinalIgnoreCase) >= 0,
                    oversizeResult.Message);

                AppSettings runtimeSettings = CreateGuardrailsVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                VerifySettingsResult(
                    "Milestone 9 runtime settings save",
                    verificationSettingsService.SaveSettings(runtimeSettings, VerificationApiKey, true),
                    result => result.Success);

                SelectExactText(verificationDocument, SourceText);
                OperationResult cancelStart = verificationCommandService.BeginPromptModeRequest(AiPromptMode.ImproveWriting, string.Empty, false);
                WriteGuardrailsVerificationResult("Cancel request started", cancelStart.Success, cancelStart.Message);
                Thread.Sleep(300);
                VerifyGuardrailsReviewState(
                    "Pending state before cancel",
                    state => state.IsBusy && state.CanCancel && !state.CanRetry && !state.HasGeneratedResult);
                VerifyGuardrailsButtonState(
                    "Pending button state before cancel",
                    buttons =>
                        !buttons.ReplaceSelectionEnabled &&
                        !buttons.InsertBelowEnabled &&
                        !buttons.CopyEnabled &&
                        !buttons.OpenInNewDocumentEnabled &&
                        !buttons.RetryEnabled &&
                        buttons.CancelEnabled);

                OperationResult cancelResult = _taskPaneManagerService.CancelReviewRequestForActiveWindow();
                WriteGuardrailsVerificationResult("Cancel request", cancelResult.Success, cancelResult.Message);
                WriteGuardrailsVerificationResult(
                    "Cancellation completed",
                    WaitForRequestToFinish(verificationCommandService, 10000),
                    verificationCommandService.IsRequestInProgress ? "Request did not stop within the expected time." : "Request stopped after cancellation.");
                VerifyGuardrailsReviewState(
                    "Cancelled review state",
                    state =>
                        !state.IsBusy &&
                        state.CanRetry &&
                        !state.CanCancel &&
                        state.StatusMessage.IndexOf("cancelled", StringComparison.OrdinalIgnoreCase) >= 0);
                VerifyGuardrailsButtonState(
                    "Button state after cancel",
                    buttons =>
                        !buttons.ReplaceSelectionEnabled &&
                        !buttons.InsertBelowEnabled &&
                        !buttons.CopyEnabled &&
                        !buttons.OpenInNewDocumentEnabled &&
                        buttons.RetryEnabled &&
                        !buttons.CancelEnabled);

                SelectExactText(verificationDocument, SourceText);
                OperationResult retryFailureStart = verificationCommandService.BeginPromptModeRequest(AiPromptMode.ImproveWriting, string.Empty, false);
                WriteGuardrailsVerificationResult("Retry failure request started", retryFailureStart.Success, retryFailureStart.Message);
                WriteGuardrailsVerificationResult(
                    "Provider failure request completed",
                    WaitForRequestToFinish(verificationCommandService, 5000),
                    verificationCommandService.IsRequestInProgress ? "Request did not finish after provider failure." : "Request finished after provider failure.");
                VerifyGuardrailsReviewState(
                    "Provider failure review state",
                    state =>
                        !state.IsBusy &&
                        state.CanRetry &&
                        !state.CanCancel &&
                        state.StatusMessage.IndexOf("server error", StringComparison.OrdinalIgnoreCase) >= 0);

                OperationResult retryResult = _taskPaneManagerService.RetryReviewRequestForActiveWindow();
                WriteGuardrailsVerificationResult("Retry after failure", retryResult.Success, retryResult.Message);
                WriteGuardrailsVerificationResult(
                    "Retry request completed",
                    WaitForRequestToFinish(verificationCommandService, 5000),
                    verificationCommandService.IsRequestInProgress ? "Retry request did not finish." : "Retry request finished successfully.");
                VerifyGuardrailsReviewState(
                    "Successful retry review state",
                    state =>
                        !state.IsBusy &&
                        state.HasGeneratedResult &&
                        state.CanRetry &&
                        state.GeneratedPreview.IndexOf("retried request completed successfully", StringComparison.OrdinalIgnoreCase) >= 0);
                VerifyGuardrailsButtonState(
                    "Button state after successful retry",
                    buttons =>
                        buttons.ReplaceSelectionEnabled &&
                        buttons.InsertBelowEnabled &&
                        buttons.CopyEnabled &&
                        buttons.OpenInNewDocumentEnabled &&
                        buttons.RetryEnabled &&
                        !buttons.CancelEnabled);

                SelectExactText(verificationDocument, SourceText);
                OperationResult timeoutStart = verificationCommandService.BeginPromptModeRequest(AiPromptMode.ImproveWriting, string.Empty, false);
                WriteGuardrailsVerificationResult("Timeout request started", timeoutStart.Success, timeoutStart.Message);
                WriteGuardrailsVerificationResult(
                    "Timeout request completed",
                    WaitForRequestToFinish(verificationCommandService, 12000),
                    verificationCommandService.IsRequestInProgress ? "Timeout request did not finish." : "Timeout request finished after the timeout path.");
                VerifyGuardrailsReviewState(
                    "Timeout review state",
                    state =>
                        !state.IsBusy &&
                        !state.HasGeneratedResult &&
                        state.CanRetry &&
                        state.StatusMessage.IndexOf("timed out", StringComparison.OrdinalIgnoreCase) >= 0);
                VerifyGuardrailsButtonState(
                    "Button state after timeout",
                    buttons =>
                        !buttons.ReplaceSelectionEnabled &&
                        !buttons.InsertBelowEnabled &&
                        !buttons.CopyEnabled &&
                        !buttons.OpenInNewDocumentEnabled &&
                        buttons.RetryEnabled &&
                        !buttons.CancelEnabled);
            }
            catch (Exception exception)
            {
                WriteGuardrailsVerificationResult("Milestone 9 auto-verification", false, exception.Message);
                _loggingService.LogError("Guardrails auto-verification failed.", exception);
            }
            finally
            {
                if (_taskPaneManagerService != null && _ribbonCommandService != null)
                {
                    _taskPaneManagerService.ConfigureRequestActions(_ribbonCommandService.RetryReviewState, _ribbonCommandService.CancelActiveRequest, state => state.UsesEquationWorkflow ? _ribbonCommandService.BeginInsertAiEquationRequest() : _ribbonCommandService.BeginPromptModeRequest(state.PromptMode, state.CustomInstruction, false));
                }

                CloseVerificationDocument(verificationDocument);

                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService?.LogError("Failed to clean up guardrails verification files.", cleanupException);
                }
            }
        }

        private void RunLoggingVerificationIfRequested()
        {
            string markerPath = Path.Combine(Path.GetTempPath(), "WordAiAddin-LoggingVerification.flag");
            bool requested = string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_LOGGING"), "1", StringComparison.Ordinal) ||
                File.Exists(markerPath);
            RuntimeDiagnostics.Write("Logging verification marker path: " + markerPath + "; requested=" + requested + ".");
            if (!requested)
            {
                return;
            }

            try
            {
                if (File.Exists(markerPath))
                {
                    File.Delete(markerPath);
                }
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to clear the Milestone 10 verification marker file.", exception);
            }

            RuntimeDiagnostics.Write("Logging auto-verification requested.");
            _loggingService?.LogInfo("Logging auto-verification requested.");

            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-LoggingVerification-" + Guid.NewGuid().ToString("N"));

            try
            {
                string logDirectory = Path.Combine(verificationRoot, "Logs");
                Directory.CreateDirectory(logDirectory);
                SeedLoggingVerificationDirectory(logDirectory);

                var verificationLogging = new LoggingService(logDirectory);
                LoggingInitializationResult initialization = verificationLogging.Initialize();
                var verificationClient = new OpenRouterClient(verificationLogging, new ResponseParserService());

                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"provider\":{\"name\":\"LocalProvider\"},\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"Polished verification output.\"}}]}");
                server.EnqueueJsonResponse(HttpStatusCode.Unauthorized, "{\"error\":{\"code\":\"invalid_api_key\",\"message\":\"Verification key rejected.\"}}");
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"provider\":{\"name\":\"LocalProvider\"},\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"Debug verification output.\"}}]}");

                AppSettings settings = CreateOpenRouterVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/')); 
                const string VerificationApiKey = "milestone10-verification-placeholder";
                const string DefaultSourceMarker = "MILESTONE10_DEFAULT_SOURCE_TEXT_SHOULD_NOT_APPEAR_IN_INFO_LOGS";
                const string DefaultFailureMarker = "MILESTONE10_FAILURE_SOURCE_TEXT_SHOULD_NOT_APPEAR_IN_INFO_LOGS";
                const string DebugSourceMarker = "MILESTONE10_DEBUG_SOURCE_TEXT_SHOULD_APPEAR_IN_DEBUG_LOGS";
                const string SystemPrompt = "Return revised text only.";

                verificationLogging.SetDebugLoggingEnabled(false);
                AiResult successResult = ExecuteLoggingVerificationRequest(
                    verificationLogging,
                    verificationClient,
                    settings,
                    VerificationApiKey,
                    "Improve Writing",
                    "Selection",
                    DefaultSourceMarker,
                    SystemPrompt,
                    "Revise this source text: " + DefaultSourceMarker);

                AiResult failureResult = ExecuteLoggingVerificationRequest(
                    verificationLogging,
                    verificationClient,
                    settings,
                    VerificationApiKey,
                    "Improve Writing",
                    "Selection",
                    DefaultFailureMarker,
                    SystemPrompt,
                    "Revise this source text: " + DefaultFailureMarker);

                verificationLogging.SetDebugLoggingEnabled(true);
                AiResult debugResult = ExecuteLoggingVerificationRequest(
                    verificationLogging,
                    verificationClient,
                    settings,
                    VerificationApiKey,
                    "Improve Writing",
                    "Selection",
                    DebugSourceMarker,
                    SystemPrompt,
                    "Revise this source text: " + DebugSourceMarker);

                string logContents = File.ReadAllText(initialization.SessionLogPath);
                int logFileCount = Directory.GetFiles(logDirectory, "session-*.log", SearchOption.TopDirectoryOnly).Length;

                WriteLoggingVerificationResult(
                    "Successful request creates clean log entry",
                    successResult.Success &&
                    logContents.IndexOf("AI request completed. Action=Improve Writing; Scope=Selection; Model=openai/gpt-4.1-mini; Provider=LocalProvider; Outcome=Success;", StringComparison.Ordinal) >= 0 &&
                    logContents.IndexOf("DurationMs=", StringComparison.Ordinal) >= 0,
                    successResult.Success ? "Success entry captured with action, scope, model, provider, and duration." : successResult.ErrorMessage);

                WriteLoggingVerificationResult(
                    "Failed request creates clean log entry",
                    !failureResult.Success &&
                    logContents.IndexOf("Outcome=Failure", StringComparison.Ordinal) >= 0 &&
                    logContents.IndexOf("ErrorCode=invalid_api_key", StringComparison.Ordinal) >= 0,
                    failureResult.Success ? "Unexpected success." : failureResult.ErrorMessage);

                WriteLoggingVerificationResult(
                    "API key never appears in logs",
                    logContents.IndexOf(VerificationApiKey, StringComparison.Ordinal) < 0,
                    logContents.IndexOf(VerificationApiKey, StringComparison.Ordinal) < 0
                        ? "Session log does not contain the verification API key."
                        : "Session log contains the verification API key.");

                WriteLoggingVerificationResult(
                    "Default mode omits full user text",
                    logContents.IndexOf(DefaultSourceMarker, StringComparison.Ordinal) < 0 &&
                    logContents.IndexOf(DefaultFailureMarker, StringComparison.Ordinal) < 0,
                    "Default info logging was checked against distinctive source-text markers.");

                WriteLoggingVerificationResult(
                    "Debug mode changes verbosity",
                    debugResult.Success &&
                    logContents.IndexOf("AI request source preview:", StringComparison.Ordinal) >= 0 &&
                    logContents.IndexOf(DebugSourceMarker, StringComparison.Ordinal) >= 0,
                    debugResult.Success ? "Debug-only source preview entry was captured." : debugResult.ErrorMessage);

                WriteLoggingVerificationResult(
                    "Log rotation trims old files",
                    initialization.DeletedLogFileCount > 0 && logFileCount <= verificationLogging.MaxRetainedLogFiles,
                    "DeletedOldLogs=" + initialization.DeletedLogFileCount + "; RemainingLogs=" + logFileCount + "; MaxRetained=" + verificationLogging.MaxRetainedLogFiles + ".");
            }
            catch (Exception exception)
            {
                WriteLoggingVerificationResult("Logging auto-verification", false, exception.Message);
                _loggingService?.LogError("Logging auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService?.LogError("Failed to clean up logging verification files.", cleanupException);
                }
            }
        }

        private static void SeedLoggingVerificationDirectory(string logDirectory)
        {
            for (int index = 0; index < 25; index++)
            {
                string path = Path.Combine(logDirectory, string.Format("session-20000101-{0:D6}.log", index));
                File.WriteAllText(path, "old log " + index);
                DateTime timestamp = DateTime.UtcNow.AddMinutes(-(index + 1));
                File.SetCreationTimeUtc(path, timestamp);
                File.SetLastWriteTimeUtc(path, timestamp);
            }
        }

        private static AiResult ExecuteLoggingVerificationRequest(
            LoggingService loggingService,
            OpenRouterClient openRouterClient,
            AppSettings settings,
            string apiKey,
            string actionName,
            string scope,
            string sourceText,
            string systemPrompt,
            string userPrompt)
        {
            loggingService.LogAiRequestStarted(
                actionName,
                scope,
                settings.DefaultModel,
                sourceText.Length,
                systemPrompt.Length,
                userPrompt.Length,
                sourceText,
                userPrompt);

            Stopwatch duration = Stopwatch.StartNew();
            AiResult result = openRouterClient.SendChatCompletionAsync(settings, apiKey, systemPrompt, userPrompt, CancellationToken.None).GetAwaiter().GetResult();
            duration.Stop();

            loggingService.LogAiRequestCompleted(actionName, scope, settings.DefaultModel, duration.Elapsed, result);
            return result;
        }
        private static bool WaitForRequestToFinish(RibbonCommandService commandService, int timeoutMilliseconds)
        {
            int waitedMilliseconds = 0;
            while (commandService.IsRequestInProgress && waitedMilliseconds < timeoutMilliseconds)
            {
                System.Windows.Forms.Application.DoEvents();
                Thread.Sleep(100);
                waitedMilliseconds += 100;
            }

            System.Windows.Forms.Application.DoEvents();
            return !commandService.IsRequestInProgress;
        }

        private void RunUxStabilityVerificationIfRequested()
        {
            string markerPath = Path.Combine(Path.GetTempPath(), "WordAiAddin-UxStabilityVerification.flag");
            bool requested = string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_UX_STABILITY"), "1", StringComparison.Ordinal) || File.Exists(markerPath);
            RuntimeDiagnostics.Write("Milestone 11 verification marker path: " + markerPath + "; requested=" + requested + ".");
            if (!requested)
            {
                return;
            }

            try
            {
                if (File.Exists(markerPath))
                {
                    File.Delete(markerPath);
                }
            }
            catch (Exception cleanupException)
            {
                _loggingService?.LogError("Failed to clear the Milestone 11 verification marker.", cleanupException);
            }

            if (_taskPaneManagerService == null || _wordDocumentService == null || _loggingService == null)
            {
                WriteUxStabilityVerificationResult("Initialization", false, "Milestone 11 services are not available.");
                return;
            }

            string verificationRoot = Path.Combine(Path.GetTempPath(), "WordAiAddin-UxVerification-" + Guid.NewGuid().ToString("N"));
            Word.Document? primaryDocument = null;
            Word.Document? secondaryDocument = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);

                primaryDocument = this.Application.Documents.Add();
                primaryDocument.Content.Text = "Milestone eleven primary selection.\rSecond paragraph for session persistence.\r";
                primaryDocument.Range(0, "Milestone eleven primary selection.".Length).Select();

                OperationResult<DocumentContext> primaryContextResult = _wordDocumentService.GetActiveDocumentContext();
                if (!primaryContextResult.Success || primaryContextResult.Data == null)
                {
                    WriteUxStabilityVerificationResult("Primary context capture", false, primaryContextResult.Message);
                    return;
                }

                DocumentContext primaryContext = primaryContextResult.Data;
                ReviewSessionState seededState = new ReviewSessionState
                {
                    PromptMode = AiPromptMode.ImproveWriting,
                    ActionName = "Improve Writing",
                    ModelName = "openai/gpt-4.1-mini",
                    SourcePreview = primaryContext.SelectedText,
                    GeneratedPreview = "Milestone eleven generated output.",
                    StatusMessage = "Ready to review. No document text has been changed yet.",
                    ContextMessage = "Seeded verification state.",
                    SourceDocumentName = primaryContext.DocumentName,
                    SourceScopeLabel = "Selection",
                    LastUpdatedLabel = "Seeded verification result",
                    IsBusy = false,
                    HasGeneratedResult = true,
                    CanRetry = true,
                    CanCancel = false,
                    CanApplyToSourceContext = true,
                    SourceContext = primaryContext,
                };

                WriteUxStabilityVerificationResult(
                    "Seed review state",
                    _taskPaneManagerService.ShowOrFocusReviewPane(seededState).Success,
                    "Primary review state was injected into the active Word window.");

                OperationResult<ReviewSessionState> persistedStateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
                WriteUxStabilityVerificationResult(
                    "Last result remains available",
                    persistedStateResult.Success &&
                    persistedStateResult.Data != null &&
                    string.Equals(persistedStateResult.Data.GeneratedPreview, "Milestone eleven generated output.", StringComparison.Ordinal) &&
                    persistedStateResult.Data.CanApplyToSourceContext,
                    persistedStateResult.Success ? "Primary generated result remained available in the pane state." : persistedStateResult.Message);

                _taskPaneManagerService.HideReviewPane();
                _taskPaneManagerService.ShowOrFocusReviewPane();
                OperationResult<ReviewSessionState> reopenStateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
                WriteUxStabilityVerificationResult(
                    "Close and reopen preserves result",
                    reopenStateResult.Success &&
                    reopenStateResult.Data != null &&
                    string.Equals(reopenStateResult.Data.GeneratedPreview, "Milestone eleven generated output.", StringComparison.Ordinal),
                    reopenStateResult.Success ? "The pane kept the last generated result after hide and reopen." : reopenStateResult.Message);

                secondaryDocument = this.Application.Documents.Add();
                secondaryDocument.Content.Text = "Milestone eleven secondary selection.\r";
                secondaryDocument.Range(0, "Milestone eleven secondary selection.".Length).Select();
                OperationResult<DocumentContext> secondaryContextResult = _wordDocumentService.GetActiveDocumentContext();
                OperationResult secondaryPaneResult = secondaryContextResult.Success && secondaryContextResult.Data != null
                    ? _taskPaneManagerService.ShowOrFocusReviewPane(secondaryContextResult.Data)
                    : new OperationResult { Success = false, Message = secondaryContextResult.Message };
                OperationResult<ReviewSessionState> secondaryStateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
                WriteUxStabilityVerificationResult(
                    "Switching documents keeps state isolated",
                    secondaryPaneResult.Success &&
                    secondaryStateResult.Success &&
                    secondaryStateResult.Data != null &&
                    !secondaryStateResult.Data.HasGeneratedResult &&
                    string.Equals(secondaryStateResult.Data.SourceDocumentName, secondaryContextResult.Data?.DocumentName, StringComparison.Ordinal),
                    secondaryStateResult.Success ? "The secondary window showed its own preview-only pane state." : secondaryStateResult.Message);

                primaryDocument.Activate();
                _taskPaneManagerService.ShowOrFocusReviewPane();
                OperationResult<ReviewSessionState> restoredPrimaryStateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
                WriteUxStabilityVerificationResult(
                    "Returning to original document restores result",
                    restoredPrimaryStateResult.Success &&
                    restoredPrimaryStateResult.Data != null &&
                    string.Equals(restoredPrimaryStateResult.Data.GeneratedPreview, "Milestone eleven generated output.", StringComparison.Ordinal),
                    restoredPrimaryStateResult.Success ? "The original window still held its generated result after switching documents." : restoredPrimaryStateResult.Message);

                primaryDocument.Range(primaryContext.SelectionStart, primaryContext.SelectionEnd).Text = "Milestone eleven changed source.";
                _taskPaneManagerService.RefreshActiveWindowPaneState();
                OperationResult<ReviewPaneButtonState> staleButtonStateResult = _taskPaneManagerService.GetReviewButtonStateForActiveWindow();
                OperationResult<ReviewSessionState> staleStateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
                WriteUxStabilityVerificationResult(
                    "Unsafe stale context disables apply actions",
                    staleButtonStateResult.Success &&
                    staleButtonStateResult.Data != null &&
                    !staleButtonStateResult.Data.ReplaceSelectionEnabled &&
                    !staleButtonStateResult.Data.InsertBelowEnabled &&
                    staleButtonStateResult.Data.CopyEnabled &&
                    staleButtonStateResult.Data.OpenInNewDocumentEnabled &&
                    staleStateResult.Success &&
                    staleStateResult.Data != null &&
                    !staleStateResult.Data.CanApplyToSourceContext,
                    staleStateResult.Success ? staleStateResult.Data!.ContextMessage : staleStateResult.Message);

                var verificationSettings = AppSettings.CreateDefaults();
                verificationSettings.DefaultModel = "openai/gpt-4.1-mini";
                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                verificationSettingsService.SaveSettings(verificationSettings, "milestone11-verification-key", true);
                OperationResult acknowledgeResult = verificationSettingsService.AcknowledgePrivacyNotice();
                OperationResult<AppSettings> loadedVerificationSettings = verificationSettingsService.LoadSettings();
                WriteUxStabilityVerificationResult(
                    "Privacy acknowledgment persists",
                    acknowledgeResult.Success &&
                    loadedVerificationSettings.Success &&
                    loadedVerificationSettings.Data != null &&
                    loadedVerificationSettings.Data.PrivacyNoticeAcknowledged,
                    loadedVerificationSettings.Success ? "The first-use privacy acknowledgment persisted to local settings." : loadedVerificationSettings.Message);
            }
            catch (Exception exception)
            {
                WriteUxStabilityVerificationResult("UX auto-verification", false, exception.Message);
                _loggingService.LogError("Milestone 11 UX auto-verification failed.", exception);
            }
            finally
            {
                CloseVerificationDocument(secondaryDocument);
                CloseVerificationDocument(primaryDocument);

                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService.LogError("Failed to clean up Milestone 11 verification files.", cleanupException);
                }
            }
        }

        private static AppSettings CreateGuardrailsVerificationSettings(string baseUrl)
        {
            var settings = CreateImproveWritingVerificationSettings(baseUrl);
            settings.TimeoutSeconds = 5;
            settings.MaxInputCharacters = 12000;
            settings.HttpReferer = "https://localhost/wordai-milestone9";
            settings.XTitle = "WordAiAddin Milestone 9";
            return settings;
        }
        private static AppSettings CreateOpenRouterVerificationSettings(string baseUrl)
        {
            var settings = AppSettings.CreateDefaults();
            settings.OpenRouterBaseUrl = baseUrl;
            settings.ChatCompletionsPath = "/chat/completions";
            settings.DefaultModel = "openai/gpt-4.1-mini";
            settings.TimeoutSeconds = 2;
            settings.HttpReferer = "https://localhost/wordai-verification";
            settings.XTitle = "WordAiAddin Verification";
            settings.MaxTokens = 64;
            return settings;
        }

        private static AppSettings CreateLocalVerificationSettings(string baseUrl)
        {
            var settings = AppSettings.CreateDefaults();
            settings.Provider = AiProviderType.Local;
            settings.BaseUrl = baseUrl;
            settings.ChatCompletionsPath = "/chat/completions";
            settings.ModelName = "unsloth/gemma-4-E4B-it-GGUF";
            settings.TimeoutSeconds = 2;
            settings.MaxInputCharacters = 12000;
            settings.Temperature = 0.2D;
            settings.TopP = 1.0D;
            settings.MaxTokens = 128;
            return settings;
        }

        private static AppSettings CreateImproveWritingVerificationSettings(string baseUrl)
        {
            var settings = AppSettings.CreateDefaults();
            settings.OpenRouterBaseUrl = baseUrl;
            settings.ChatCompletionsPath = "/chat/completions";
            settings.DefaultModel = "openai/gpt-4.1-mini";
            settings.TimeoutSeconds = 10;
            settings.MaxInputCharacters = 12000;
            settings.HttpReferer = "https://localhost/wordai-milestone6";
            settings.XTitle = "WordAiAddin Milestone 6";
            settings.Temperature = 0.2D;
            settings.TopP = 1.0D;
            settings.MaxTokens = 256;
            return settings;
        }

        private static AppSettings CreatePromptModesVerificationSettings(string baseUrl)
        {
            var settings = CreateImproveWritingVerificationSettings(baseUrl);
            settings.HttpReferer = "https://localhost/wordai-milestone8";
            settings.XTitle = "WordAiAddin Milestone 8";
            return settings;
        }

        private void EnsureVerificationDocumentExists()
        {
            try
            {
                if (this.Application.Documents.Count > 0)
                {
                    return;
                }

                RuntimeDiagnostics.Write("Creating verification document for task pane auto-verification.");
                this.Application.Documents.Add();
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to create verification document.", exception);
                RuntimeDiagnostics.Write("Failed to create verification document. Exception: " + exception.Message);
            }
        }

        private void CreateAdditionalVerificationDocument()
        {
            try
            {
                RuntimeDiagnostics.Write("Creating secondary verification document for task pane auto-verification.");
                this.Application.Documents.Add();
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to create secondary verification document.", exception);
                RuntimeDiagnostics.Write("Failed to create secondary verification document. Exception: " + exception.Message);
            }
        }

        private Word.Document CreateDocumentServiceVerificationDocument()
        {
            RuntimeDiagnostics.Write("Creating verification document for document service auto-verification.");
            return this.Application.Documents.Add();
        }

        private Word.Document CreateImproveWritingVerificationDocument()
        {
            RuntimeDiagnostics.Write("Creating verification document for Improve Writing auto-verification.");
            return this.Application.Documents.Add();
        }

        private Word.Document CreateApplyActionsVerificationDocument()
        {
            RuntimeDiagnostics.Write("Creating verification document for Milestone 7 apply actions.");
            return this.Application.Documents.Add();
        }
        private static void SeedDocumentServiceVerificationDocument(Word.Document document)
        {
            document.Content.Text = string.Join(
                "\r",
                "Milestone three selection.",
                "Second paragraph for fallback testing.",
                "Third paragraph for multi-document validation.") + "\r";
        }

        private static void SeedImproveWritingVerificationDocument(Word.Document document)
        {
            document.Content.Text = string.Join(
                "\r",
                "This is the original paragraph for milestone six verification. It needs better flow but must keep the same meaning.",
                "A second paragraph is included so the task pane can keep source context stable across review actions.") + "\r";
        }

        private static void SeedApplyActionsVerificationDocument(Word.Document document)
        {
            document.Content.Text = string.Join(
                "\r",
                "Milestone seven original selection.",
                "Second paragraph for insert verification.",
                "Third paragraph for clipboard and new document verification.") + "\r";
        }

        private static ReviewSessionState CreateApplyActionsReviewState(DocumentContext context, string generatedText)
        {
            return new ReviewSessionState
            {
                PromptMode = AiPromptMode.ImproveWriting,
                ActionName = "Improve Writing",
                ModelName = "openai/gpt-4.1-mini",
                SourcePreview = context.SelectedText,
                GeneratedPreview = generatedText,
                StatusMessage = "Ready to apply.",
                IsBusy = false,
                HasGeneratedResult = true,
                CanRetry = true,
                CanCancel = false,
                SourceContext = context,
            };
        }
        private bool SelectExactText(Word.Document document, string textToSelect)
        {
            Word.Range searchRange = document.Content.Duplicate;
            Word.Find find = searchRange.Find;
            find.ClearFormatting();
            find.Text = textToSelect;
            find.Forward = true;
            find.Wrap = Word.WdFindWrap.wdFindStop;
            bool found = find.Execute();
            if (!found)
            {
                WriteDocumentVerificationResult("SelectExactText", false, "Could not find '" + textToSelect + "'.");
                return false;
            }

            searchRange.Select();
            return true;
        }

        private static void SelectFirstTwoParagraphs(Word.Document document)
        {
            Word.Range range = document.Range(document.Paragraphs[1].Range.Start, document.Paragraphs[2].Range.End);
            range.Select();
        }

        private static void CollapseSelectionToParagraphStart(Word.Document document, int paragraphIndex)
        {
            Word.Range range = document.Paragraphs[paragraphIndex].Range.Duplicate;
            range.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            range.Select();
        }

        private void VerifyDocumentResult(string testName, OperationResult result, Func<OperationResult, bool> predicate)
        {
            bool passed = predicate(result);
            WriteDocumentVerificationResult(testName, passed, result.Message);
        }

        private void VerifyDocumentResult<T>(string testName, OperationResult<T> result, Func<OperationResult<T>, bool> predicate)
        {
            bool passed = predicate(result);
            WriteDocumentVerificationResult(testName, passed, result.Message);
        }

        private void VerifySettingsResult(string testName, OperationResult result, Func<OperationResult, bool> predicate)
        {
            bool passed = predicate(result);
            WriteSettingsVerificationResult(testName, passed, result.Message);
        }

        private void VerifySettingsResult<T>(string testName, OperationResult<T> result, Func<OperationResult<T>, bool> predicate)
        {
            bool passed = predicate(result);
            WriteSettingsVerificationResult(testName, passed, result.Message);
        }

        private void VerifyAiResult(string testName, AiResult result, Func<AiResult, bool> predicate)
        {
            bool passed = predicate(result);
            string detail = passed
                ? (result.Success ? "Request succeeded." : result.ErrorMessage)
                : (result.Success ? "Unexpected success." : result.ErrorMessage);
            WriteOpenRouterVerificationResult(testName, passed, detail);
        }

        private void VerifyLocalProviderResult(string testName, AiResult result, Func<AiResult, bool> predicate)
        {
            bool passed = predicate(result);
            string detail = passed
                ? (result.Success ? "Request succeeded." : result.ErrorMessage)
                : (result.Success ? "Unexpected success." : result.ErrorMessage);
            WriteLocalProviderVerificationResult(testName, passed, detail);
        }

        private void VerifyReviewState(string testName, Func<ReviewSessionState, bool> predicate)
        {
            if (_taskPaneManagerService == null)
            {
                WriteImproveWritingVerificationResult(testName, false, "Task pane manager service is not available.");
                return;
            }

            OperationResult<ReviewSessionState> stateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
            if (!stateResult.Success || stateResult.Data == null)
            {
                WriteImproveWritingVerificationResult(testName, false, stateResult.Message);
                return;
            }

            bool passed = predicate(stateResult.Data);
            WriteImproveWritingVerificationResult(testName, passed, passed ? "Review pane state matched expectations." : "Review pane state did not match expectations.");
        }

        private void VerifyPromptModesReviewState(string testName, Func<ReviewSessionState, bool> predicate)
        {
            if (_taskPaneManagerService == null)
            {
                WritePromptModesVerificationResult(testName, false, "Task pane manager service is not available.");
                return;
            }

            OperationResult<ReviewSessionState> stateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
            if (!stateResult.Success || stateResult.Data == null)
            {
                WritePromptModesVerificationResult(testName, false, stateResult.Message);
                return;
            }

            bool passed = predicate(stateResult.Data);
            WritePromptModesVerificationResult(testName, passed, passed ? "Review pane state matched expectations." : "Review pane state did not match expectations.");
        }

        private void VerifyGuardrailsReviewState(string testName, Func<ReviewSessionState, bool> predicate)
        {
            if (_taskPaneManagerService == null)
            {
                WriteGuardrailsVerificationResult(testName, false, "Task pane manager service is not available.");
                return;
            }

            OperationResult<ReviewSessionState> stateResult = _taskPaneManagerService.GetReviewStateForActiveWindow();
            if (!stateResult.Success || stateResult.Data == null)
            {
                WriteGuardrailsVerificationResult(testName, false, stateResult.Message);
                return;
            }

            bool passed = predicate(stateResult.Data);
            WriteGuardrailsVerificationResult(testName, passed, passed ? "Review pane state matched expectations." : "Review pane state did not match expectations.");
        }

        private void VerifyGuardrailsButtonState(string testName, Func<ReviewPaneButtonState, bool> predicate)
        {
            if (_taskPaneManagerService == null)
            {
                WriteGuardrailsVerificationResult(testName, false, "Task pane manager service is not available.");
                return;
            }

            OperationResult<ReviewPaneButtonState> buttonStateResult = _taskPaneManagerService.GetReviewButtonStateForActiveWindow();
            if (!buttonStateResult.Success || buttonStateResult.Data == null)
            {
                WriteGuardrailsVerificationResult(testName, false, buttonStateResult.Message);
                return;
            }

            bool passed = predicate(buttonStateResult.Data);
            WriteGuardrailsVerificationResult(testName, passed, passed ? "Review pane buttons matched expectations." : "Review pane buttons did not match expectations.");
        }
        private void VerifyApplyActionsResult(string testName, OperationResult result, Func<OperationResult, bool> predicate)
        {
            bool passed = predicate(result);
            WriteApplyActionsVerificationResult(testName, passed, result.Message);
        }

        private void VerifyApplyActionsResult<T>(string testName, OperationResult<T> result, Func<OperationResult<T>, bool> predicate)
        {
            bool passed = predicate(result);
            WriteApplyActionsVerificationResult(testName, passed, result.Message);
        }
        private void VerifyDocumentContains(Word.Document document, string expectedText, string testName)
        {
            string normalizedDocumentText = TextCleaner.Normalize(document.Content.Text);
            bool passed = normalizedDocumentText.IndexOf(expectedText, StringComparison.Ordinal) >= 0;
            WriteDocumentVerificationResult(testName, passed, passed ? "Expected text found." : "Expected text was not found.");
        }

        private void VerifySessionLogDoesNotContainSecret(string secret)
        {
            if (_loggingService == null || string.IsNullOrWhiteSpace(_loggingService.SessionLogPath) || !File.Exists(_loggingService.SessionLogPath))
            {
                WriteSettingsVerificationResult("API key not printed in logs", false, "Session log file is not available.");
                return;
            }

            string logContents = File.ReadAllText(_loggingService.SessionLogPath);
            bool passed = logContents.IndexOf(secret, StringComparison.Ordinal) < 0;
            WriteSettingsVerificationResult(
                "API key not printed in logs",
                passed,
                passed ? "Session log does not contain the verification API key." : "Session log contains the verification API key.");
        }

        private void WriteDocumentVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 3 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteSettingsVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 4 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteOpenRouterVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 5 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteLocalProviderVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Local provider verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteUxStabilityVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 11 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteLoggingVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 10 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }
        private void WriteGuardrailsVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 9 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }
        private void WritePromptModesVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 8 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }

        private void WriteApplyActionsVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 7 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }
        private void WriteImproveWritingVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 6 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }
        private void RunEquationVerificationIfRequested()
        {
            string markerPath = Path.Combine(Path.GetTempPath(), "WordAiAddin-EquationVerification.flag");
            bool requested = string.Equals(Environment.GetEnvironmentVariable("WORDAI_AUTOVERIFY_EQUATIONS"), "1", StringComparison.Ordinal) ||
                File.Exists(markerPath);
            if (!requested)
            {
                return;
            }

            try
            {
                if (File.Exists(markerPath))
                {
                    File.Delete(markerPath);
                }
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to clear the Milestone 13 verification marker file.", exception);
            }

            RuntimeDiagnostics.Write("Equation auto-verification requested.");
            _loggingService?.LogInfo("Equation auto-verification requested.");

            if (_loggingService == null ||
                _wordDocumentService == null ||
                _taskPaneManagerService == null ||
                _openRouterClient == null ||
                _promptBuilderService == null ||
                _equationService == null)
            {
                WriteEquationVerificationResult("Initialization", false, "Equation services are not available.");
                return;
            }

            const string VerificationApiKey = "milestone13-verification-placeholder";
            string verificationRoot = Path.Combine(
                Path.GetTempPath(),
                "WordAiAddin-EquationVerification-" + Guid.NewGuid().ToString("N"));

            Word.Document? verificationDocument = null;

            try
            {
                Directory.CreateDirectory(verificationRoot);
                using var server = OpenRouterVerificationServer.StartNew();
                server.EnqueueJsonResponse(HttpStatusCode.OK, "{\"model\":\"openai/gpt-4.1-mini\",\"choices\":[{\"message\":{\"content\":\"```latex\\n$\\\\pi r^2$\\n```\"}}]}");

                var verificationSettingsService = new SettingsService(
                    _loggingService,
                    new SecureStorage(Path.Combine(verificationRoot, "SecureStorage")),
                    Path.Combine(verificationRoot, "Config"));
                AppSettings settings = CreateImproveWritingVerificationSettings(server.BaseUri.AbsoluteUri.TrimEnd('/'));
                settings.HttpReferer = "https://localhost/wordai-milestone13";
                settings.XTitle = "WordAiAddin Milestone 13";
                settings.PrivacyNoticeAcknowledged = true;
                VerifySettingsResult(
                    "Milestone 13 settings save",
                    verificationSettingsService.SaveSettings(settings, VerificationApiKey, true),
                    result => result.Success);

                verificationDocument = this.Application.Documents.Add();
                verificationDocument.Range(0, 0).Text =
                    "Equation source: \\frac{a}{b}" + Environment.NewLine +
                    "Equation meaning: area equals pi r squared";
                verificationDocument.Activate();

                bool latexSelected = SelectExactText(verificationDocument, "\\frac{a}{b}");
                WriteEquationVerificationResult(
                    "Convert selected source",
                    latexSelected,
                    latexSelected ? "Equation-like source text selected." : "Could not select the verification equation text.");
                if (!latexSelected)
                {
                    return;
                }

                OperationResult convertResult = _equationService.ConvertActiveSelectionToEquation();
                WriteEquationVerificationResult("Convert selected text to equation", convertResult.Success, convertResult.Message);
                WriteEquationVerificationResult(
                    "Converted selection created Word equation",
                    verificationDocument.OMaths.Count >= 1,
                    "Equation count after conversion: " + verificationDocument.OMaths.Count + ".");

                bool proseSelected = SelectExactText(verificationDocument, "area equals pi r squared");
                WriteEquationVerificationResult(
                    "Insert AI Equation source",
                    proseSelected,
                    proseSelected ? "Equation conversion source text selected." : "Could not select the prose equation source text.");
                if (!proseSelected)
                {
                    return;
                }

                var verificationCommandService = new RibbonCommandService(
                    _loggingService,
                    _taskPaneManagerService,
                    _wordDocumentService,
                    verificationSettingsService,
                    _chatCompletionService!,
                    _promptBuilderService,
                    _equationService!);

                OperationResult startEquationRequestResult = verificationCommandService.BeginInsertAiEquationRequest();
                if (!startEquationRequestResult.Success)
                {
                    WriteEquationVerificationResult("Insert AI Equation request start", false, startEquationRequestResult.Message);
                    return;
                }

                bool requestFinished = WaitForRequestToFinish(verificationCommandService, 15000);
                if (!requestFinished)
                {
                    WriteEquationVerificationResult("Insert AI Equation request completion", false, "The equation request did not finish within the expected time.");
                    return;
                }

                bool requestCaptured = server.CapturedRequests.Count > 0 &&
                    server.CapturedRequests[0].Body.IndexOf("single-line LaTeX equation", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    server.CapturedRequests[0].Body.IndexOf("area equals pi r squared", StringComparison.Ordinal) >= 0;
                WriteEquationVerificationResult(
                    "Insert AI Equation prompt routing",
                    requestCaptured,
                    requestCaptured ? "Dedicated equation prompt and selected text reached OpenRouter." : "Equation request body did not contain the expected prompt or selected source text.");

                OperationResult<ReviewSessionState> equationReviewState = _taskPaneManagerService.GetReviewStateForActiveWindow();
                bool equationPreviewReady = equationReviewState.Success &&
                    equationReviewState.Data != null &&
                    equationReviewState.Data.UsesEquationWorkflow &&
                    equationReviewState.Data.HasGeneratedResult &&
                    string.Equals(equationReviewState.Data.ActionName, "Insert AI Equation", StringComparison.Ordinal) &&
                    string.Equals(equationReviewState.Data.GeneratedPreview, "\\pi r^2", StringComparison.Ordinal);
                WriteEquationVerificationResult(
                    "Insert AI Equation review-pane preview",
                    equationPreviewReady,
                    equationPreviewReady ? "The suggested equation appeared in the review pane before insertion." : equationReviewState.Message);

                OperationResult applyEquationResult = _taskPaneManagerService.ApplyReplaceSelectionForActiveWindow();
                WriteEquationVerificationResult(
                    "Apply equation from review pane",
                    applyEquationResult.Success,
                    applyEquationResult.Message);
                WriteEquationVerificationResult(
                    "Insert AI Equation created Word equation",
                    verificationDocument.OMaths.Count >= 2,
                    "Equation count after applying the reviewed equation: " + verificationDocument.OMaths.Count + ".");

                verificationDocument.Range(0, 0).Select();
                OperationResult noSelectionResult = verificationCommandService.BeginInsertAiEquationRequest();
                WriteEquationVerificationResult(
                    "Insert AI Equation no-selection guardrail",
                    !noSelectionResult.Success && string.Equals(noSelectionResult.Message, "Please select the text you want to convert into an equation.", StringComparison.Ordinal),
                    noSelectionResult.Message);
            }
            catch (Exception exception)
            {
                WriteEquationVerificationResult("Milestone 13 auto-verification", false, exception.Message);
                _loggingService?.LogError("Milestone 13 auto-verification failed.", exception);
            }
            finally
            {
                try
                {
                    if (Directory.Exists(verificationRoot))
                    {
                        Directory.Delete(verificationRoot, true);
                    }
                }
                catch (Exception cleanupException)
                {
                    _loggingService?.LogError("Failed to clean up equation verification files.", cleanupException);
                }

                CloseVerificationDocument(verificationDocument);
            }
        }

        private void WriteEquationVerificationResult(string testName, bool passed, string detail)
        {
            string status = passed ? "PASS" : "FAIL";
            string message = "Milestone 13 verification " + status + ": " + testName + ". " + detail;
            RuntimeDiagnostics.Write(message);
            if (passed)
            {
                _loggingService?.LogInfo(message);
                return;
            }

            _loggingService?.LogError(message);
        }
        private void CloseVerificationDocument(Word.Document? document)
        {
            if (document == null)
            {
                return;
            }

            try
            {
                document.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
            }
            catch (Exception exception)
            {
                _loggingService?.LogError("Failed to close verification document.", exception);
                RuntimeDiagnostics.Write("Failed to close verification document. Exception: " + exception.Message);
            }
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}

































































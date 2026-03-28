# Architecture Summary

`WordAiAddin` is a Word VSTO add-in with a layered structure so Word interop, UI, AI networking, settings, and packaging remain separated.

## Solution Layout

```text
WordAiAddin.sln
installer/
  Build-WordAiAddinMsi.ps1
  Install-WordAiAddin.ps1
  Uninstall-WordAiAddin.ps1
docs/
  ARCHITECTURE.md
  KNOWN-LIMITATIONS.md
  MANUAL-TEST-CHECKLIST.md
  RELEASE-CHECKLIST.md
samples/
  app-settings.sample.xml
src/
  WordAiAddin/
    ThisAddIn.cs
    ThisAddIn.Designer.cs
    ThisAddIn.Designer.xml
    Ribbon/
      AiRibbon.cs
      AiRibbon.Designer.cs
    TaskPane/
      ReviewPaneControl.cs
      SettingsControl.cs
      CustomPromptDialog.cs
    Services/
      EditApplicationService.cs
      EquationService.cs
      LoggingService.cs
      OpenRouterClient.cs
      PromptBuilderService.cs
      ResponseParserService.cs
      RibbonCommandService.cs
      SelectionService.cs
      SettingsService.cs
      TaskPaneManagerService.cs
      WordDocumentService.cs
    Models/
      AiPromptMode.cs
      AiRequestOptions.cs
      AiResult.cs
      AppSettings.cs
      DocumentContext.cs
      EquationDetectionResult.cs
      LoggingInitializationResult.cs
      OperationResult.cs
      PromptBuildResult.cs
      ReviewPaneButtonState.cs
      ReviewSessionState.cs
    Infrastructure/
      HttpClientFactory.cs
      SecureStorage.cs
    Utilities/
      OpenRouterVerificationServer.cs
      RuntimeDiagnostics.cs
      TextCleaner.cs
      UiThreadHelpers.cs
      WordInteropHelpers.cs
```

## Layer Responsibilities

### `ThisAddIn`

- owns Word add-in startup and shutdown lifecycle
- creates long-lived services
- registers ribbon, task pane, and Word event hooks

### `Ribbon`

- hosts the VSTO ribbon designer surface
- keeps button handlers thin
- delegates work into `RibbonCommandService`

### `TaskPane`

- renders review and settings UI in WinForms controls
- stays presentation-focused
- avoids direct networking and low-level Word interop

### `Services`

- `WordDocumentService`: safe Word document and selection access
- `SelectionService`: focused selection helpers
- `PromptBuilderService`: centralized prompt construction
- `OpenRouterClient`: HTTP request dispatch and response retrieval
- `ResponseParserService`: normalized success and error parsing
- `EditApplicationService`: applies approved content back into Word
- `EquationService`: equation detection, cleanup, prompting, and Word equation insertion
- `SettingsService`: persistence, validation, defaults, and secret metadata coordination
- `LoggingService`: local diagnostics, redaction, and retention
- `TaskPaneManagerService`: task-pane creation, reuse, and per-window state sync
- `RibbonCommandService`: shared command pipeline for ribbon and pane actions

### `Models`

- stores normalized request, result, and UI state objects
- keeps long-lived state free from fragile COM objects where possible

### `Infrastructure`

- `HttpClientFactory`: timeout-aware client configuration
- `SecureStorage`: DPAPI-backed local secret storage

### `Utilities`

- focused helpers for text cleanup, UI thread marshaling, Word interop guardrails, and diagnostics

### `installer`

- `Build-WordAiAddinMsi.ps1`: stages the Release payload and authors the MSI package
- `Install-WordAiAddin.ps1`: validates prerequisites, installs the MSI, and performs per-user VSTO registration
- `Uninstall-WordAiAddin.ps1`: removes the per-user VSTO registration and uninstalls the MSI payload

## Runtime Flow

### Prose editing flow

1. A ribbon or pane action routes into `RibbonCommandService`.
2. `WordDocumentService` resolves the active selection or fallback scope.
3. `SettingsService` loads and validates the OpenRouter configuration.
4. `PromptBuilderService` builds the prompt for the selected mode.
5. `OpenRouterClient` sends the request and `ResponseParserService` normalizes the result.
6. `TaskPaneManagerService` updates `ReviewPaneControl`.
7. `EditApplicationService` applies output only after explicit user action.

### Equation flow

1. The user invokes an equation command from the ribbon.
2. `EquationService` prepares or converts equation content.
3. The review pane shows the suggested equation when the command is AI-backed.
4. The approved result is inserted as a real Word equation object.

### MSI packaging flow

1. Build the add-in in `Release`.
2. Run `installer/Build-WordAiAddinMsi.ps1`.
3. The script stages only the required VSTO payload files and creates a current-user MSI.
4. Run `installer/Install-WordAiAddin.ps1`.
5. The install helper validates prerequisites, runs `msiexec`, and registers the installed `.vsto` through `VSTOInstaller.exe`.
6. Word reads the current-user add-in registration and loads the installed add-in.

## Safety Boundaries

- Word COM access is concentrated in Word-facing services.
- Networking stays outside the ribbon and pane classes.
- The add-in defaults to preview-first behavior before document modification.
- The MSI stages only release binaries and excludes logs, local settings, and secrets.
- API keys are never hardcoded and are not stored in plain XML.

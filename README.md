# WordAiAddin

WordAiAddin is a Microsoft Word VSTO add-in for Windows desktop Word. It sends selected document text to a configured OpenRouter model, shows the AI result in a review pane, and lets the user apply changes back into the document in a controlled preview-first workflow.

## Features

- Ribbon-based Word integration with prose editing modes and equation commands.
- Review pane with source preview, generated preview, retry, cancel, copy, replace, insert-below, and new-document actions.
- Secure local OpenRouter configuration with DPAPI-protected API-key storage.
- Dedicated equation workflow for converting selected content or AI-produced LaTeX into real Word equation objects.
- Structured local logging with redaction, retention, and opt-in developer-only debug previews.
- Current-user MSI packaging with prerequisite-aware install and uninstall helper scripts.

## Prerequisites

- Windows 10 or Windows 11
- Microsoft Word Desktop
- .NET Framework 4.8 or later
- Microsoft Visual Studio Tools for Office Runtime

## Install From MSI

Recommended install path:

1. Download the release package.
2. Open PowerShell.
3. Run:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Install-WordAiAddin.ps1
```

What the install helper does:

- validates prerequisites
- installs the MSI payload into `%LOCALAPPDATA%\Programs\WordAiAddin`
- registers the installed `.vsto` manifest with the VSTO runtime for the current user
- normalizes the Word add-in registry entry for `AI Writing Assistant`

After installation:

1. Open Microsoft Word.
2. Confirm the `AI Writing Assistant` ribbon appears.
3. Open `Settings` and configure OpenRouter.

Built MSI output path in this repo:

- `artifacts/installer/WordAiAddin-1.0.0.msi`

## Configure OpenRouter

1. Open Word.
2. Open the `Settings` pane from the ribbon.
3. Enter:
   - OpenRouter API key
   - Base URL, usually `https://openrouter.ai/api/v1`
   - Chat path, usually `/chat/completions`
   - Model name, for example `openai/gpt-4.1-mini`
4. Save the settings.
5. Click `Test Connection`.

## Uninstall

Recommended uninstall path:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Uninstall-WordAiAddin.ps1
```

The uninstall helper removes the VSTO registration and then removes the MSI-installed files.

## Build From Source

### Add-in

```powershell
& "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" .\WordAiAddin.sln /t:Clean,Build /p:Configuration=Release
```

### MSI

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Build-WordAiAddinMsi.ps1 -Configuration Release
```

## Local Storage

Application data is stored under `%LOCALAPPDATA%\WordAiAddin`:

- `Config\app-settings.xml`: non-secret settings
- `SecureStorage\*.bin`: DPAPI-protected API key
- `Logs\session-*.log`: local diagnostics

Debug previews are disabled by default. If a developer enables debug logging locally, the session log can include truncated source text, prompts, and AI responses for troubleshooting.

Sample non-secret configuration:

- [`samples/app-settings.sample.xml`](samples/app-settings.sample.xml)

## Documentation

- setup and build details: [`SETUP.md`](SETUP.md)
- architecture summary: [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md)
- security policy: [`SECURITY.md`](SECURITY.md)
- release notes: [`CHANGELOG.md`](CHANGELOG.md)



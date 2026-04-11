# Setup

## Visual Studio Prerequisites

Install Visual Studio 2022 with:

- `.NET desktop development`
- `Office/SharePoint development`

Also install:

- .NET Framework 4.8 targeting pack
- Microsoft Visual Studio Tools for Office Runtime

## Office Prerequisites

- Microsoft Word Desktop installed locally
- permission to load Word add-ins for the current Windows user

## Build The Add-in

```powershell
& "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" .\WordAiAddin.sln /t:Clean,Build /p:Configuration=Release
```

Expected Release outputs under `src\WordAiAddin\bin\Release`:

- `WordAiAddin.dll`
- `WordAiAddin.dll.manifest`
- `WordAiAddin.vsto`
- `Microsoft.Office.Tools.Common.v4.0.Utilities.dll`

## Build The MSI

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Build-WordAiAddinMsi.ps1 -Configuration Release
```

Expected MSI output:

- `artifacts\installer\WordAiAddin-1.0.0.msi`

## Install For Local Validation

Build the MSI first, then run the install helper.

Recommended path:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Build-WordAiAddinMsi.ps1 -Configuration Release
powershell.exe -ExecutionPolicy Bypass -File .\installer\Install-WordAiAddin.ps1
```

The install helper uses `artifacts\installer\WordAiAddin-1.0.0.msi` by default. If that exact filename is missing, it falls back to the newest `artifacts\installer\WordAiAddin-*.msi` package. You can also point it at a specific package explicitly:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Install-WordAiAddin.ps1 -MsiPath .\artifacts\installer\WordAiAddin-1.0.0.msi
```

This helper:

- checks for .NET Framework 4.8+
- checks for the VSTO runtime
- checks for Microsoft Word Desktop
- installs the MSI into `%LOCALAPPDATA%\Programs\WordAiAddin`
- registers the installed `.vsto` with the VSTO runtime for the current user
- refreshes the Word add-in registry entry with the public ribbon name and description

If no MSI package is present, the helper stops with the exact `Build-WordAiAddinMsi.ps1` command to run next.

For upgrade or update validation, rebuild the MSI and run the same install helper again. The helper removes the previous MSI package first and then installs the new one.

## Configure A Provider After Install

1. Open Word.
2. Confirm the `AI Writing Assistant` ribbon is visible.
3. Open `Settings`.
4. Choose `OpenRouter` or `Local`.
5. Enter a valid base URL, chat path, and model.
6. Enter an API key only if the selected provider requires one.
7. Save.
8. Click `Test Connection`.

OpenRouter example:

- Provider: `OpenRouter`
- Base URL: `https://openrouter.ai/api/v1`
- Chat path: `/chat/completions`
- Model: `openai/gpt-4.1-mini` or `qwen/qwen3-235b-a22b-2507` or `google/gemma-4-26b-a4b-it`

Local example:

- Provider: `Local`
- Base URL: `http://127.0.0.1:1234/v1` or `http://127.0.0.1:8080/v1`
- Chat path: `/chat/completions`
- Model: `unsloth/gemma-4-E4B-it-GGUF` or `gemma-4-E4B-it-IQ4_XS.gguf` (it does not mattar)

The local provider option requires a local OpenAI-compatible server to already be running before Word sends a request.

## Uninstall

Use the helper so both the VSTO registration and the MSI payload are removed:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\installer\Uninstall-WordAiAddin.ps1
```

## Signing Note

This public source export does not include any signing certificate or private key.

If you need signed VSTO manifests or release packaging, create or import your own local code-signing certificate outside the repository and configure the project for your environment before publishing builds.


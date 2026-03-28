# Manual Test Checklist

## MSI Install

- Build the Release add-in successfully.
- Build `artifacts/installer/WordAiAddin-1.0.0.msi` successfully.
- Run `installer/Install-WordAiAddin.ps1` successfully.
- Confirm files are installed under `%LOCALAPPDATA%\Programs\WordAiAddin`.
- Confirm the Word add-in registry key exists under `HKCU\Software\Microsoft\Office\Word\Addins\WordAiAddin`.

## Word Load

- Open Microsoft Word after install.
- Confirm the `AI Writing Assistant` ribbon appears.
- Close and reopen Word and confirm the add-in still loads.

## Settings

- Open `Settings`.
- Save valid OpenRouter settings.
- Restart Word and confirm settings persist.
- Confirm the API key remains masked in the UI.
- Confirm `Test Connection` succeeds with a valid key.

## Prose Workflow

- Select text and run `Improve Writing`.
- Confirm source and generated previews appear.
- Confirm `Replace Selection` works.
- Confirm `Insert Below` works.
- Confirm `Copy` works.
- Confirm `Open in New Document` works.

## Equation Workflow

- Select equation-like text and run `Convert Selected Text to Equation`.
- Select prose describing an equation and run `Insert AI Equation`.
- Confirm the review pane shows the suggested equation.
- Confirm applying it inserts a real Word equation object.

## Guardrails

- Confirm no-selection handling is friendly.
- Confirm invalid API key handling is friendly.
- Confirm timeout handling is friendly.
- Confirm protected/read-only document apply actions are blocked cleanly.

## Reinstall

- Run `installer/Install-WordAiAddin.ps1` again over an existing install.
- Confirm the add-in still loads after the helper finishes.

## Uninstall

- Run `installer/Uninstall-WordAiAddin.ps1`.
- Confirm the Word add-in registry key is removed.
- Confirm the install folder is removed.
- Reopen Word and confirm the ribbon no longer loads.

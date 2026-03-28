# Release Checklist

## Repository Safety

- Confirm no API keys, logs, or machine-specific settings are tracked.
- Confirm no signing certificate or private key files are committed.
- Confirm `bin/`, `obj/`, `.vs/`, `.vscode/`, and `artifacts/` are not staged.
- Confirm generated `setup.inf` and `setup.rpt` files are absent.

## Documentation

- Confirm `README.md` matches the tested helper-based MSI install flow.
- Confirm `SETUP.md` matches the current build, install, reinstall, and uninstall commands.
- Confirm `SECURITY.md`, `CHANGELOG.md`, and `LICENSE` are present.
- Confirm limitations and manual test docs are up to date.

## Release Build

- Build the add-in in `Release`.
- Build the MSI.
- Install with `installer/Install-WordAiAddin.ps1`.
- Open Word and confirm the ribbon loads.
- Run the core `Improve Writing` flow.
- Re-run the install helper to verify the practical upgrade path.
- Uninstall with `installer/Uninstall-WordAiAddin.ps1`.

## Final Publish

- Tag the release version.
- Upload the MSI release artifact.
- Add release notes from `CHANGELOG.md`.
- Publish only after local signing configuration and clean-machine validation are complete.

# Known Limitations

- Public distribution still requires a trusted release signing certificate for the VSTO manifests.
- The tested MSI release flow is current-user installation, not machine-wide Office deployment.
- A completely clean-machine validation outside the development workstation is still recommended before the first public release.
- The add-in focuses on safe text-first editing; rich formatting preservation remains conservative.
- The equation workflow prioritizes LaTeX-like input first and may require manual adjustment for unusual model output.

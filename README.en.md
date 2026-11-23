<div align="center">

<img src="docs/assets/wordlens-banner.svg" width="100%" alt="WordLens demo showing a mountain photo in a Word document enlarged in the viewer after a double-click">

# WordLens

[简体中文](README.md) | **English**

**A Windows Word add-in that lets you double-click images to preview them**

</div>

## Quick start

WordLens supports Windows 11 x64 and requires 64-bit desktop Microsoft 365 Word or Word 2024.

1. Download the installer from [GitHub Releases](https://github.com/Holden-Cross/word-lens/releases). Each release includes a `.sha256` checksum file.
2. Save your documents, close Word, and run the installer. See the [installation guide](installer/Installation.md#english) for runtime requirements, Windows security prompts, and uninstall instructions.
3. Start Word, open a `.docx` document, and double-click an image in the document body to preview it. See [features and supported image types](docs/spec.md) for details.

## Privacy

WordLens processes documents and images locally. Image previews work offline and do not upload documents or images. If the VSTO Runtime is missing, the installer prompts you to download and install it.

See [configuration and logs](installer/Installation.md#configuration-and-logs) for the locations of local data and log files.

## Development

### Documentation

- [Features and supported image types](docs/spec.md)
- [Technical design](docs/design.md)
- [Development and build](docs/development.md)

### Requirements

- Windows 11 x64
- .NET Framework 4.8 targeting pack
- PowerShell 7
- 64-bit desktop Word
- VSTO Runtime
- .NET SDK
- Office PIA
- Office/SharePoint development tools for Visual Studio

### Setup

- Check the local development environment ``.\scripts\Check-Environment.ps1``
- Initialize the development environment ``.\scripts\Initialize-Environment.ps1``

### Build

- Build the VSTO add-in and register it as a development add-in for the current user ``.\scripts\Build-AddIn.ps1``
- Build the installer ``.\scripts\Build-Installer.ps1``
    - Specify an output directory with ``-OutputDirectory``

### Test

- Run all tests ``.\scripts\Test.ps1``

### Cleanup

- Format the code ``.\scripts\Format-Code.ps1``
- Stop all running Word instances ``.\scripts\Stop-Word.ps1``
    - Preview changes with ``-WhatIf``
- Unregister the WordLens add-in for the current user ``.\scripts\Unregister-AddIn.ps1``
    - Preview changes with ``-WhatIf``
    - Skip the prompt and keep the certificate with ``-CleanCertificate:$false``
- Clean up the development environment ``.\scripts\Clean-Development.ps1``
    - Preview changes with ``-WhatIf``
    - Confirm each action with ``-Confirm``

## License

WordLens is licensed under the [MIT License](LICENSE). See [Third-Party Notices](THIRD-PARTY-NOTICES.md) for the components it distributes.

## AI usage

### Level of AI involvement

- [ ] **None**. No AI was used in development.
- [ ] **Writing assistance**. AI was used mainly for autocomplete, code explanations, or localized edits.
- [ ] **Collaborative development**. AI helped implement functions, modules, or complex logic. The developer led design and integration.
- [x] **AI-led development**. AI helped produce the main architecture or substantial portions of the core code. The developer primarily defined requirements, guided the work, and made adjustments.

### Code verification status

- [ ] Systematic manual code review completed
- [x] Automated tests passed
- [ ] Comprehensive review or verification pending

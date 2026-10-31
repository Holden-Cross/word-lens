#Requires -Version 7.0
<#
.SYNOPSIS
Runs all automated application, build tooling, installer and uninstall tests.
.DESCRIPTION
Run in an interactive desktop session with Word closed. Application tests use
Word COM and overwrite the clipboard. Installer tests build a signed package
and may download build dependencies; uninstall tests use temporary registry keys.
Manual acceptance and uninstall wizard preview are not included.
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$pwsh = Join-Path $PSHOME 'pwsh.exe'
$suites = @(
    @{ Script = 'Test-InstallerCommit.ps1'; Arguments = @() }
    @{ Script = 'Test-DependencyDownload.ps1'; Arguments = @() }
    @{ Script = 'Test-InnoSetup.ps1'; Arguments = @() }
    @{ Script = 'Test-VisualStudio.ps1'; Arguments = @() }
    @{ Script = 'Test-OfficePia.ps1'; Arguments = @() }
    @{ Script = 'Test-SigningCertificate.ps1'; Arguments = @() }
    @{ Script = 'Test-InitializeEnvironment.ps1'; Arguments = @() }
    @{ Script = 'Test-ApplicationTestProcess.ps1'; Arguments = @() }
    @{ Script = 'Test-Application.ps1'; Arguments = @('-Viewer', '-Word') }
    @{ Script = 'Test-InstallerCommitBuild.ps1'; Arguments = @() }
    # Includes configuration tests and runs Test-SetupLogging.ps1 before payload cleanup.
    @{ Script = 'Test-Installer.ps1'; Arguments = @('-SetupLogging') }
    @{ Script = 'Test-SetupFailures.ps1'; Arguments = @() }
    @{ Script = 'Test-RuntimeUninstall.ps1'; Arguments = @() }
    @{ Script = 'Test-UninstallWizard.ps1'; Arguments = @() }
)
foreach ($suite in $suites) {
    Write-Host "Running $($suite.Script) $($suite.Arguments -join ' ')"
    $scriptPath = Join-Path $PSScriptRoot $suite.Script
    $suiteArguments = $suite.Arguments
    # Isolate module mocks, functions and native exit codes between suites.
    & $pwsh -NoProfile -File $scriptPath @suiteArguments
    if ($LASTEXITCODE -ne 0) {
        throw "$($suite.Script) failed with exit code $LASTEXITCODE."
    }
}
Write-Host 'All automated test suites passed.'

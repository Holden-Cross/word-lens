#Requires -Version 7.0
<#
.SYNOPSIS
Runs automated checks suitable for a Windows hosted runner without desktop Word.
.DESCRIPTION
Requires PowerShell 7, .NET SDK, .NET Framework 4.8 targeting pack and Visual Studio
Office development tools/PIAs. Run from any directory. No Word, viewer UI or real
installation is started. Close Word before running locally: installer configuration
checks reject cleanup while Word is running in the current session.
The application test entry point prepares development
signing and Office props; CI imports the separate release certificate afterwards.
.EXAMPLE
.\scripts\Test-CI.ps1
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
    @{ Script = 'Test-ReleaseSigning.ps1'; Arguments = @() }
    @{ Script = 'Test-Application.ps1'; Arguments = @() }
    @{ Script = 'Test-Installer.ps1'; Arguments = @('-ConfigurationOnly') }
)
foreach ($suite in $suites) {
    Write-Host "Running $($suite.Script) $($suite.Arguments -join ' ')"
    $scriptPath = Join-Path $PSScriptRoot $suite.Script
    $suiteArguments = $suite.Arguments
    & $pwsh -NoProfile -NonInteractive -File $scriptPath @suiteArguments
    if ($LASTEXITCODE -ne 0) { throw "$($suite.Script) failed with exit code $LASTEXITCODE." }
}
Write-Host 'All CI test suites passed.'

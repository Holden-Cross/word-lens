#Requires -Version 7.0
[CmdletBinding()]
param(
    [switch]$Word,
    [switch]$Viewer,
    [string]$OutputDirectory,
    [ValidateRange(1, 2147483)][int]$TimeoutSeconds = 300,
    [ValidateRange(0, 2147483646)][int]$RetryCount = 1,
    [ValidateRange(0, 2147483)][int]$RetryDelaySeconds = 2
)
$ErrorActionPreference = 'Stop'
if ($Word) {
    Write-Host 'Do not interact with the computer during Word desktop tests. Switching windows, clicking, scrolling, or typing can interrupt Locate.'
}
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'ApplicationTestProcess.psm1') -Force
$initializationTimer = [Diagnostics.Stopwatch]::StartNew()
try {
    $null = & (Join-Path $PSScriptRoot 'Initialize-Environment.ps1')
} finally {
    Write-Host ("Application environment initialization elapsed {0:F2}s." -f $initializationTimer.Elapsed.TotalSeconds)
}
$previousTemp = $env:TEMP
$previousTmp = $env:TMP
$temporaryRoot = Join-Path $repo 'artifacts/test-temp'
$testTemp = Join-Path $temporaryRoot ('run-' + [guid]::NewGuid().ToString('N'))
Push-Location $repo
try {
    $null = New-Item -ItemType Directory -Path $testTemp
    $env:TEMP = $testTemp
    $env:TMP = $testTemp
    $buildArguments = @('build', 'tests/WordLens.Tests/WordLens.Tests.csproj', '--no-restore', '-m:1', '-p:UseSharedCompilation=false')
    if ($OutputDirectory) { $buildArguments += @('--output', $OutputDirectory) }
    $buildTimer = [Diagnostics.Stopwatch]::StartNew()
    try {
        dotnet @buildArguments
        if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
    } finally {
        Write-Host ("Application build elapsed {0:F2}s." -f $buildTimer.Elapsed.TotalSeconds)
    }
    $runner = Join-Path $repo 'tests/WordLens.Tests/bin/Debug/net48/WordLens.Tests.exe'
    if ($OutputDirectory) { $runner = Join-Path ([System.IO.Path]::GetFullPath($OutputDirectory)) 'WordLens.Tests.exe' }
    $execution = @{
        Path = $runner
        WorkingDirectory = $repo
        TimeoutSeconds = $TimeoutSeconds
        RetryCount = $RetryCount
        RetryDelaySeconds = $RetryDelaySeconds
    }
    Invoke-WordLensApplicationTest @execution -Name 'Unit tests'
    if ($Viewer) {
        Invoke-WordLensApplicationTest @execution -Name 'Live viewer DPI tests' -Arguments '--viewer-dpi'
        Invoke-WordLensApplicationTest @execution -Name 'Viewer controls tests' -Arguments '--viewer-controls'
        Invoke-WordLensApplicationTest @execution -Name 'Viewer transition tests' -Arguments '--viewer-transitions'
        Invoke-WordLensApplicationTest @execution -Name 'Viewer smoke test' -Arguments '--viewer'
    }
    if ($Word) {
        Invoke-WordLensApplicationTest @execution -Name 'Word monitor DPI tests' -Arguments '--word-monitors' -Word
        Invoke-WordLensApplicationTest @execution -Name 'Word monitor DPI tests after warmup' -Arguments '--word-monitors-warm' -Word
        Invoke-WordLensApplicationTest @execution -Name 'Word startup index tests' -Arguments '--index-startup' -Word
        Invoke-WordLensApplicationTest @execution -Name 'Word transition tests' -Arguments '--word-transitions' -Word
        Invoke-WordLensApplicationTest @execution -Name 'Word integration tests' -Arguments '--word' -Word
    }
} finally {
    $env:TEMP = $previousTemp
    $env:TMP = $previousTmp
    Pop-Location
    $resolvedTemp = [System.IO.Path]::GetFullPath($testTemp)
    $resolvedRoot = [System.IO.Path]::GetFullPath($temporaryRoot) + [System.IO.Path]::DirectorySeparatorChar
    if (-not $resolvedTemp.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Test temporary directory is outside the workspace temporary root.'
    }
    if (Test-Path -LiteralPath $resolvedTemp) { Remove-Item -LiteralPath $resolvedTemp -Recurse -Force }
}

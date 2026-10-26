#Requires -Version 7.0
[CmdletBinding()]
param([string]$IsccPath)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
if (!$IsccPath) {
    Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
    $IsccPath = Resolve-WordLensRepositoryInnoSetup -Repository $repo
}
$IsccPath = (Resolve-Path -LiteralPath $IsccPath).Path
$temporaryRoot = Join-Path $repo 'artifacts/test-temp'
$testTemp = Join-Path $temporaryRoot ('runtime-uninstall-' + [guid]::NewGuid().ToString('N'))
try {
    $null = New-Item -ItemType Directory -Path $testTemp
    $include = Join-Path $repo 'installer/RuntimeUninstall.iss'
    $wizardInclude = Join-Path $repo 'installer/UninstallWizard.iss'
    & $IsccPath /Qp "/DOutput=$testTemp" "/DProductionInclude=$include" "/DWizardInclude=$wizardInclude" (Join-Path $repo 'tests/WordLens.Setup.Tests/RuntimeUninstall.iss')
    if ($LASTEXITCODE -ne 0) { throw 'Runtime uninstall test compilation failed.' }
    $info = [Diagnostics.ProcessStartInfo]::new((Join-Path $testTemp 'runtime-removal-tests.exe'))
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    foreach ($case in @('/wordlensinteractive /expectinteractive=true', '/WORDLENSINTERACTIVE=false', '')) {
        $info.Arguments = '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART ' + $case
        $process = [Diagnostics.Process]::Start($info)
        try {
            if (!$process.WaitForExit(20000)) { throw 'Runtime uninstall tests did not exit.' }
            # InitializeSetup deliberately returns False, so no installation takes place.
            if ($process.ExitCode -ne 1) { throw "Unexpected test cancellation exit code: $($process.ExitCode)" }
        } finally { $process.Dispose() }
        $report = Get-Content -LiteralPath (Join-Path $testTemp 'results.txt') -Raw
        Write-Output $report.TrimEnd()
        if ($report.Contains('FAIL ') -or !$report.Contains('22 runtime removal checks passed.')) {
            throw 'Runtime uninstall tests failed.'
        }
    }
} finally {
    $resolvedTemp = [IO.Path]::GetFullPath($testTemp)
    $resolvedRoot = [IO.Path]::GetFullPath($temporaryRoot) + [IO.Path]::DirectorySeparatorChar
    if (!$resolvedTemp.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Runtime test directory escapes workspace test root.' }
    if (Test-Path -LiteralPath $resolvedTemp) { Remove-Item -LiteralPath $resolvedTemp -Recurse -Force }
}

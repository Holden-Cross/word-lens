#Requires -Version 7.0
[CmdletBinding()]
param([switch]$ConfigurationOnly, [switch]$SetupLogging)
$ErrorActionPreference = 'Stop'
if ($ConfigurationOnly -and $SetupLogging) { throw 'SetupLogging requires a full installer build; omit ConfigurationOnly.' }
$repo = Split-Path $PSScriptRoot -Parent
$temporaryRoot = Join-Path $repo 'artifacts/test-temp'
$testTemp = Join-Path $temporaryRoot ('installer-' + [guid]::NewGuid().ToString('N'))
try {
    $null = New-Item -ItemType Directory -Path $testTemp
    $build = Join-Path $testTemp 'installer'
    if ($ConfigurationOnly) {
        $null = New-Item -ItemType Directory -Path $build
        'namespace WordLens.Setup { internal static class ReleaseIdentity { internal const string PublicKey = "configuration-test-only"; internal const string Version = "1.0.0"; } }' |
            Set-Content -LiteralPath (Join-Path $build 'ReleaseIdentity.cs') -Encoding utf8
    } else {
        & (Join-Path $PSScriptRoot 'Build-Installer.ps1') -OutputDirectory $testTemp
        $sourceNotices = Join-Path $repo 'THIRD-PARTY-NOTICES.md'
        $payloadNotices = Join-Path $build 'payload/THIRD-PARTY-NOTICES.md'
        if ((Get-FileHash -LiteralPath $sourceNotices).Hash -ne (Get-FileHash -LiteralPath $payloadNotices).Hash) {
            throw 'Installer payload third-party notices differ from the repository file.'
        }
        Write-Output 'PASS installer payload includes the repository third-party notices'
    }
    $exe = Join-Path $build 'WordLens.Setup.Tests.exe'
    & (Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe') /nologo /target:exe /platform:x64 /main:SetupTests "/out:$exe" /r:System.Xml.Linq.dll /r:System.Security.dll (Join-Path $repo 'src/WordLens.Setup/Program.cs') (Join-Path $repo 'src/WordLens.Setup/SetupLogWatcher.cs') (Join-Path $repo 'src/WordLens.Setup/UninstallRelaunch.cs') (Join-Path $repo 'src/WordLens.Core/AppConfiguration.cs') (Join-Path $repo 'tests/WordLens.Setup.Tests/SetupTests.cs') (Join-Path $repo 'tests/WordLens.Setup.Tests/ConfigurationTests.cs') (Join-Path $build 'ReleaseIdentity.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Installer test compilation failed.' }
    if ($ConfigurationOnly) { & $exe --configuration }
    else { & $exe (Join-Path $build 'payload') }
    if ($LASTEXITCODE -ne 0) { throw 'Installer tests failed.' }
    if ($SetupLogging) {
        & (Join-Path $PSScriptRoot 'Test-SetupLogging.ps1') -HelperPath (Join-Path $build 'payload/WordLens.Setup.exe')
    }
    $outside = Join-Path $testTemp 'outside-data'
    $userData = Join-Path $testTemp 'user-data'
    $null = New-Item -ItemType Directory -Path $outside, $userData
    $sentinel = Join-Path $outside 'keep.txt'
    Set-Content -LiteralPath $sentinel -Value 'keep'
    $junction = Join-Path $userData 'linked-data'
    $null = New-Item -ItemType Junction -Path $junction -Target $outside
    try {
        & $exe --cleanup-data $userData
        if ($LASTEXITCODE -eq 0 -or !(Test-Path -LiteralPath $sentinel)) { throw 'Cleanup followed a nested junction.' }
        & $exe --cleanup-data $junction
        if ($LASTEXITCODE -eq 0 -or !(Test-Path -LiteralPath $sentinel)) { throw 'Cleanup followed a user data root junction.' }
        Write-Output 'PASS user data cleanup rejects root and nested junctions and preserves external files'
    } finally {
        # Remove only the verified junction itself before the normal test-directory cleanup.
        if (([IO.Path]::GetFullPath($junction)).StartsWith([IO.Path]::GetFullPath($testTemp) + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase) -and
            (Test-Path -LiteralPath $junction)) { Remove-Item -LiteralPath $junction -Force }
    }
} finally {
    $resolvedTemp = [IO.Path]::GetFullPath($testTemp)
    $resolvedRoot = [IO.Path]::GetFullPath($temporaryRoot) + [IO.Path]::DirectorySeparatorChar
    if (!$resolvedTemp.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Installer test temporary directory is outside the workspace temporary root.'
    }
    if (Test-Path -LiteralPath $resolvedTemp) { Remove-Item -LiteralPath $resolvedTemp -Recurse -Force }
}

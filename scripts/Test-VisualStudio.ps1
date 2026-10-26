#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'OfficePia.psm1') -Force
$testRoot = Join-Path (Split-Path $PSScriptRoot -Parent) ('artifacts/vs-tests-' + [guid]::NewGuid().ToString('N'))
function Assert($condition, $message) { if (!$condition) { throw $message } }
function New-TestInstallation($name, [bool]$msbuild, [bool]$officeTools) {
    $root = Join-Path $testRoot $name
    foreach ($relative in @(
        if ($msbuild) { 'MSBuild/Current/Bin/MSBuild.exe' }
        if ($officeTools) { 'MSBuild/Microsoft/VisualStudio/v17.0/OfficeTools/Microsoft.VisualStudio.Tools.Office.targets' }
    )) {
        $path = Join-Path $root $relative
        $null = New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force
        Set-Content -LiteralPath $path -Value 'fixture'
    }
    return $root
}
try {
    $buildOnly = New-TestInstallation 'A build only' $true $false
    $officeOnly = New-TestInstallation 'B office only' $false $true
    $complete = New-TestInstallation 'C complete & tools' $true $true
    $otherComplete = New-TestInstallation 'D complete' $true $true
    $selected = Resolve-WordLensVisualStudio -Installations @($otherComplete, $officeOnly, $complete, $buildOnly, $complete)
    Assert ($selected.InstallationPath -eq $complete) 'Must select the first complete installation in path order.'
    Assert ($selected.MSBuildPath -eq (Join-Path $complete 'MSBuild/Current/Bin/MSBuild.exe')) 'MSBuild must belong to the selected installation.'
    Assert ($selected.OfficeTargetsPath -eq (Join-Path $complete 'MSBuild/Microsoft/VisualStudio/v17.0/OfficeTools/Microsoft.VisualStudio.Tools.Office.targets')) 'Office targets must belong to the selected installation.'
    foreach ($roots in @(@($buildOnly, $officeOnly), @())) {
        $message = ''
        try { $null = Resolve-WordLensVisualStudio -Installations $roots }
        catch { $message = $_.Exception.Message }
        Assert ($message -like '*both MSBuild and Office/SharePoint*') 'Missing complete installation must fail clearly.'
    }
    Write-Output 'Visual Studio selection tests passed.'
} finally {
    $boundary = [IO.Path]::GetFullPath((Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (![IO.Path]::GetFullPath($testRoot).StartsWith($boundary, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test cleanup path escapes artifacts.' }
    if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
}

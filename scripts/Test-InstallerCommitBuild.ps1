#Requires -Version 7.0
[CmdletBinding()]
param([string]$AssemblyPath, [AllowEmptyString()][string]$ExpectedCommit = '')
$ErrorActionPreference = 'Stop'
if ($AssemblyPath) {
    # Inspect each build in a fresh process to avoid cached assemblies and DLL locks.
    $assembly = [Reflection.Assembly]::LoadFrom($AssemblyPath)
    $metadata = @($assembly.GetCustomAttributesData() | Where-Object {
        $_.AttributeType.FullName -eq 'System.Reflection.AssemblyMetadataAttribute' -and
        $_.ConstructorArguments[0].Value -ceq 'WordLensInstallerCommit'
    })
    if ($ExpectedCommit) {
        if ($metadata.Count -ne 1 -or $metadata[0].ConstructorArguments[1].Value -cne $ExpectedCommit) {
            throw 'Installer assembly must contain the complete commit ID.'
        }
    } elseif ($metadata.Count -ne 0) { throw 'Commit metadata leaked into a build without installer commit information.' }
    $expected = 'WordLens v' + $assembly.GetName().Version.ToString(3)
    if ($ExpectedCommit) { $expected += [Environment]::NewLine + 'Commit: ' + $ExpectedCommit.Substring(0, 7).ToLowerInvariant() }
    $actual = $assembly.GetType('WordLens.Viewer.RepositoryInfo').GetField('ToolTip', [Reflection.BindingFlags]'Static,NonPublic').GetValue($null)
    if ($actual -cne $expected) { throw "Unexpected tooltip: $actual" }
    exit 0
}

$repo = Split-Path $PSScriptRoot -Parent
$commit = 'abcdef0123456789abcdef0123456789abcdef01'
$pwsh = Join-Path $PSHOME 'pwsh.exe'
$project = Join-Path $repo 'tests/WordLens.Tests/WordLens.Tests.csproj'
# Reuse each configuration's intermediate files deliberately to test incremental builds.
$cases = @(
    @{ Name = 'Debug development'; Configuration = 'Debug'; Packaging = ''; Commit = ''; Expected = '' }
    @{ Name = 'Release development ignores commit property'; Configuration = 'Release'; Packaging = ''; Commit = $commit; Expected = '' }
    @{ Name = 'Installer after development'; Configuration = 'Release'; Packaging = 'metadata-test'; Commit = $commit; Expected = $commit; Controls = $true }
    @{ Name = 'Development after installer'; Configuration = 'Release'; Packaging = ''; Commit = ''; Expected = '' }
    @{ Name = 'Installer with commit again'; Configuration = 'Release'; Packaging = 'metadata-test'; Commit = $commit; Expected = $commit }
    @{ Name = 'Installer without Git after installer with commit'; Configuration = 'Release'; Packaging = 'metadata-test'; Commit = ''; Expected = ''; Controls = $true }
)
foreach ($case in $cases) {
    $log = & dotnet build $project --no-restore -m:1 -p:UseSharedCompilation=false "-p:Configuration=$($case.Configuration)" `
        "-p:WordLensPackagingTargets=$($case.Packaging)" "-p:WordLensInstallerCommit=$($case.Commit)" 2>&1
    if ($LASTEXITCODE -ne 0) { $log | Out-Host; throw "Build failed: $($case.Name)" }
    $output = Join-Path $repo "tests/WordLens.Tests/bin/$($case.Configuration)/net48"
    & $pwsh -NoProfile -File $PSCommandPath -AssemblyPath (Join-Path $output 'WordLens.Viewer.dll') -ExpectedCommit $case.Expected
    if ($LASTEXITCODE -ne 0) { throw "Metadata inspection failed: $($case.Name)" }
    if ($case.Controls) {
        $log = & (Join-Path $output 'WordLens.Tests.exe') --viewer-controls 2>&1
        if ($LASTEXITCODE -ne 0) { $log | Out-Host; throw "Viewer controls failed: $($case.Name)" }
    }
    Write-Host "PASS $($case.Name)"
}

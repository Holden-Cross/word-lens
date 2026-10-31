#Requires -Version 7.0
[CmdletBinding()]
param(
    [string]$HelperPath,
    [string]$IsccPath
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
if (!$HelperPath) { $HelperPath = Join-Path $repo 'artifacts/installer/payload/WordLens.Setup.exe' }
if (!$IsccPath) {
    Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
    $IsccPath = Resolve-WordLensRepositoryInnoSetup -Repository $repo
}
$HelperPath = (Resolve-Path -LiteralPath $HelperPath).Path
$IsccPath = (Resolve-Path -LiteralPath $IsccPath).Path
$temporaryRoot = Join-Path $repo 'artifacts/test-temp'
$testTemp = Join-Path $temporaryRoot ('setup-log-' + [guid]::NewGuid().ToString('N'))
try {
    $null = New-Item -ItemType Directory -Path $testTemp
    $production = Get-Content -LiteralPath (Join-Path $repo 'installer/WordLens.iss') -Raw
    $start = $production.IndexOf('function SetupProcessId()')
    $end = $production.IndexOf('function RunHelperStatus(')
    if ($start -lt 0 -or $end -le $start) { throw 'Setup log watcher functions not found.' }
    # Exercise the production watcher before a deliberate early cancellation: no installation takes place.
    $script = @'
[Setup]
AppName=WordLens Log Test
AppVersion=1.0.0
DefaultDirName={tmp}\WordLensUnused
PrivilegesRequired=lowest
SetupLogging=yes
OutputDir={#Output}
OutputBaseFilename=log-test
Uninstallable=no
[Files]
Source: "{#Helper}"; Flags: dontcopy
[Code]
var HelperPath: String;
'@ + "`r`n" + $production.Substring($start, $end - $start) + @'
function InitializeSetup(): Boolean;
begin
  WatchSetupLog();
  Log('WordLens test deliberately cancelled before installation.');
  Result := False;
end;
'@
    $iss = Join-Path $testTemp 'log-test.iss'
    Set-Content -LiteralPath $iss -Value $script -Encoding utf8
    & $IsccPath /Qp "/DHelper=$HelperPath" "/DOutput=$testTemp" $iss
    if ($LASTEXITCODE -ne 0) { throw 'Log test installer compilation failed.' }
    foreach ($custom in @($false, $true)) {
        $directory = Join-Path $testTemp $(if ($custom) { '自定义 log' } else { '默认 log' })
        $null = New-Item -ItemType Directory -Path $directory
        $info = [Diagnostics.ProcessStartInfo]::new((Join-Path $testTemp 'log-test.exe'))
        $info.UseShellExecute = $false
        $info.CreateNoWindow = $true
        $info.EnvironmentVariables['TEMP'] = $directory
        $info.EnvironmentVariables['TMP'] = $directory
        $info.Arguments = '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART'
        $customLog = Join-Path $directory 'Setup Log custom.txt'
        if ($custom) { $info.Arguments += ' /LOG="' + $customLog + '"' }
        $process = [Diagnostics.Process]::Start($info)
        try {
            if (!$process.WaitForExit(20000)) { throw 'Log test installer did not exit.' }
            if ($process.ExitCode -ne 1) { throw "Unexpected cancellation exit code: $($process.ExitCode)" }
        } finally { $process.Dispose() }
        $deadline = [DateTime]::UtcNow.AddSeconds(15)
        do {
            $logs = @(Get-ChildItem -LiteralPath $directory -Filter 'WordLens Setup Log *.txt')
            if ($custom -or $logs.Count -gt 0) { break }
            Start-Sleep -Milliseconds 100
        } while ([DateTime]::UtcNow -lt $deadline)
        $log = if ($custom) { $customLog } elseif ($logs.Count -eq 1) { $logs[0].FullName } else { throw 'Default log was not renamed.' }
        $content = Get-Content -LiteralPath $log -Raw
        if (!$content.Contains('WordLens test deliberately cancelled') -or !$content.Contains('Log closed.')) {
            throw "Incomplete setup log: $log"
        }
        if ($content.Contains('finalizer could not start')) { throw 'Setup log finalizer failed to start.' }
        if ($custom -and $logs.Count -ne 0) { throw 'Explicit /LOG filename was renamed.' }
        if (!$custom -and @(Get-ChildItem -LiteralPath $directory -Filter 'Setup Log *.txt').Count -ne 0) {
            throw 'Original default log remained after renaming.'
        }
        Write-Output "PASS actual Inno Setup exit and complete log (custom filename: $custom)"
    }
} finally {
    $resolvedTemp = [IO.Path]::GetFullPath($testTemp)
    $resolvedRoot = [IO.Path]::GetFullPath($temporaryRoot) + [IO.Path]::DirectorySeparatorChar
    if (!$resolvedTemp.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Log test directory escapes workspace test root.' }
    if (Test-Path -LiteralPath $resolvedTemp) { Remove-Item -LiteralPath $resolvedTemp -Recurse -Force }
}

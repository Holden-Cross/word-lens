#Requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
$iscc = Resolve-WordLensRepositoryInnoSetup -Repository $repo
$testRoot = Join-Path $repo 'artifacts/test-temp'
$testDirectory = Join-Path $testRoot ('setup-failures-' + [guid]::NewGuid().ToString('N'))
try {
    $null = New-Item -ItemType Directory -Path $testDirectory
    $source = Get-Content -LiteralPath (Join-Path $repo 'installer/WordLens.iss') -Raw
    $messages = $source.Substring($source.IndexOf('[CustomMessages]'))
    $messages = $messages.Substring(0, $messages.IndexOf('[Code]'))
    $helper = $source.Substring($source.IndexOf('function RunHelper(Command:'))
    $helper = $helper.Substring(0, $helper.IndexOf('function InitializeSetup()'))
    $prepareStart = $source.IndexOf('function PrepareToInstall(')
    $prepareEnd = $source.IndexOf('function ExecuteRuntimeRemoval(')
    if ($prepareStart -lt 0 -or $prepareEnd -le $prepareStart) { throw 'Setup failure lifecycle functions not found.' }
    $prepare = $source.Substring($prepareStart, $prepareEnd - $prepareStart)
    # Catch the final native exception at the harness boundary. No real installation or registry changes occur.
    $harness = @'
[Setup]
AppName=WordLens Failure Tests
AppVersion=1.0.0
DefaultDirName={tmp}\WordLensUnused
PrivilegesRequired=lowest
Uninstallable=no
OutputDir={#Output}
OutputBaseFilename=failures
[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "zh"; MessagesFile: "{#ChineseMessages}"
[Files]
Source: "{#Output}\WordLens.Setup.exe"; Flags: dontcopy
'@ + "`n" + $messages + @'
[Code]
var Started, Committed, SetupMode: Boolean;
    HelperPath, HelperError: String;
procedure RecordEvent(Value: String);
begin
  SaveStringToFile(ExpandConstant('{#Output}\events.txt'), UTF8Encode(Value + #13#10), True);
end;
function TestMsgBox(Text: String; Typ: TMsgBoxType; Buttons: Integer): Integer;
begin
  RecordEvent('DIALOG:' + Text);
  Result := IDOK;
end;
function RunHelperQuiet(Command: String): Boolean;
begin
  RecordEvent('ACTION:' + Command);
  HelperError := '';
  Result := (Command <> ExpandConstant('{param:FAIL|none}')) and
    ((Command <> 'rollback') or (ExpandConstant('{param:ROLLBACKFAIL|0}') <> '1'));
  if not Result then HelperError := 'DETAIL:' + Command;
end;
procedure ConfigureInteractiveUninstallEntry();
begin
  if ExpandConstant('{param:FAIL|none}') = 'entry' then RaiseException('DETAIL:entry');
end;
{ Runtime installation is outside this harness; exercise the setup transaction only. }
function PrepareRuntime(): String;
begin
  Result := '';
end;
function PendingRuntimePath(): String;
begin
  Result := ExpandConstant('{tmp}\wordlens-test-pending-runtime.exe');
end;
'@ + "`n" + $helper + $prepare + @'
function InitializeSetup(): Boolean;
var NeedsRestart: Boolean; Failure: String;
begin
  SetupMode := True;
  try
    Failure := PrepareToInstall(NeedsRestart);
    if Failure <> '' then RecordEvent('ERROR:' + Failure)
    else begin
      CurStepChanged(ssPostInstall);
      CurStepChanged(ssDone);
    end;
  except
    RecordEvent('ERROR:' + GetExceptionMessage);
  end;
  DeinitializeSetup();
  DeinitializeSetup();
  Result := False;
end;
'@
    $harness = $harness.Replace('MsgBox(', 'TestMsgBox(').Replace('function TestTestMsgBox(', 'function TestMsgBox(')
    $iss = Join-Path $testDirectory 'failures.iss'
    Set-Content -LiteralPath $iss -Value $harness -Encoding utf8
    Set-Content -LiteralPath (Join-Path $testDirectory 'WordLens.Setup.exe') -Value 'unused helper marker'
    & $iscc /Qp "/DOutput=$testDirectory" "/DChineseMessages=$(Join-Path $repo 'installer/ChineseSimplified.isl')" $iss
    if ($LASTEXITCODE -ne 0) { throw 'Setup failure harness compilation failed.' }
    foreach ($language in @('en', 'zh')) {
        foreach ($failure in @('none', 'environment', 'config', 'begin', 'apply', 'entry', 'commit')) {
            foreach ($rollbackFailure in @(0, 1)) {
                $eventsPath = Join-Path $testDirectory 'events.txt'
                Remove-Item -LiteralPath $eventsPath -ErrorAction SilentlyContinue
                $process = Start-Process -FilePath (Join-Path $testDirectory 'failures.exe') -ArgumentList @('/VERYSILENT', '/SUPPRESSMSGBOXES', "/LANG=$language", "/FAIL=$failure", "/ROLLBACKFAIL=$rollbackFailure") -WindowStyle Hidden -PassThru
                try {
                    if (!$process.WaitForExit(20000)) { $process.Kill(); throw 'Setup failure harness timed out.' }
                    if ($process.ExitCode -ne 1) { throw "Unexpected harness exit code: $($process.ExitCode)" }
                } finally { $process.Dispose() }
                $events = Get-Content -LiteralPath $eventsPath -Raw
                $expectedErrors = if ($failure -eq 'none') { 0 } else { 1 }
                $expectedRollbacks = if ($failure -in @('apply', 'entry', 'commit')) { 1 } else { 0 }
                if ([regex]::Matches($events, '(?m)^ERROR:').Count -ne $expectedErrors -or $events.Contains('DIALOG:')) {
                    throw "Duplicate or missing error ($language/$failure/$rollbackFailure): $events"
                }
                if ([regex]::Matches($events, '(?m)^ACTION:rollback').Count -ne $expectedRollbacks) { throw "Unexpected rollback count: $events" }
                if ($expectedErrors -eq 1 -and !$events.Contains("DETAIL:$failure")) { throw "Original error lost: $events" }
                if ($expectedRollbacks -eq 1 -and $rollbackFailure -eq 1 -and !$events.Contains('DETAIL:rollback')) { throw "Rollback error lost: $events" }
                Write-Output "PASS single setup error and recovery ($language/$failure/rollback-failure=$rollbackFailure)"
            }
        }
    }
} finally {
    $resolved = [IO.Path]::GetFullPath($testDirectory)
    if (!$resolved.StartsWith([IO.Path]::GetFullPath($testRoot) + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Failure test directory escapes workspace test root.' }
    if (Test-Path -LiteralPath $resolved) { Remove-Item -LiteralPath $resolved -Recurse -Force }
}

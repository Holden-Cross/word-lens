; Runs shared production Pascal code with mocked OS operations. Never installs/uninstalls anything.
[Setup]
AppName=WordLens Runtime Removal Tests
AppVersion=1.0.0
DefaultDirName={tmp}\WordLensUnused
PrivilegesRequired=lowest
Uninstallable=no
OutputDir={#Output}
OutputBaseFilename=runtime-removal-tests
[CustomMessages]
RuntimeFailed=Runtime failed
RuntimeCacheFailed=Cache failed
Restart=Restart
Failed=Failed
[Code]
var Present, ValidPackage, LaunchOK, ThrowOnValidation, ThrowOnDetection, Removed: Boolean;
    ExitCode, Launches, Detections, Validations, Checks: Integer;
    Report, DownloadError: String;
    Downloads, Saves, Records: Integer;
    Consent, InstallSucceeds: Boolean;

function RuntimeDetected(): Boolean;
begin
  Detections := Detections + 1;
  if ThrowOnDetection then RaiseException('Simulated runtime detection failure');
  if InstallSucceeds and (Launches > 0) then begin Result := True; exit; end;
  Result := Present and ((Launches = 0) or (not Removed));
end;
function RuntimePackageValid(Path: String): Boolean;
begin
  Validations := Validations + 1;
  if ThrowOnValidation then RaiseException('Simulated unreadable package');
  Result := ValidPackage;
end;
function ExecuteRuntimeRemoval(Path: String; var Code: Integer): Boolean;
begin
  Launches := Launches + 1;
  Code := ExitCode;
  Result := LaunchOK;
end;
function ConfirmRuntimeDownload(): Boolean;
begin Result := Consent; end;
function DownloadRuntime(Path: String): String;
begin Downloads := Downloads + 1; Result := DownloadError; end;
function LaunchRuntime(Path: String; var Code: Integer): Boolean;
begin Launches := Launches + 1; Code := ExitCode; Result := LaunchOK; end;
function SavePendingRuntime(Path: String): Boolean;
begin Saves := Saves + 1; Result := ValidPackage; end;
function RunHelper(Command: String): Boolean;
begin
  Result := Command = 'runtime-installed';
  if Result then Records := Records + 1;
end;
function SetupFailure(): String;
begin Result := 'Helper failed'; end;
#include "../../installer/RuntimeInstall.iss"
#include ProductionInclude
#include WizardInclude

procedure Check(Value: Boolean; Name: String);
begin
  if not Value then RaiseException(Name);
  Checks := Checks + 1;
  Report := Report + 'PASS ' + Name + #13#10;
end;
procedure Reset();
begin
  Downloads := 0; Records := 0; Saves := 0; Consent := True; InstallSucceeds := False; DownloadError := '';
  Present := True; ValidPackage := True; LaunchOK := True;
  Removed := True; ThrowOnValidation := False; ThrowOnDetection := False;
  ExitCode := 0; Launches := 0; Detections := 0; Validations := 0;
end;
function InitializeSetup(): Boolean;
var RemovalResult: TRuntimeRemovalResult;
begin
  Result := False;
  try
    Reset();
    Check((PrepareRuntime() = '') and (Downloads = 0) and (Launches = 0) and (Records = 0), 'preinstalled or manually installed runtime works offline');
    Reset(); ThrowOnDetection := True;
    Check((PrepareRuntime() <> '') and (Downloads = 0), 'detection error stops before download');
    Reset(); Present := False; Consent := False;
    Check((PrepareRuntime() <> '') and (Downloads = 0), 'declining download stops setup');
    Reset(); Present := False; DownloadError := 'offline or verification failure';
    Check((PrepareRuntime() = DownloadError) and (Launches = 0), 'download failure stops before elevation');
    Reset(); Present := False; LaunchOK := False;
    Check((PrepareRuntime() <> '') and (Saves = 0) and (Records = 0), 'denied elevation leaves no ownership record');
    Reset(); Present := False;
    Check((PrepareRuntime() <> '') and (Saves = 0), 'installation requires a successful second detection');
    Reset(); Present := False; InstallSucceeds := True;
    Check((PrepareRuntime() = '') and (Downloads = 1) and (Saves = 1) and (Records = 1), 'successful installation saves package and ownership');
    Reset(); Present := False; ExitCode := 3010;
    Check((PrepareRuntime() = 'Restart') and (Saves = 1) and (Records = 1), 'reboot saves package and ownership before exiting');
    Present := True; Removed := False;
    Check((PrepareRuntime() = '') and (Downloads = 1) and (Records = 1), 'retry after restart reuses installation');
    Reset();
    Check(InteractiveUninstallRequested() = (ExpandConstant('{param:expectinteractive|false}') = 'true'),
      'interactive switch matches only the complete argument, case insensitively');
    Check(not UninstallMayProceed(True, False), 'interactive mode requires explicit confirmation');
    Check(UninstallMayProceed(True, True), 'confirmed interactive mode proceeds');
    Check(UninstallMayProceed(False, False), 'genuine silent mode needs no confirmation');
    Check(InteractiveUninstallCommand('"C:\Chinese path\unins000.exe" /LOG="C:\log path\uninstall.txt"') =
      '"C:\Chinese path\unins000.exe" /LOG="C:\log path\uninstall.txt" /SILENT /WORDLENSINTERACTIVE /NORESTART',
      'interactive command preserves path and explicit log');
    Check(RuntimeRemovalEligible('true', False), 'recorded installation offers removal');
    Check(RuntimeRemovalEligible('TRUE', False), 'record parsing is case insensitive');
    Check(not RuntimeRemovalEligible('false', False), 'pre-existing runtime keeps original flow');
    Check(not RuntimeRemovalEligible('', False), 'missing configuration keeps original flow');
    Check(not RuntimeRemovalEligible('invalid', False), 'invalid record keeps original flow');
    Check(not RuntimeRemovalEligible('true', True), 'silent uninstall preserves runtime');
    Reset();
    RemovalResult := RemoveSelectedRuntime(False, 'unused');
    Check((RemovalResult = rrSkipped) and (Detections = 0) and (Validations = 0) and (Launches = 0),
      'unchecked option never accesses or launches runtime');
    Reset(); Present := False;
    RemovalResult := RemoveSelectedRuntime(True, 'unused');
    Check((RemovalResult = rrSkipped) and (Validations = 0) and (Launches = 0), 'absent runtime skips removal');
    Reset(); ThrowOnDetection := True;
    RemovalResult := RemoveSelectedRuntime(True, 'unused');
    Check((RemovalResult = rrFailed) and (Launches = 0), 'detection failure is reported instead of treated as absent');
    Reset(); ValidPackage := False;
    RemovalResult := RemoveSelectedRuntime(True, 'unused');
    Check((RemovalResult = rrFailed) and (Launches = 0), 'missing or modified package never executes');
    Reset(); ThrowOnValidation := True;
    RemovalResult := RemoveSelectedRuntime(True, 'unused');
    Check((RemovalResult = rrFailed) and (Launches = 0), 'validation exception does not abort WordLens uninstall');
    Reset(); LaunchOK := False; ExitCode := 1223;
    Check(RemoveSelectedRuntime(True, 'unused') = rrFailed, 'cancelled administrator approval is nonfatal');
    Reset(); ExitCode := 1603;
    Check(RemoveSelectedRuntime(True, 'unused') = rrFailed, 'official uninstaller failure is nonfatal');
    Reset(); ExitCode := 3010;
    Check(RemoveSelectedRuntime(True, 'unused') = rrRestartRequired, '3010 requests manual restart');
    Reset(); ExitCode := 1641;
    Check(RemoveSelectedRuntime(True, 'unused') = rrRestartRequired, '1641 records restart requirement');
    Reset();
    RemovalResult := RemoveSelectedRuntime(True, 'unused');
    Check((RemovalResult = rrRemoved) and (Launches = 1) and (Detections = 2), 'success verifies runtime disappeared');
    Reset(); Removed := False;
    Check(RemoveSelectedRuntime(True, 'unused') = rrFailed, 'zero exit code with runtime still present reports failure');
    Report := Report + IntToStr(Checks) + ' runtime checks passed.' + #13#10;
  except
    Report := Report + 'FAIL ' + GetExceptionMessage + #13#10;
  end;
  SaveStringToFile(ExpandConstant('{#Output}\results.txt'), Report, False);
end;

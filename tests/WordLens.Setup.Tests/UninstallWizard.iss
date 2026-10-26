; Installs only a disposable marker. All WordLens/VSTO helper operations are mocked.
[Setup]
AppId=WordLens-Wizard-Tests-{#TestId}
AppName=WordLens Wizard Tests
AppVersion=1.0.0
DefaultDirName={#Output}\app
UsePreviousAppDir=no
PrivilegesRequired=lowest
#ifndef TestRegistry
CreateUninstallRegKey=no
#endif
UninstallLogging=yes
OutputDir={#Output}
OutputBaseFilename=wizard-tests
WizardStyle=modern
DisableWelcomePage=yes
DisableDirPage=yes
DisableProgramGroupPage=yes
[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "zh"; MessagesFile: "{#ChineseMessages}"
[Files]
Source: "{#Output}\marker.txt"; DestDir: "{app}"
Source: "{#Helper}"; DestDir: "{app}"; DestName: "WordLens.Setup.exe"
#include MessagesInclude
[Code]
var HelperPath: String;
    RemoveRuntimeSelected, InteractiveUninstall, UninstallConfirmed, RuntimeRemoved: Boolean;
    RemoveUserDataSelected, UserDataRemoved: Boolean;
function SetupProcessId(): LongWord;
  external 'GetCurrentProcessId@kernel32.dll stdcall';
function TestArgument(Value: String): Boolean;
var I: Integer;
begin
  Result := False;
  for I := 1 to ParamCount do
    if CompareText(ParamStr(I), Value) = 0 then Result := True;
end;
{ Used only by the generated headless test include. Production still calls ShowModal. }
function TestConfirm(Form: TUninstallProgressForm): Integer;
var I: Integer; Choice: TNewCheckBox; FoundData, FoundRuntime: Boolean;
begin
  FoundData := False;
  FoundRuntime := False;
  for I := 0 to Form.InstallingPage.ControlCount - 1 do
    if Form.InstallingPage.Controls[I] is TNewCheckBox then begin
      Choice := TNewCheckBox(Form.InstallingPage.Controls[I]);
      if Choice.Caption = CustomMessage('RemoveUserData') then begin
        if not Choice.Checked or not Choice.Visible then RaiseException('Data option must be visible and checked by default.');
        FoundData := True;
        Choice.Checked := not TestArgument('/KEEPDATA');
      end;
      if Choice.Caption = CustomMessage('RemoveRuntime') then begin
        if (Choice.Visible <> (not TestArgument('/NORUNTIME'))) or
          (Choice.Checked <> Choice.Visible) then RaiseException('Unexpected runtime option defaults.');
        FoundRuntime := True;
        Choice.Checked := not TestArgument('/KEEPRUNTIME');
      end;
    end;
  if not FoundData or not FoundRuntime then RaiseException('Missing uninstall options.');
  SaveStringToFile(ExpandConstant('{#Output}\checks.txt'), 'defaults-checked' + #13#10, True);
  Result := mrOk;
  if TestArgument('/CANCEL') then Result := mrCancel;
end;
function TestMsgBox(Text: String; Typ: TMsgBoxType; Buttons: Integer): Integer;
begin
  SaveStringToFile(ExpandConstant('{#Output}\messages.txt'), UTF8Encode(Text + #13#10), True);
  Result := IDOK;
end;
function RunHelper(Command: String): Boolean;
begin
  SaveStringToFile(ExpandConstant('{#Output}\actions.txt'), Command + #13#10, True);
  Result := True;
  if (Command = 'cleanup-user-data') and TestArgument('/FAILCLEANUP') then Result := False;
  if (Command = 'cleanup-user-data') and TestArgument('/THROWCLEANUP') then RaiseException('Simulated cleanup exception.');
end;
function RuntimeDetected(): Boolean;
begin
  Result := not RuntimeRemoved;
end;
function RuntimePackageValid(Path: String): Boolean;
begin
  Result := True;
end;
function ExecuteRuntimeRemoval(Path: String; var Code: Integer): Boolean;
begin
  SaveStringToFile(ExpandConstant('{#Output}\actions.txt'), 'runtime-removed' + #13#10, True);
  RuntimeRemoved := True;
  Code := 0;
  Result := True;
end;
#include RuntimeInclude
#include WizardInclude
#include EntryInclude
procedure CurStepChanged(CurStep: TSetupStep);
begin
#ifdef TestRegistry
  if CurStep = ssPostInstall then ConfigureInteractiveUninstallEntry();
#endif
end;
#include EventsInclude
procedure DeinitializeUninstall();
begin
  if UninstallSilent then
    SaveStringToFile(ExpandConstant('{#Output}\finished.txt'), 'finished', False);
end;

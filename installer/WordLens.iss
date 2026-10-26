#if VER != EncodeVer(7, 1, 0)
#error Use Inno Setup 7.1.0
#endif
#ifndef Payload
#error Payload is required
#endif
[Setup]
AppId={{75BA35D5-AD98-4FBF-B584-0543D50B8A73}
AppName=WordLens
AppVersion={#AppVersion}
AppPublisher=WordLens
AppPublisherURL=https://github.com/Holden-Cross/word-lens
DefaultDirName={localappdata}\Programs\WordLens
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64os
ArchitecturesInstallIn64BitMode=x64os
MinVersion=10.0.22000
OutputDir={#Output}
OutputBaseFilename=WordLens-{#AppVersion}-win-x64-setup
SetupIconFile=wordlens.ico
Compression=lzma2
SolidCompression=yes
SetupLogging=yes
UninstallDisplayName=WordLens
UninstallDisplayIcon={app}\wordlens.ico
UninstallLogging=yes
CloseApplications=no
RestartApplications=no
WizardStyle=modern
[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "zh"; MessagesFile: "{#ChineseMessages}"
[Files]
Source: "wordlens.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Payload}\*"; DestDir: "{app}"; Excludes: "*.pdb,*.mdb,*.dbg"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#Helper}"; Flags: dontcopy
Source: "{#Runtime}"; Flags: dontcopy
Source: "{#Runtime}"; DestDir: "{app}\Prerequisites"; Flags: ignoreversion
[CustomMessages]
en.Trust=WordLens will trust its signed VSTO deployment manifest for this Windows account only. WordLens uses a self-signed certificate.
zh.Trust=WordLens 将仅为当前 Windows 账户信任其签名的 VSTO 部署清单。WordLens 使用自签名证书。
en.Runtime=Microsoft VSTO Runtime is missing. Its bundled official installer requires administrator approval. WordLens itself will remain installed for your current account.
zh.Runtime=缺少 Microsoft VSTO Runtime。随包携带的官方安装程序需要管理员批准。WordLens 本身仍仅为当前账户安装。
en.RuntimeFailed=The runtime installation was cancelled or failed. Resolve the runtime installation and retry.
zh.RuntimeFailed=运行库安装已取消或失败。请解决运行库安装问题后重试。
en.Restart=Restart Windows to finish installing the runtime, then run this installer again.
zh.Restart=请重启 Windows 完成运行库安装，然后重新运行本安装程序。
en.Failed=WordLens setup could not complete:
zh.Failed=WordLens 安装未能完成：
en.RollbackFailed=Automatic recovery failed. Keep the SetupTransaction folder and installation log for recovery.
zh.RollbackFailed=自动恢复失败。请保留 SetupTransaction 文件夹和安装日志以便恢复。
en.Elevated=Run this installer normally from your own Windows account, without "Run as administrator".
zh.Elevated=请在自己的 Windows 账户中正常运行安装程序，不要选择“以管理员身份运行”。
en.ConfirmUninstallTitle=Confirm WordLens removal
zh.ConfirmUninstallTitle=确认卸载 WordLens
en.ConfirmUninstallDescription=Review the options below, then click Uninstall to continue.
zh.ConfirmUninstallDescription=请确认以下选项，然后点击“卸载”继续。
en.ConfirmUninstallBody=WordLens will be removed from this computer. Choose whether to remove your user data below.
zh.ConfirmUninstallBody=将从此计算机中移除 WordLens。请在下方选择是否清理用户数据。
en.UninstallComplete=WordLens uninstallation has finished. Your settings and user data have been kept.
zh.UninstallComplete=WordLens 卸载已完成。您的设置和用户数据已保留。
en.UninstallRelaunchFailed=Could not start WordLens uninstallation. Retry or uninstall from Control Panel.
zh.UninstallRelaunchFailed=无法启动 WordLens 卸载程序。请重试或通过控制面板卸载。
en.RemoveUserData=Clean up user data
zh.RemoveUserData=清理用户数据
en.RemoveUserDataNotice=Deletes this account's %LOCALAPPDATA%\WordLens folder: settings, logs, export recovery backups and setup remnants. Original Word documents and exported files are kept. Clear this option to keep user data.
zh.RemoveUserDataNotice=删除当前账户的 %LOCALAPPDATA%\WordLens 文件夹：配置、日志、导出恢复备份及安装残留。保留原始 Word 文档和已导出的文件。取消勾选可保留用户数据。
en.RemoveUserDataFailed=WordLens will continue to uninstall, but user data could not be completely removed. See the uninstall log for details. You can manually clean up %LOCALAPPDATA%\WordLens later.
zh.RemoveUserDataFailed=WordLens 将继续卸载，但未能完整清理用户数据。详情见卸载日志。您可以稍后手动清理 %LOCALAPPDATA%\WordLens。
en.UninstallCompleteDataRemoved=WordLens uninstallation has finished. Your user data has been removed.
zh.UninstallCompleteDataRemoved=WordLens 卸载已完成。用户数据已清理。
en.UninstallCompleteDataFailed=WordLens uninstallation has finished. User data could not be completely removed. See the uninstall log for details.
zh.UninstallCompleteDataFailed=WordLens 卸载已完成，但用户数据未能完整清理。详情见卸载日志。
en.RemoveRuntime=Uninstall VSTO Runtime
zh.RemoveRuntime=卸载 VSTO Runtime
en.RemoveRuntimeNotice=VSTO Runtime was installed by WordLens. Removing it requires administrator approval and may affect other Office add-ins.
zh.RemoveRuntimeNotice=VSTO Runtime 曾由 WordLens 安装。卸载需要管理员权限，可能影响其他 Office 加载项。
en.ContinueUninstall=Uninstall
zh.ContinueUninstall=卸载
en.CancelUninstall=Cancel
zh.CancelUninstall=取消
en.RemoveRuntimeFailed=WordLens will continue to uninstall, but VSTO Runtime could not be removed. Administrator approval may have been cancelled, or its uninstaller may be missing, modified, or have failed. You can remove it later from Windows Settings. See the uninstall log for details.
zh.RemoveRuntimeFailed=WordLens 将继续卸载，但未能移除 VSTO Runtime。可能取消了管理员授权，或运行库卸载程序缺失、被修改或执行失败。您可以稍后通过 Windows 设置卸载运行库。详情见卸载日志。
en.RemoveRuntimeRestart=Restart Windows to finish removing VSTO Runtime. WordLens will finish uninstalling without restarting automatically.
zh.RemoveRuntimeRestart=需要重启 Windows 才能完成 VSTO Runtime 的卸载。WordLens 将继续卸载，不会自动重启。
[Code]
var Started, Committed, SetupMode: Boolean;
    HelperPath, HelperError: String;
    RemoveRuntimeSelected, InteractiveUninstall, UninstallConfirmed: Boolean;
    RemoveUserDataSelected, UserDataRemoved: Boolean;
#include "UninstallWizard.iss"
procedure ConfigureInteractiveUninstallEntry();
var Key, Command: String;
begin
  Key := 'Software\Microsoft\Windows\CurrentVersion\Uninstall\' +
    ExpandConstant('{#SetupSetting("AppId")}_is1');
  if not RegQueryStringValue(HKCU, Key, 'UninstallString', Command) then
    RaiseException('Could not read the WordLens uninstall command.');
  if not RegWriteStringValue(HKCU, Key, 'UninstallString',
    InteractiveUninstallCommand(Command)) then
    RaiseException('Could not configure the WordLens uninstall command.');
end;
function SetupProcessId(): LongWord;
  external 'GetCurrentProcessId@kernel32.dll stdcall';
procedure WatchSetupLog();
var I, Code: Integer; LogPath: String;
begin
  { An explicit /LOG filename belongs to the caller. /LOG alone uses the default name. }
  for I := 1 to ParamCount do
    if Pos('/LOG=', Uppercase(ParamStr(I))) = 1 then exit;
  LogPath := ExpandConstant('{log}');
  if LogPath = '' then exit;
  try
    ExtractTemporaryFile('WordLens.Setup.exe');
    HelperPath := ExpandConstant('{tmp}\WordLens.Setup.exe');
    if not Exec(HelperPath, 'watch-log ' + IntToStr(SetupProcessId()) + ' "' + LogPath + '"',
      '', SW_HIDE, ewWaitUntilTerminated, Code) then
      Log('WordLens log finalizer could not start.')
    else if Code <> 0 then Log('WordLens log finalizer could not start.');
  except
    Log('WordLens log finalizer could not start: ' + GetExceptionMessage);
  end;
end;
function RunHelperQuiet(Command: String): Boolean;
var Code: Integer; ErrorFile: String; Details, Trace: AnsiString;
begin
  ErrorFile := ExpandConstant('{tmp}\wordlens-error.txt');
  DeleteFile(ErrorFile);
  DeleteFile(ErrorFile + '.trace');
  HelperError := '';
  Code := -1;
  Result := Exec(HelperPath, Command + ' "' + ErrorFile + '" ' + ActiveLanguage,
    '', SW_HIDE, ewWaitUntilTerminated, Code) and (Code = 0);
  Trace := '';
  if LoadStringFromFile(ErrorFile + '.trace', Trace) then Log(Command + ': ' + UTF8Decode(Trace));
  if not Result then begin
    Details := ''; LoadStringFromFile(ErrorFile, Details);
    HelperError := UTF8Decode(Details);
    if HelperError = '' then HelperError := Command + ' (code ' + IntToStr(Code) + ')';
    Log(Command + ': ' + HelperError);
  end;
end;
function RunHelper(Command: String): Boolean;
begin
  Result := RunHelperQuiet(Command);
  if not Result and not SetupMode then begin
    if (Command <> 'runtime') and (Command <> 'cleanup-user-data') then
      MsgBox(CustomMessage('Failed') + #13#10 + HelperError, mbError, MB_OK);
  end;
end;
function SetupFailure(): String;
begin
  Result := CustomMessage('Failed') + #13#10 + HelperError;
end;
function RecoverSetupFailure(Details: String): String;
begin
  Result := Details;
  if Started and not Committed then begin
    { Clear before recovery so DeinitializeSetup never repeats a failed rollback. }
    Started := False;
    try
      if not RunHelperQuiet('rollback') then
        Result := Result + #13#10 + CustomMessage('RollbackFailed') + #13#10 + HelperError;
    except
      Result := Result + #13#10 + CustomMessage('RollbackFailed') + #13#10 + GetExceptionMessage;
    end;
  end;
end;
function InitializeSetup(): Boolean;
begin
  SetupMode := True;
  WatchSetupLog();
  Result := not IsAdmin;
  if not Result then MsgBox(CustomMessage('Elevated'), mbError, MB_OK);
end;
procedure InitializeWizard();
begin
  WizardForm.DirEdit.Text := ExpandConstant('{localappdata}\Programs\WordLens');
  WizardForm.WelcomeLabel2.Caption := WizardForm.WelcomeLabel2.Caption + #13#10#13#10 + CustomMessage('Trust');
end;
function PrepareToInstall(var NeedsRestart: Boolean): String;
var Code: Integer;
begin
  Result := '';
  ExtractTemporaryFile('WordLens.Setup.exe');
  HelperPath := ExpandConstant('{tmp}\WordLens.Setup.exe');
  if not RunHelper('environment') then begin Result := SetupFailure(); exit; end;
  if not RunHelper('config') then begin Result := SetupFailure(); exit; end;
  if not RunHelper('runtime') then begin
    if MsgBox(CustomMessage('Runtime'), mbInformation, MB_OKCANCEL) <> IDOK then begin
      Result := CustomMessage('RuntimeFailed'); exit;
    end;
    ExtractTemporaryFile('vstor_redist.exe');
    if not ShellExec('runas', ExpandConstant('{tmp}\vstor_redist.exe'), '/passive /norestart',
      '', SW_SHOW, ewWaitUntilTerminated, Code) then begin Result := CustomMessage('RuntimeFailed'); exit; end;
    if (Code = 3010) or (Code = 1641) then begin
      if not RunHelper('runtime-installed') then begin Result := SetupFailure(); exit; end;
      Result := CustomMessage('Restart'); exit;
    end;
    if (Code <> 0) or (not RunHelper('runtime')) then begin Result := CustomMessage('RuntimeFailed'); exit; end;
    if not RunHelper('runtime-installed') then begin Result := SetupFailure(); exit; end;
  end;
  if not RunHelper('begin') then begin Result := SetupFailure(); exit; end;
  Started := True;
end;
procedure CurStepChanged(CurStep: TSetupStep);
var Failure: String;
begin
  Failure := '';
  try
    if CurStep = ssPostInstall then begin
      if not RunHelper('apply') then RaiseException(SetupFailure());
      ConfigureInteractiveUninstallEntry();
    end;
    if CurStep = ssDone then begin
      if not RunHelper('commit') then RaiseException(SetupFailure());
      Committed := True;
    end;
  except
    Failure := RecoverSetupFailure(GetExceptionMessage);
  end;
  if Failure <> '' then RaiseException(Failure);
end;
procedure DeinitializeSetup();
var Failure: String;
begin
  if Started and not Committed then begin
    Failure := RecoverSetupFailure('');
    if Failure <> '' then MsgBox(Failure, mbError, MB_OK);
  end;
end;
function RuntimeDetected(): Boolean;
var Code: Integer;
begin
  Code := -1;
  if not Exec(HelperPath, 'runtime', '', SW_HIDE, ewWaitUntilTerminated, Code) then
    RaiseException('VSTO Runtime detection could not start: ' + IntToStr(Code));
  if (Code <> 0) and (Code <> 10) then
    RaiseException('VSTO Runtime detection failed: ' + IntToStr(Code));
  Result := Code = 0;
end;
function RuntimePackageValid(Path: String): Boolean;
begin
  Result := FileExists(Path);
  if Result then Result := CompareText(GetSHA256OfFile(Path), '{#RuntimeSha256}') = 0;
end;
function ExecuteRuntimeRemoval(Path: String; var Code: Integer): Boolean;
begin
  Result := ShellExec('runas', Path, '/uninstall /passive /norestart',
    '', SW_SHOW, ewWaitUntilTerminated, Code);
end;
#include "RuntimeUninstall.iss"
function InitializeUninstall(): Boolean;
var I, Code: Integer; Arguments, ArgumentsFile: String;
begin
  HelperPath := ExpandConstant('{app}\WordLens.Setup.exe');
  if not UninstallSilent then begin
    { The current process owns the uninstall DAT. A hidden waiter restarts only after it exits. }
    Result := False;
    Arguments := '';
    for I := 1 to ParamCount do begin
      if I > 1 then Arguments := Arguments + #0;
      Arguments := Arguments + ParamStr(I);
    end;
    ArgumentsFile := ExpandConstant('{tmp}\wordlens-uninstall-arguments.txt');
    if not SaveStringToFile(ArgumentsFile, UTF8Encode(Arguments), False) then
      RaiseException(CustomMessage('UninstallRelaunchFailed'));
    Code := -1;
    if not Exec(HelperPath, 'relaunch-uninstall ' + IntToStr(SetupProcessId()) +
      ' "' + ExpandConstant('{uninstallexe}') + '" "' + ArgumentsFile + '" ' + ActiveLanguage,
      '', SW_HIDE, ewWaitUntilTerminated, Code) or (Code <> 0) then
      RaiseException(CustomMessage('UninstallRelaunchFailed'));
    exit;
  end;
  InteractiveUninstall := (not UninstallSilent) or InteractiveUninstallRequested();
  UninstallConfirmed := False;
  RemoveRuntimeSelected := False;
  RemoveUserDataSelected := False;
  UserDataRemoved := False;
  Result := RunHelper('closed');
end;
procedure InitializeUninstallProgressForm();
begin
  if InteractiveUninstall then
    UninstallConfirmed := ConfirmWordLensUninstall(
      RuntimeRemovalEligible(GetIniString('Installation', 'vsto_runtime_installed_by_wordlens',
        '', ExpandConstant('{localappdata}\WordLens\config.ini')), False), RemoveRuntimeSelected, RemoveUserDataSelected);
end;
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var RemovalResult: TRuntimeRemovalResult;
begin
  if CurUninstallStep = usUninstall then begin
    if not UninstallMayProceed(InteractiveUninstall, UninstallConfirmed) then Abort;
    { The helper uses the VSTO API: remove trust before removing the runtime. }
    if not RunHelper('uninstall') then RaiseException(CustomMessage('Failed'));
    RemovalResult := RemoveSelectedRuntime(RemoveRuntimeSelected,
      ExpandConstant('{app}\Prerequisites\vstor_redist.exe'));
    if RemovalResult = rrFailed then
      MsgBox(CustomMessage('RemoveRuntimeFailed'), mbError, MB_OK)
    else if RemovalResult = rrRestartRequired then
      MsgBox(CustomMessage('RemoveRuntimeRestart'), mbInformation, MB_OK);
    if RemoveUserDataSelected then begin
      try
        UserDataRemoved := RunHelper('cleanup-user-data');
      except
        UserDataRemoved := False;
        Log('User data cleanup failed: ' + GetExceptionMessage);
      end;
      if not UserDataRemoved then
        MsgBox(CustomMessage('RemoveUserDataFailed'), mbError, MB_OK);
    end;
  end;
  if (CurUninstallStep = usDone) and InteractiveUninstall then begin
    if not RemoveUserDataSelected then
      MsgBox(CustomMessage('UninstallComplete'), mbInformation, MB_OK)
    else if UserDataRemoved then
      MsgBox(CustomMessage('UninstallCompleteDataRemoved'), mbInformation, MB_OK)
    else
      MsgBox(CustomMessage('UninstallCompleteDataFailed'), mbInformation, MB_OK);
  end;
end;

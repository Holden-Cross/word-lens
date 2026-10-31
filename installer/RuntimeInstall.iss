function PrepareRuntime(): String;
var Code: Integer; Path: String; Reboot: Boolean;
begin
  Result := '';
  try
    if not RuntimeDetected() then begin
      if not ConfirmRuntimeDownload() then begin
        Result := CustomMessage('RuntimeFailed'); exit;
      end;
      Path := ExpandConstant('{tmp}\vstor_redist.exe');
      Result := DownloadRuntime(Path);
      if Result <> '' then exit;
      if not LaunchRuntime(Path, Code) then begin
        Result := CustomMessage('RuntimeFailed') + ' (' + IntToStr(Code) + ')'; exit;
      end;
      Reboot := (Code = 3010) or (Code = 1641);
      if not Reboot then begin
        if Code <> 0 then begin Result := CustomMessage('RuntimeFailed') + ' (' + IntToStr(Code) + ')'; exit; end;
        if not RuntimeDetected() then begin Result := CustomMessage('RuntimeFailed'); exit; end;
      end;
      if not SavePendingRuntime(Path) then begin
        Result := CustomMessage('RuntimeCacheFailed'); exit;
      end;
      if not RunHelper('runtime-installed') then begin Result := SetupFailure(); exit; end;
      if Reboot then begin Result := CustomMessage('Restart'); exit; end;
    end;
  except
    Result := CustomMessage('Failed') + #13#10 + GetExceptionMessage; exit;
  end;
end;

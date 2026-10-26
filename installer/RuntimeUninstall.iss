{ Shared with the isolated Inno test harness; OS operations are supplied by the caller. }
type TRuntimeRemovalResult = (rrSkipped, rrRemoved, rrRestartRequired, rrFailed);

function RuntimeRemovalEligible(RecordedValue: String; Silent: Boolean): Boolean;
begin
  Result := (CompareText(RecordedValue, 'true') = 0) and (not Silent);
end;

function InteractiveUninstallRequested(): Boolean;
var I: Integer;
begin
  Result := False;
  for I := 1 to ParamCount do
    if CompareText(ParamStr(I), '/WORDLENSINTERACTIVE') = 0 then Result := True;
end;

function UninstallMayProceed(Interactive, Confirmed: Boolean): Boolean;
begin
  Result := (not Interactive) or Confirmed;
end;

function RemoveSelectedRuntime(Selected: Boolean; PackagePath: String): TRuntimeRemovalResult;
var Code: Integer;
begin
  Result := rrSkipped;
  if not Selected then exit;
  try
    if not RuntimeDetected() then begin
      Log('VSTO Runtime not detected; skipping removal.');
      exit;
    end;
    Result := rrFailed;
    if not RuntimePackageValid(PackagePath) then begin
      Log('VSTO Runtime removal skipped: missing package or SHA-256 mismatch.');
      exit;
    end;
    Code := -1;
    if not ExecuteRuntimeRemoval(PackagePath, Code) then begin
      Log('VSTO Runtime removal could not start. Error: ' + IntToStr(Code));
      exit;
    end;
    Log('VSTO Runtime uninstaller exit code: ' + IntToStr(Code));
    if (Code = 3010) or (Code = 1641) then Result := rrRestartRequired
    else if Code = 0 then begin
      { Do not report success when the official installer left the runtime present. }
      if not RuntimeDetected() then Result := rrRemoved;
    end;
  except
    Result := rrFailed;
    Log('VSTO Runtime removal failed: ' + GetExceptionMessage);
  end;
end;

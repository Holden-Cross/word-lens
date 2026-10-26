{ Shared by production and the isolated UI harness. No OS cleanup occurs here. }
function UninstallGetSystemMenu(Wnd: HWND; Revert: Boolean): THandle;
  external 'GetSystemMenu@user32.dll stdcall';
function UninstallEnableMenuItem(Menu: THandle; Item, Flags: LongWord): LongWord;
  external 'EnableMenuItem@user32.dll stdcall';
function UninstallGetClassLong(Wnd: HWND; Index: Integer): LongWord;
  external 'GetClassLongW@user32.dll stdcall';
function UninstallSetClassLong(Wnd: HWND; Index: Integer; Value: LongWord): LongWord;
  external 'SetClassLongW@user32.dll stdcall';

function InteractiveUninstallCommand(Command: String): String;
begin
  Result := Command + ' /SILENT /WORDLENSINTERACTIVE /NORESTART';
end;

function ConfirmWordLensUninstall(OfferRuntime: Boolean; var Selected, RemoveData: Boolean): Boolean;
var Form: TUninstallProgressForm; Body, Notice, DataNotice: TNewStaticText;
    Choice, DataChoice: TNewCheckBox; UninstallButton: TNewButton;
    OldName, OldDescription: String;
    SystemMenu: THandle; OldCloseState, OldClassStyle: LongWord;
begin
  Result := False;
  Selected := False;
  RemoveData := False;
  Form := UninstallProgressForm;
  OldName := Form.PageNameLabel.Caption;
  OldDescription := Form.PageDescriptionLabel.Caption;
  Body := TNewStaticText.Create(Form);
  Notice := TNewStaticText.Create(Form);
  Choice := TNewCheckBox.Create(Form);
  DataChoice := TNewCheckBox.Create(Form);
  DataNotice := TNewStaticText.Create(Form);
  UninstallButton := TNewButton.Create(Form);
  { Inno disables Close on its progress form. Enable it only while confirming. }
  OldClassStyle := UninstallGetClassLong(Form.Handle, -26);
  UninstallSetClassLong(Form.Handle, -26, OldClassStyle and not $200);
  SystemMenu := UninstallGetSystemMenu(Form.Handle, False);
  OldCloseState := UninstallEnableMenuItem(SystemMenu, $F060, 0);
  try
    Form.PageNameLabel.Caption := CustomMessage('ConfirmUninstallTitle');
    Form.PageDescriptionLabel.Caption := CustomMessage('ConfirmUninstallDescription');
    Form.StatusLabel.Visible := False;
    Form.ProgressBar.Visible := False;
    Body.Parent := Form.InstallingPage;
    Body.SetBounds(Form.StatusLabel.Left, Form.StatusLabel.Top,
      Form.StatusLabel.Width, ScaleY(48));
    Body.AutoSize := False;
    Body.WordWrap := True;
    Body.Caption := CustomMessage('ConfirmUninstallBody');
    Body.AdjustHeight;
    DataChoice.Parent := Form.InstallingPage;
    DataChoice.SetBounds(Body.Left, Body.Top + Body.Height + ScaleY(16),
      Body.Width, ScaleY(24));
    DataChoice.Caption := CustomMessage('RemoveUserData');
    DataChoice.Checked := True;
    DataNotice.Parent := Form.InstallingPage;
    DataNotice.SetBounds(Body.Left, DataChoice.Top + DataChoice.Height + ScaleY(4),
      Body.Width, ScaleY(72));
    DataNotice.AutoSize := False;
    DataNotice.WordWrap := True;
    DataNotice.Caption := CustomMessage('RemoveUserDataNotice');
    DataNotice.AdjustHeight;
    Choice.Parent := Form.InstallingPage;
    Choice.SetBounds(Body.Left, DataNotice.Top + DataNotice.Height + ScaleY(16),
      Body.Width, ScaleY(24));
    Choice.Caption := CustomMessage('RemoveRuntime');
    Choice.Checked := OfferRuntime;
    Choice.Visible := OfferRuntime;
    Notice.Parent := Form.InstallingPage;
    Notice.SetBounds(Body.Left, Choice.Top + Choice.Height + ScaleY(8),
      Body.Width, ScaleY(72));
    Notice.AutoSize := False;
    Notice.WordWrap := True;
    Notice.Caption := CustomMessage('RemoveRuntimeNotice');
    Notice.AdjustHeight;
    Notice.Visible := OfferRuntime;
    UninstallButton.Parent := Form;
    UninstallButton.SetBounds(Form.CancelButton.Left - Form.CancelButton.Width - ScaleX(12),
      Form.CancelButton.Top, Form.CancelButton.Width, Form.CancelButton.Height);
    UninstallButton.Anchors := [akRight, akBottom];
    UninstallButton.Caption := CustomMessage('ContinueUninstall');
    UninstallButton.ModalResult := mrOk;
    UninstallButton.Default := True;
    Form.CancelButton.Enabled := True;
    Form.CancelButton.ModalResult := mrCancel;
    Form.ActiveControl := UninstallButton;
    Result := Form.ShowModal = mrOk;
    if Result then begin
      Selected := OfferRuntime and Choice.Checked;
      RemoveData := DataChoice.Checked;
    end;
  finally
    Form.Hide;
    UninstallEnableMenuItem(SystemMenu, $F060, OldCloseState);
    UninstallSetClassLong(Form.Handle, -26, OldClassStyle);
    UninstallButton.Free;
    Choice.Free;
    DataChoice.Free;
    DataNotice.Free;
    Notice.Free;
    Body.Free;
    Form.CancelButton.Enabled := False;
    Form.CancelButton.ModalResult := mrNone;
    Form.PageNameLabel.Caption := OldName;
    Form.PageDescriptionLabel.Caption := OldDescription;
    Form.StatusLabel.Visible := True;
    Form.ProgressBar.Visible := True;
  end;
end;

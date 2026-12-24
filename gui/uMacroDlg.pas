{ Macros: the window that lists a workbook's macros and shows their source, and what a running macro shows - its
  message boxes, its questions and a Stop button. }
unit uMacroDlg;

{$mode objfpc}{$H+}

interface

uses Classes, SysUtils, Math, Graphics, Controls, Forms, StdCtrls, ExtCtrls, LCLType,
  uTheme, uFlat, uWorkbook, uCalc, uSheet, uUndo, uVbaValue, uVbaProj, uVbaRun, uVbaExcel;

type
  { the workbook as the macro sees it, with the program's windows for MsgBox and InputBox }
  TGuiMacroHost = class(TExcelHost)
  public
    { where the changes to the list of sheets are kept for Undo, and what the run is called there }
    Undo: TUndoStack;
    What: string;
    procedure SheetAdded(sh: TSheet); override;
    procedure RemoveSheet(sh: TSheet); override;
    procedure MoveSheet(from, to_: Integer); override;
    procedure RenameSheet(sh: TSheet; const name: string); override;
  private
    FOwner: TCustomForm;
    FBox: TForm;
    FStarted: QWord;
    FStop: Boolean;
    procedure StopClicked(Sender: TObject);
    procedure BoxClose(Sender: TObject; var CloseAction: TCloseAction);
  public
    Quiet: Boolean;              { the selftest: no windows, the first answer }
    OnShowSheet: TNotifyEvent;   { bring the sheet on screen up to date before a question is asked about it }
    { works out the formulas and redraws the sheet }
    procedure ShowSheet;
    constructor CreateGui(owner: TCustomForm; book_: TWorkbook; calc_: TCalc; active_: TSheet);
    destructor Destroy; override;
    function MessageBox(const text, title: string; buttons: Integer): Integer; override;
    function InputBox(const prompt, title, default_: string; out value: string): Boolean; override;
    function KeepRunning: Boolean; override;
    { the Stop window goes when the macro has ended }
    procedure Done;
  end;

{ the macro chosen to be run, or -1 }
function MacroDialog(Owner: TComponent; const macros: array of TVbaProcInfo; const modules: TVbaModules): Integer;
{ what a macro says, or what went wrong; labels are the buttons, the result the one pressed (-1 closed) }
function MessageForm(Owner: TComponent; const title, text: string; const labels: array of string): Integer;
{ a password typed; twice: and typed again, which must be the same (both empty is allowed then, to take one off) }
function AskPassword(Owner: TComponent; const title, text: string; twice: Boolean; var password: string): Boolean;

implementation

type
  TMacroForm = class(TForm)
  public
    List: TFlatListView;
    Code: TMemo;
    Macros: array of TVbaProcInfo;
    Modules: TVbaModules;
    procedure Picked(Sender: TObject);
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

{ a macro's own lines: from its Sub to its End Sub }
function SourceOf(const modules: TVbaModules; const info: TVbaProcInfo): string;
var
  i, k: Integer;
  lines: TStringList;
  s: string;
begin
  Result := '';
  lines := TStringList.Create;
  try
    for i := 0 to High(modules) do
      if modules[i].Name = info.Module then
      begin
        lines.Text := modules[i].Source;
        for k := info.Line - 1 to lines.Count - 1 do
        begin
          s := lines[k];
          { the notes Excel hides inside a macro are not shown }
          if Copy(Trim(s), 1, 10) <> 'Attribute ' then Result := Result + s + LineEnding;
          if SameText(Copy(Trim(s), 1, 7), 'End Sub') or (Length(Result) > 60000) then break;
        end;
      end;
  finally
    lines.Free;
  end;
end;

procedure TMacroForm.Picked(Sender: TObject);
begin
  if (List.ItemIndex >= 0) and (List.ItemIndex <= High(Macros)) then Code.Text := SourceOf(Modules, Macros[List.ItemIndex]);
  Code.SelStart := 0;
end;

procedure TMacroForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_ESCAPE then ModalResult := mrCancel;
end;

function MacroDialog(Owner: TComponent; const macros: array of TVbaProcInfo; const modules: TVbaModules): Integer;
var
  f: TMacroForm;
  i: Integer;
begin
  Result := -1;
  f := TMacroForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Run Macro';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(760);
    f.ClientHeight := S_(440);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    ThemeDialog(f);
    SetLength(f.Macros, Length(macros));
    for i := 0 to High(macros) do f.Macros[i] := macros[i];
    f.Modules := modules;
    FlatLabel(f, 'Macros in this workbook', S_(20), S_(14));
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(40), S_(240), S_(330));
    for i := 0 to High(macros) do f.List.Add(macros[i].Name);
    FlatLabel(f, 'What it does (read only)', S_(276), S_(14));
    f.Code := FlatMemo(f, S_(276), S_(40), S_(464), S_(330));
    f.Code.ReadOnly := True;
    f.Code.WordWrap := False;
    f.Code.ScrollBars := ssAutoBoth;
    f.Code.Font.Name := PickFont(['Consolas', 'DejaVu Sans Mono', 'Liberation Mono'], Theme.SansName);
    f.Code.Font.Height := -S_(13);
    f.List.OnSelect := @f.Picked;
    f.List.ItemIndex := 0;
    f.Picked(nil);
    FlatLabel(f, 'A macro comes from whoever made the file. Read it before you run it.', S_(20), S_(392));
    FlatButton(f, 'Run', S_(540), S_(386), S_(90), True, mrOk);
    FlatButton(f, 'Close', S_(640), S_(386), S_(100), False, mrCancel);
    if f.ShowModal = mrOk then Result := f.List.ItemIndex;
  finally
    f.Free;
  end;
end;

{ the text in a box that is as tall as it needs, up to a limit }
function TextBox(f: TForm; const text: string; y: Integer): Integer;
var
  memo: TMemo;
  lines, i, run_: Integer;
  h: Integer;
begin
  lines := 1;
  run_ := 0;
  for i := 1 to Length(text) do
  begin
    Inc(run_);
    if (text[i] = #10) or (run_ > 52) then
    begin
      Inc(lines);
      run_ := 0;
    end;
  end;
  h := S_(20) * Min(12, Max(2, lines)) + S_(16);
  memo := FlatMemo(f, S_(20), y, f.ClientWidth - S_(40), h);
  memo.ReadOnly := True;
  if lines <= 12 then memo.ScrollBars := ssNone;
  memo.Text := Copy(text, 1, 4000);
  Result := y + h;
end;

function MessageForm(Owner: TComponent; const title, text: string; const labels: array of string): Integer;
var
  f: TForm;
  i, y, x, r: Integer;
begin
  f := TForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := title;
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(460);
    ThemeDialog(f);
    y := TextBox(f, text, S_(16)) + S_(14);
    x := f.ClientWidth - S_(20) - Length(labels) * S_(100) + S_(10);
    for i := 0 to High(labels) do
      FlatButton(f, labels[i], x + i * S_(100), y, S_(90), i = 0, 100 + i);
    f.ClientHeight := y + S_(50);
    r := f.ShowModal;
    if r >= 100 then Result := r - 100 else Result := -1;
  finally
    f.Free;
  end;
end;

procedure TGuiMacroHost.SheetAdded(sh: TSheet);
begin
  Undo.AddedSheet(What, sh, True);
end;

procedure TGuiMacroHost.RemoveSheet(sh: TSheet);
begin
  Undo.DeleteSheet(What, sh, True);      { which keeps the sheet }
end;

procedure TGuiMacroHost.MoveSheet(from, to_: Integer);
var
  sh: TSheet;
begin
  sh := Book[from];
  inherited MoveSheet(from, to_);
  Undo.MovedSheet(What, sh, from, True);
end;

procedure TGuiMacroHost.RenameSheet(sh: TSheet; const name: string);
var
  old: string;
begin
  old := Book.Names[Book.IndexOf(sh)];
  inherited RenameSheet(sh, name);
  if old <> name then Undo.RenamedSheet(What, sh, old, True);
end;

constructor TGuiMacroHost.CreateGui(owner: TCustomForm; book_: TWorkbook; calc_: TCalc; active_: TSheet);
begin
  inherited Create(book_, calc_, active_);
  FOwner := owner;
  FStarted := GetTickCount64;
end;

procedure TGuiMacroHost.ShowSheet;
begin
  Fresh;
  if Assigned(OnShowSheet) then OnShowSheet(Self);
end;

destructor TGuiMacroHost.Destroy;
begin
  Done;
  inherited Destroy;
end;

{ VBA's button sets and the numbers it gets back }
function TGuiMacroHost.MessageBox(const text, title: string; buttons: Integer): Integer;
var
  t: string;
  k: Integer;

  function Pick(const labels: array of string; const values: array of Integer; closed: Integer): Integer;
  begin
    k := MessageForm(FOwner, t, text, labels);
    if k < 0 then Result := closed else Result := values[k];
  end;

begin
  Output.Add(text);
  if Quiet then
    case buttons and 7 of
      3, 4: exit(6);
    else
      exit(1);
    end;
  ShowSheet;
  if FBox <> nil then FBox.Hide;
  t := title;
  if t = '' then t := 'mkcalc';
  case buttons and 7 of
    1: Result := Pick(['OK', 'Cancel'], [1, 2], 2);
    2: Result := Pick(['Abort', 'Retry', 'Ignore'], [3, 4, 5], 3);
    3: Result := Pick(['Yes', 'No', 'Cancel'], [6, 7, 2], 2);
    4: Result := Pick(['Yes', 'No'], [6, 7], 7);
    5: Result := Pick(['Retry', 'Cancel'], [4, 2], 2);
  else
    Result := Pick(['OK'], [1], 1);
  end;
  FStarted := GetTickCount64;
end;

function TGuiMacroHost.InputBox(const prompt, title, default_: string; out value: string): Boolean;
var
  f: TForm;
  e: TEdit;
  y: Integer;
begin
  value := default_;
  if Quiet then exit(True);
  ShowSheet;
  if FBox <> nil then FBox.Hide;
  f := TForm.CreateNew(FOwner);
  try
    f.Scaled := False;
    if title = '' then f.Caption := 'mkcalc' else f.Caption := title;
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(460);
    ThemeDialog(f);
    y := TextBox(f, prompt, S_(16)) + S_(10);
    e := FlatField(f, S_(20), y, S_(420));
    e.Text := default_;
    FlatButton(f, 'OK', S_(250), y + S_(46), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(350), y + S_(46), S_(90), False, mrCancel);
    f.ClientHeight := y + S_(96);
    f.ActiveControl := e;
    Result := f.ShowModal = mrOk;
    if Result then value := e.Text else value := '';
  finally
    f.Free;
  end;
  FStarted := GetTickCount64;
end;

procedure TGuiMacroHost.StopClicked(Sender: TObject);
begin
  FStop := True;
end;

procedure TGuiMacroHost.BoxClose(Sender: TObject; var CloseAction: TCloseAction);
begin
  FStop := True;
  CloseAction := caNone;
end;

{ a macro that runs for more than a moment gets a window with a Stop button, and the main window waits }
function TGuiMacroHost.KeepRunning: Boolean;
begin
  if Quiet then exit(True);
  if GetTickCount64 - FStarted > 700 then
  begin
    if FBox = nil then
    begin
      FBox := TForm.CreateNew(FOwner);
      FBox.Scaled := False;
      FBox.Caption := 'mkcalc';
      FBox.BorderStyle := bsDialog;
      FBox.Position := poOwnerFormCenter;
      FBox.FormStyle := fsStayOnTop;
      FBox.ClientWidth := S_(300);
      FBox.ClientHeight := S_(100);
      FBox.OnClose := @BoxClose;
      ThemeDialog(FBox);
      FlatLabel(FBox, 'A macro is running ...', S_(20), S_(16));
      FlatButton(FBox, 'Stop', S_(180), S_(50), S_(100), True).OnClick := @StopClicked;
      FOwner.Enabled := False;
    end;
    if not FBox.Visible then FBox.Show;
    Application.ProcessMessages;
  end;
  Result := not FStop;
end;

procedure TGuiMacroHost.Done;
begin
  if FBox <> nil then
  begin
    FOwner.Enabled := True;
    FreeAndNil(FBox);
  end;
end;

type
  TPasswordForm = class(TForm)
  public
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TPasswordForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then begin Key := 0; ModalResult := mrOk; end
  else if Key = VK_ESCAPE then begin Key := 0; ModalResult := mrCancel; end;
end;

function AskPassword(Owner: TComponent; const title, text: string; twice: Boolean; var password: string): Boolean;
var
  f: TPasswordForm;
  first, again: TEdit;
  y: Integer;
  note: string;
begin
  note := text;
  repeat
    f := TPasswordForm.CreateNew(Owner);
    try
      f.KeyPreview := True;
      f.OnKeyDown := @f.Keys;
      f.Scaled := False;
      f.Caption := title;
      f.BorderStyle := bsDialog;
      f.Position := poOwnerFormCenter;
      f.ClientWidth := S_(440);
      ThemeDialog(f);
      y := TextBox(f, note, S_(16)) + S_(12);
      first := FlatField(f, S_(20), y, S_(400));
      first.PasswordChar := '*';
      Inc(y, S_(40));
      again := nil;
      if twice then
      begin
        FlatLabel(f, 'The same again', S_(20), y);
        again := FlatField(f, S_(20), y + S_(24), S_(400));
        again.PasswordChar := '*';
        Inc(y, S_(66));
      end;
      FlatButton(f, 'OK', S_(230), y + S_(8), S_(90), True, mrOk);
      FlatButton(f, 'Cancel', S_(330), y + S_(8), S_(90), False, mrCancel);
      f.ClientHeight := y + S_(58);
      f.ActiveControl := first;
      Result := f.ShowModal = mrOk;
      if not Result then exit;
      if (again = nil) or (again.Text = first.Text) then
      begin
        password := first.Text;
        exit;
      end;
      note := 'The two were not the same. ' + text;
    finally
      f.Free;
    end;
  until False;
end;

end.

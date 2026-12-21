unit uFindDlg;
{$mode objfpc}{$H+}
{ The Find and Replace window. It stays open beside the sheet (it is not modal); the owner does the searching. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, BCButton, uTheme, uFlat, uFind;

type
  TFindAction = (faNext, faPrev, faReplace, faReplaceAll);
  TFindEvent = procedure(Action: TFindAction; const Find, Repl: string; const Opt: TFindOptions) of object;

  TFindForm = class(TForm)
  private
    FFind, FRepl: TEdit;
    FCase, FWhole, FValues, FCols, FSheets: TCheckBox;
    FMsg: TLabel;
    FLblRepl: TLabel;
    FBtnRepl, FBtnAll: TBCButton;
    FOnAction: TFindEvent;
    FReplaceMode: Boolean;
    function GetFindText: string;
    function GetReplText: string;
    function GetOptions: TFindOptions;
    function Box(const cap: string; x, y: Integer): TCheckBox;
    procedure Fire(Act: TFindAction);
    procedure BtnNext(Sender: TObject);
    procedure BtnPrev(Sender: TObject);
    procedure BtnRepl(Sender: TObject);
    procedure BtnAll(Sender: TObject);
    procedure BtnClose(Sender: TObject);
    procedure EditKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure SetReplaceMode(v: Boolean);
  public
    constructor Create(AOwner: TComponent); override;
    { show it, for finding or for replacing, with the text to look for ('' keeps the last) }
    procedure Open(ReplaceMode: Boolean; const Suggest: string);
    procedure SetMessage(const s: string);
    procedure SetFind(const s: string);
    property FindText: string read GetFindText;
    property ReplaceText: string read GetReplText;
    property Options: TFindOptions read GetOptions;
    property OnAction: TFindEvent read FOnAction write FOnAction;
  end;

implementation

function TFindForm.Box(const cap: string; x, y: Integer): TCheckBox;
begin
  Result := TCheckBox.Create(Self);
  Result.Parent := Self;
  Result.Caption := cap;
  Result.Font.Height := -S_(15);
  Result.SetBounds(x, y, S_(200), S_(24));
end;

constructor TFindForm.Create(AOwner: TComponent);
begin
  inherited CreateNew(AOwner);
  Scaled := False;
  Caption := 'Find and Replace';
  BorderStyle := bsToolWindow;
  KeyPreview := True;
  ClientWidth := S_(490);
  ClientHeight := S_(250);
  ThemeDialog(Self);
  FlatLabel(Self, 'Find', S_(16), S_(20));
  FFind := FlatField(Self, S_(110), S_(14), S_(360));
  FLblRepl := FlatLabel(Self, 'Replace with', S_(16), S_(58));
  FRepl := FlatField(Self, S_(110), S_(52), S_(360));
  FFind.OnKeyDown := @EditKey;
  FRepl.OnKeyDown := @EditKey;
  FCase := Box('Match case', S_(110), S_(90));
  FWhole := Box('Entire cell', S_(300), S_(90));
  FValues := Box('Look at values shown', S_(110), S_(116));
  FCols := Box('Down columns first', S_(300), S_(116));
  FSheets := Box('All sheets', S_(110), S_(142));
  FMsg := FlatLabel(Self, '', S_(16), S_(176));
  FMsg.Font.Color := Theme.Muted;
  FlatButton(Self, 'Find Next', S_(16), S_(204), S_(96), True).OnClick := @BtnNext;
  FlatButton(Self, 'Previous', S_(118), S_(204), S_(86), False).OnClick := @BtnPrev;
  FBtnRepl := FlatButton(Self, 'Replace', S_(210), S_(204), S_(86), False);
  FBtnRepl.OnClick := @BtnRepl;
  FBtnAll := FlatButton(Self, 'Replace All', S_(302), S_(204), S_(96), False);
  FBtnAll.OnClick := @BtnAll;
  FlatButton(Self, 'Close', S_(404), S_(204), S_(70), False).OnClick := @BtnClose;
end;

function TFindForm.GetFindText: string; begin Result := FFind.Text; end;
function TFindForm.GetReplText: string; begin Result := FRepl.Text; end;

function TFindForm.GetOptions: TFindOptions;
begin
  Result := DefaultFindOptions;
  Result.Text := FFind.Text;
  Result.MatchCase := FCase.Checked;
  Result.WholeCell := FWhole.Checked;
  Result.Formulas := not FValues.Checked;
  Result.ByColumns := FCols.Checked;
  Result.AllSheets := FSheets.Checked;
end;

procedure TFindForm.SetReplaceMode(v: Boolean);
begin
  FReplaceMode := v;
  FLblRepl.Visible := v;
  FRepl.Parent.Visible := v;
  FBtnRepl.Visible := v;
  FBtnAll.Visible := v;
  if v then Caption := 'Find and Replace' else Caption := 'Find';
end;

procedure TFindForm.Open(ReplaceMode: Boolean; const Suggest: string);
begin
  SetReplaceMode(ReplaceMode);
  if Suggest <> '' then FFind.Text := Suggest;
  FMsg.Caption := '';
  Show;
  BringToFront;
  ActiveControl := FFind;
  FFind.SelectAll;
end;

procedure TFindForm.SetMessage(const s: string);
begin
  FMsg.Caption := s;
end;

procedure TFindForm.SetFind(const s: string);
begin
  FFind.Text := s;
end;

procedure TFindForm.Fire(Act: TFindAction);
begin
  if (FFind.Text = '') or not Assigned(FOnAction) then Exit;
  FOnAction(Act, FFind.Text, FRepl.Text, GetOptions);
end;

procedure TFindForm.BtnNext(Sender: TObject); begin Fire(faNext); end;
procedure TFindForm.BtnPrev(Sender: TObject); begin Fire(faPrev); end;
procedure TFindForm.BtnRepl(Sender: TObject); begin Fire(faReplace); end;
procedure TFindForm.BtnAll(Sender: TObject); begin Fire(faReplaceAll); end;
procedure TFindForm.BtnClose(Sender: TObject); begin Hide; end;

procedure TFindForm.EditKey(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then
  begin
    if (Sender = FRepl) and FReplaceMode then Fire(faReplace)
    else if ssShift in Shift then Fire(faPrev)
    else Fire(faNext);
    Key := 0;
  end
  else if Key = VK_ESCAPE then begin Hide; Key := 0; end;
end;

end.

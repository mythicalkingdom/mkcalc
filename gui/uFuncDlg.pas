unit uFuncDlg;
{$mode objfpc}{$H+}
{ The function wizard: pick a function by category or by searching, read what it does, fill in its arguments. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat;

{ Call: the text to put into the formula, like SUM(A1:A3); open (without the closing bracket) when no argument was filled in }
function FunctionDialog(Owner: TComponent; out Call: string): Boolean;

implementation

uses Math, uFormula, uFuncLib, uFuncInfo;

const
  MaxFields = 5;

type
  TFuncForm = class(TForm)
  public
    Cat: TFlatCombo;
    Search: TEdit;
    List: TFlatListView;
    Syntax, Descr: TLabel;
    Labels: array[0..MaxFields - 1] of TLabel;
    Fields: array[0..MaxFields - 1] of TEdit;
    More: TLabel;
    Shown: TStringList;           { the names in the list }
    Current: TFuncInfo;
    HasCurrent: Boolean;
    MinA, MaxA: Integer;
    procedure Refill(Sender: TObject);
    procedure Picked(Sender: TObject);
    procedure Showing(Sender: TObject);
    procedure FieldKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    function BuildCall: string;
  end;

procedure TFuncForm.Refill(Sender: TObject);
var
  i: Integer;
  info: TFuncInfo;
  q: string;
begin
  List.Clear;
  Shown.Clear;
  q := UpperCase(Trim(Search.Text));
  for i := 0 to FuncInfoCount - 1 do
  begin
    info := FuncInfoAt(i);
    if (Cat.ItemIndex > 0) and (info.Category <> Cat.Items[Cat.ItemIndex]) then Continue;
    if (q <> '') and (Pos(q, info.Name) = 0) and (Pos(q, UpperCase(info.Text)) = 0) then Continue;
    Shown.Add(info.Name);
  end;
  Shown.Sort;
  for i := 0 to Shown.Count - 1 do List.Add(Shown[i]);
  if Shown.Count > 0 then List.ItemIndex := 0;
  Picked(nil);
end;

procedure TFuncForm.Showing(Sender: TObject);
begin
  Picked(nil);
end;

procedure TFuncForm.Picked(Sender: TObject);
var
  i, d: Integer;
  names: TStringList;
begin
  HasCurrent := (List.ItemIndex >= 0) and (List.ItemIndex < Shown.Count) and FindFuncInfo(Shown[List.ItemIndex], Current);
  for i := 0 to MaxFields - 1 do
  begin
    Labels[i].Visible := False;
    Fields[i].Parent.Visible := False;
    Fields[i].Text := '';
  end;
  More.Visible := False;
  if not HasCurrent then
  begin
    Syntax.Caption := '';
    Descr.Caption := 'No function matches';
    Exit;
  end;
  d := FindOFFunc(Current.Name);
  MinA := 0; MaxA := 0;
  if d >= 0 then begin MinA := FuncMinArgs(d); MaxA := FuncMaxArgs(d); end;
  Syntax.Caption := FuncSyntax(Current, MinA, MaxA);
  Descr.Caption := Current.Text;
  names := TStringList.Create;
  try
    FuncArgNames(Current, names);
    for i := 0 to Min(names.Count, MaxFields) - 1 do
    begin
      Labels[i].Caption := names[i];
      Labels[i].Visible := True;
      Fields[i].Parent.Visible := True;
    end;
    if (names.Count > MaxFields) or (MaxA > 100) then
    begin
      More.Caption := 'More values go in the last box, separated by ;';
      More.Visible := True;
    end;
  finally
    names.Free;
  end;
end;

function TFuncForm.BuildCall: string;
var
  i, last: Integer;
  s: string;
begin
  if not HasCurrent then Exit('');
  last := -1;
  for i := 0 to MaxFields - 1 do
    if Fields[i].Parent.Visible and (Trim(Fields[i].Text) <> '') then last := i;
  if last < 0 then Exit(Current.Name + '(');
  s := '';
  for i := 0 to last do
  begin
    if i > 0 then s := s + ';';
    s := s + Trim(Fields[i].Text);
  end;
  Result := Current.Name + '(' + s + ')';
end;

procedure TFuncForm.FieldKey(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then begin Key := 0; ModalResult := mrOk; end;
end;

function FunctionDialog(Owner: TComponent; out Call: string): Boolean;
var
  f: TFuncForm;
  i: Integer;
  cats: TStringList;
begin
  Result := False;
  Call := '';
  f := TFuncForm.CreateNew(Owner);
  cats := TStringList.Create;
  f.Shown := TStringList.Create;
  try
    f.Scaled := False;
    f.Caption := 'Insert Function';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(680);
    f.ClientHeight := S_(470);
    ThemeDialog(f);
    FlatLabel(f, 'Category', S_(20), S_(18));
    f.Cat := TFlatCombo.Create(f);
    f.Cat.Parent := f;
    f.Cat.SetBounds(S_(20), S_(42), S_(250), S_(32));
    FuncCategories(cats);
    f.Cat.Items.Add('All');
    f.Cat.Items.AddStrings(cats);
    f.Cat.ItemIndex := 0;
    f.Cat.OnSelect := @f.Refill;
    f.Search := FlatField(f, S_(20), S_(84), S_(250));
    f.Search.TextHint := 'Search';
    f.Search.OnChange := @f.Refill;
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(124), S_(250), S_(326));
    f.List.OnSelect := @f.Picked;
    f.Syntax := TLabel.Create(f);
    f.Syntax.Parent := f;
    f.Syntax.SetBounds(S_(296), S_(20), S_(364), S_(40));
    f.Syntax.WordWrap := True;
    f.Syntax.Font.Name := Theme.SansName;
    f.Syntax.Font.Height := -S_(15);
    f.Syntax.Font.Color := Theme.Accent;
    f.Descr := TLabel.Create(f);
    f.Descr.Parent := f;
    f.Descr.SetBounds(S_(296), S_(68), S_(364), S_(50));
    f.Descr.WordWrap := True;
    f.Descr.Font.Name := Theme.SansName;
    f.Descr.Font.Height := -S_(15);
    f.Descr.Font.Color := Theme.Text;
    for i := 0 to MaxFields - 1 do
    begin
      f.Labels[i] := FlatLabel(f, '', S_(296), S_(136 + i * 44));
      f.Fields[i] := FlatField(f, S_(430), S_(130 + i * 44), S_(230));
      f.Fields[i].OnKeyDown := @f.FieldKey;
    end;
    f.More := FlatLabel(f, '', S_(296), S_(136 + MaxFields * 44));
    f.More.Font.Color := Theme.Muted;
    FlatButton(f, 'Insert', S_(460), S_(418), S_(96), True, mrOk);
    FlatButton(f, 'Cancel', S_(564), S_(418), S_(96), False, mrCancel);
    f.Refill(nil);
    f.OnShow := @f.Showing;
    f.ActiveControl := f.Search;
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      Call := f.BuildCall;
      Result := Call <> '';
    end
    else CloseFlatPopups;
  finally
    cats.Free;
    f.Shown.Free;
    f.Free;
  end;
end;

end.

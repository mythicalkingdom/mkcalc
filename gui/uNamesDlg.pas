unit uNamesDlg;
{$mode objfpc}{$H+}
{ The Names window.  A name stands in formulas for a block of cells of the sheet (=SUM(Sales)), or, written with a
  leading =, for a constant or a calculation anywhere in the workbook (=100*TaxRate). }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSheet, uWorkbook;

{ Changed: names were added, changed or deleted; Jump: the block to go to (JumpTo.R1 = 0 when none) }
function NamesDialog(Owner: TComponent; book: TWorkbook; sh: TSheet; const Sel: TRange; out Changed: Boolean; out JumpTo: TRange): Boolean;
{ one of a list of hidden sheets; the index of the chosen one, or -1 }
function PickSheetDialog(Owner: TComponent; names: TStrings): Integer;

implementation

uses uFormula, uLimits;

type
  TNamesForm = class(TForm)
  public
    Sh: TSheet;
    Book: TWorkbook;
    List: TFlatListView;
    EName, ERange, EMsg: TEdit;
    Dirty: Boolean;
    Jump: TRange;
    Keys: TStringList;
    procedure Fill;
    procedure Picked(Sender: TObject);
    procedure DoSet(Sender: TObject);
    procedure DoDelete(Sender: TObject);
    procedure DoGo(Sender: TObject);
    procedure Say(const s: string);
  end;

function RangeText(const g: TRange): string;
begin
  Result := ColName(g.C1) + IntToStr(g.R1);
  if (g.R2 <> g.R1) or (g.C2 <> g.C1) then Result := Result + ':' + ColName(g.C2) + IntToStr(g.R2);
end;

procedure TNamesForm.Say(const s: string);
begin
  EMsg.Text := s;
end;

procedure TNamesForm.Fill;
var
  i: Integer;
  g: TRange;
begin
  List.Clear;
  Keys.Clear;
  Sh.NameList(Keys);
  for i := 0 to Keys.Count - 1 do
    if Sh.FindName(Keys[i], g) then List.Add(Keys[i] + '   =   ' + RangeText(g));
  { then those that stand for formulas }
  for i := 0 to High(Book.KeptNames) do
    if Book.KeptNames[i].F <> nil then
    begin
      Keys.Add(Book.KeptNames[i].Name);
      List.Add(Book.KeptNames[i].Name + '   ' + Book.KeptNames[i].F.Text);
    end;
end;

procedure TNamesForm.Picked(Sender: TObject);
var
  g: TRange;
begin
  if (List.ItemIndex < 0) or (List.ItemIndex >= Keys.Count) then Exit;
  EName.Text := Keys[List.ItemIndex];
  if Sh.FindName(Keys[List.ItemIndex], g) then ERange.Text := RangeText(g)
  else if Book.NamedFormula(Sh.SheetId, Keys[List.ItemIndex]) <> nil then
    ERange.Text := Book.NamedFormula(Sh.SheetId, Keys[List.ItemIndex]).Text;
end;

procedure TNamesForm.DoSet(Sender: TObject);
var
  nm: string;
  g: TRange;
begin
  nm := Trim(EName.Text);
  if Copy(Trim(ERange.Text), 1, 1) = '=' then
  begin
    Say(Book.SetNamedFormula(nm, Trim(ERange.Text), Sh));
    if EMsg.Text <> '' then Exit;
    Dirty := True;
    Fill;
    Say(UpperCase(nm) + ' is set');
    Exit;
  end;
  if not IsValidName(nm) then
  begin
    Say('A name has up to 64 letters, digits and underscores, starts with a letter, and is not a cell address');
    Exit;
  end;
  if not ParseRangeText(Sh, StringReplace(Trim(ERange.Text), ':', '..', []), g) then
  begin
    Say('The cells must be written like A1 or A1:C5');
    Exit;
  end;
  Book.DeleteNamedFormula(nm);
  Sh.SetName(nm, g);
  Dirty := True;
  Fill;
  Say(UpperCase(nm) + ' is set');
end;

procedure TNamesForm.DoDelete(Sender: TObject);
begin
  if (List.ItemIndex < 0) or (List.ItemIndex >= Keys.Count) then begin Say('Pick a name in the list'); Exit; end;
  if not Book.DeleteNamedFormula(Keys[List.ItemIndex]) then Sh.DeleteName(Keys[List.ItemIndex]);
  Dirty := True;
  Fill;
  Say('Deleted');
end;

procedure TNamesForm.DoGo(Sender: TObject);
var
  g: TRange;
begin
  if (List.ItemIndex < 0) or (List.ItemIndex >= Keys.Count) then begin Say('Pick a name in the list'); Exit; end;
  if Sh.FindName(Keys[List.ItemIndex], g) then
  begin
    Jump := g;
    ModalResult := mrOk;
  end;
end;

function NamesDialog(Owner: TComponent; book: TWorkbook; sh: TSheet; const Sel: TRange; out Changed: Boolean; out JumpTo: TRange): Boolean;
var
  f: TNamesForm;
begin
  f := TNamesForm.CreateNew(Owner);
  try
    f.Sh := sh;
    f.Book := book;
    f.Keys := TStringList.Create;
    f.Scaled := False;
    f.Caption := 'Names';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(520);
    f.ClientHeight := S_(440);
    ThemeDialog(f);
    FlatLabel(f, 'Names', S_(20), S_(14));
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(40), S_(480), S_(190));
    f.List.OnSelect := @f.Picked;
    FlatLabel(f, 'Name', S_(20), S_(248));
    f.EName := FlatField(f, S_(100), S_(242), S_(180));
    FlatLabel(f, 'Refers to', S_(20), S_(288));
    f.ERange := FlatField(f, S_(100), S_(282), S_(180));
    f.ERange.Text := RangeText(Sel);
    f.EMsg := FlatField(f, S_(20), S_(332), S_(480));
    f.EMsg.ReadOnly := True;
    f.EMsg.TabStop := False;
    FlatLabel(f, 'Cells, such as A1:C5, or with = a constant or formula', S_(20), S_(366)).Font.Color := Theme.Muted;
    FlatButton(f, 'Set', S_(300), S_(242), S_(90), True).OnClick := @f.DoSet;
    FlatButton(f, 'Delete', S_(400), S_(242), S_(100), False).OnClick := @f.DoDelete;
    FlatButton(f, 'Go To', S_(300), S_(282), S_(90), False).OnClick := @f.DoGo;
    FlatButton(f, 'Close', S_(400), S_(390), S_(100), False, mrCancel);
    f.Fill;
    f.Dirty := False;
    f.Jump := NormRange(0, 0, 0, 0);
    f.ActiveControl := f.EName;
    Result := f.ShowModal = mrOk;
    CloseFlatPopups;
    Changed := f.Dirty;
    JumpTo := f.Jump;
    if not Result then JumpTo := NormRange(0, 0, 0, 0);
    f.Keys.Free;
  finally
    f.Free;
  end;
end;

function PickSheetDialog(Owner: TComponent; names: TStrings): Integer;
var
  f: TForm;
  list: TFlatListView;
  i: Integer;
begin
  Result := -1;
  f := TForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Unhide Sheet';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(340);
    f.ClientHeight := S_(300);
    ThemeDialog(f);
    FlatLabel(f, 'Hidden sheets', S_(20), S_(14));
    list := TFlatListView.Create(f);
    list.Parent := f;
    list.SetBounds(S_(20), S_(40), S_(300), S_(190));
    for i := 0 to names.Count - 1 do list.Add(names[i]);
    list.ItemIndex := 0;
    FlatButton(f, 'Unhide', S_(120), S_(250), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(220), S_(250), S_(100), False, mrCancel);
    if f.ShowModal = mrOk then Result := list.ItemIndex;
  finally
    f.Free;
  end;
end;

end.

unit uSortDlg;
{$mode objfpc}{$H+}
{ The Sort window: up to three columns to sort by, each ascending or descending, and whether the first row holds titles. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSort;

type
  { the names of the columns of the block for the choice: with titles the text of the first row }
  TSortLabelsEvent = procedure(HasHeader: Boolean; Names: TStrings) of object;

{ Names: the labels of the columns now; Labels is called when the title box changes.  Keys come back with the sheet columns
  (FirstCol + index); False when cancelled. }
function SortDialog(Owner: TComponent; FirstCol: Integer; Names: TStrings; Labels: TSortLabelsEvent;
  var HasHeader: Boolean; out Keys: array of TSortKeySpec; out KeyCount: Integer): Boolean;

implementation

type
  THeaderBox = class(TComponent)
  public
    Box: TCheckBox;
    Combos: array[0..2] of TFlatCombo;
    OnLabels: TSortLabelsEvent;
    Names: TStringList;
    procedure Changed(Sender: TObject);
  end;

procedure THeaderBox.Changed(Sender: TObject);
var
  i, sel: Integer;
  n: TStringList;
begin
  if not Assigned(OnLabels) then Exit;
  n := TStringList.Create;
  try
    OnLabels(Box.Checked, n);
    for i := 0 to 2 do
    begin
      sel := Combos[i].ItemIndex;
      Combos[i].Items.Clear;
      if i > 0 then Combos[i].Items.Add('(none)');
      Combos[i].Items.AddStrings(n);
      Combos[i].ItemIndex := sel;
    end;
  finally
    n.Free;
  end;
end;

function SortDialog(Owner: TComponent; FirstCol: Integer; Names: TStrings; Labels: TSortLabelsEvent;
  var HasHeader: Boolean; out Keys: array of TSortKeySpec; out KeyCount: Integer): Boolean;
var
  f: TForm;
  h: THeaderBox;
  ord_: array[0..2] of TFlatCombo;
  i, idx: Integer;
begin
  Result := False;
  KeyCount := 0;
  f := TForm.CreateNew(Owner);
  h := THeaderBox.Create(f);
  try
    f.Scaled := False;
    f.Caption := 'Sort';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(520);
    f.ClientHeight := S_(280);
    ThemeDialog(f);
    h.Box := TCheckBox.Create(f);
    h.Box.Parent := f;
    h.Box.Caption := 'The first row holds titles';
    h.Box.Font.Height := -S_(15);
    h.Box.SetBounds(S_(20), S_(16), S_(300), S_(24));
    h.Box.Checked := HasHeader;
    h.OnLabels := Labels;
    for i := 0 to 2 do
    begin
      if i = 0 then FlatLabel(f, 'Sort by', S_(20), S_(66 + i * 52)) else FlatLabel(f, 'Then by', S_(20), S_(66 + i * 52));
      h.Combos[i] := TFlatCombo.Create(f);
      h.Combos[i].Parent := f;
      h.Combos[i].SetBounds(S_(110), S_(60 + i * 52), S_(230), S_(32));
      if i > 0 then h.Combos[i].Items.Add('(none)');
      h.Combos[i].Items.AddStrings(Names);
      if i = 0 then h.Combos[i].ItemIndex := 0 else h.Combos[i].ItemIndex := 0;
      ord_[i] := TFlatCombo.Create(f);
      ord_[i].Parent := f;
      ord_[i].SetBounds(S_(352), S_(60 + i * 52), S_(150), S_(32));
      ord_[i].Items.Add('Ascending');
      ord_[i].Items.Add('Descending');
      ord_[i].ItemIndex := 0;
    end;
    h.Box.OnClick := @h.Changed;
    FlatButton(f, 'Sort', S_(310), S_(228), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(412), S_(228), S_(90), False, mrCancel);
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      HasHeader := h.Box.Checked;
      for i := 0 to 2 do
      begin
        idx := h.Combos[i].ItemIndex;
        if i > 0 then Dec(idx);                         { the first entry of the others is (none) }
        if idx < 0 then Continue;
        Keys[KeyCount].Col := FirstCol + idx;
        Keys[KeyCount].Descending := ord_[i].ItemIndex = 1;
        Inc(KeyCount);
      end;
      Result := KeyCount > 0;
    end
    else CloseFlatPopups;
  finally
    f.Free;
  end;
end;

end.

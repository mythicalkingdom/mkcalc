unit uChooseDlg;
{$mode objfpc}{$H+}
{ Choosing several of a column's values to show. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, CheckLst, uTheme, uFlat;

{ values: what the column holds ('' for blank cells); chosen: those ticked to begin with, and on OK those ticked at
  the end.  False when cancelled }
function ChooseValuesDialog(Owner: TComponent; values, chosen: TStrings): Boolean;

implementation

type
  TChooseForm = class(TForm)
  public
    List: TCheckListBox;
    OK: TControl;
    procedure AllClick(Sender: TObject);
    procedure NoneClick(Sender: TObject);
    procedure Ticked(Sender: TObject);
    procedure SetAll(on_: Boolean);
  end;

procedure TChooseForm.SetAll(on_: Boolean);
var
  i: Integer;
begin
  for i := 0 to List.Count - 1 do List.Checked[i] := on_;
  Ticked(nil);
end;

procedure TChooseForm.AllClick(Sender: TObject);
begin
  SetAll(True);
end;

procedure TChooseForm.NoneClick(Sender: TObject);
begin
  SetAll(False);
end;

{ with nothing ticked there is nothing to show }
procedure TChooseForm.Ticked(Sender: TObject);
var
  i: Integer;
  any: Boolean;
begin
  any := False;
  for i := 0 to List.Count - 1 do
    if List.Checked[i] then any := True;
  OK.Enabled := any;
end;

function ChooseValuesDialog(Owner: TComponent; values, chosen: TStrings): Boolean;
var
  f: TChooseForm;
  i, k: Integer;
  on_: Boolean;
begin
  f := TChooseForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Filter';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(360);
    f.ClientHeight := S_(440);
    ThemeDialog(f);
    FlatLabel(f, 'Show the rows with', S_(20), S_(16));
    f.List := TCheckListBox.Create(f);
    f.List.Parent := f;
    f.List.Font.Height := -S_(15);
    f.List.SetBounds(S_(20), S_(42), S_(320), S_(294));
    for i := 0 to values.Count - 1 do
    begin
      if values[i] = '' then f.List.Items.Add('(Blanks)') else f.List.Items.Add(values[i]);
      on_ := False;
      for k := 0 to chosen.Count - 1 do
        if CompareText(chosen[k], values[i]) = 0 then on_ := True;
      f.List.Checked[i] := on_;
    end;
    f.List.OnClickCheck := @f.Ticked;
    FlatButton(f, 'All', S_(20), S_(348), S_(90), False).OnClick := @f.AllClick;
    FlatButton(f, 'None', S_(122), S_(348), S_(90), False).OnClick := @f.NoneClick;
    f.OK := FlatButton(f, 'OK', S_(148), S_(392), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(250), S_(392), S_(90), False, mrCancel);
    f.Ticked(nil);
    Result := f.ShowModal = mrOk;
    CloseFlatPopups;
    if not Result then Exit;
    chosen.Clear;
    for i := 0 to f.List.Count - 1 do
      if f.List.Checked[i] then chosen.Add(values[i]);
  finally
    f.Free;
  end;
end;

end.

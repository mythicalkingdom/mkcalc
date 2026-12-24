unit uPasteDlg;
{$mode objfpc}{$H+}
{ The Paste Special window: what of the copied cells is pasted, and whether rows and columns swap. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat;

type
  TPasteWhat = (pwAll, pwValues, pwFormulas, pwFormats, pwWidths);

function PasteSpecialDialog(Owner: TComponent; out What: TPasteWhat; out Transpose: Boolean): Boolean;

implementation

function PasteSpecialDialog(Owner: TComponent; out What: TPasteWhat; out Transpose: Boolean): Boolean;
var
  f: TForm;
  cw: TFlatCombo;
  ct: TCheckBox;
begin
  Result := False;
  What := pwAll;
  Transpose := False;
  f := TForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Paste Special';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(420);
    f.ClientHeight := S_(210);
    ThemeDialog(f);
    FlatLabel(f, 'Paste', S_(20), S_(20));
    cw := TFlatCombo.Create(f);
    cw.Parent := f;
    cw.SetBounds(S_(20), S_(48), S_(380), S_(32));
    cw.Items.Add('Everything');
    cw.Items.Add('Values only (formulas become their results)');
    cw.Items.Add('Formulas and values, without the looks');
    cw.Items.Add('Looks only (formats, no contents)');
    cw.Items.Add('Column widths only');
    cw.ItemIndex := 0;
    ct := TCheckBox.Create(f);
    ct.Parent := f;
    ct.Caption := 'Swap rows and columns (transpose)';
    ct.Font.Height := -S_(15);
    ct.SetBounds(S_(20), S_(98), S_(380), S_(24));
    FlatButton(f, 'Paste', S_(208), S_(158), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(158), S_(90), False, mrCancel);
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      What := TPasteWhat(cw.ItemIndex);
      Transpose := ct.Checked;
      Result := True;
    end
    else CloseFlatPopups;
  finally
    f.Free;
  end;
end;

end.

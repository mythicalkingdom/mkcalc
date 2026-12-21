unit uFilterDlg;
{$mode objfpc}{$H+}
{ The Filter window: a column, a condition and a value; the rows that do not match are hidden. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uFilter;

{ Names: the columns of the block; the answer is the index of the column, the condition and the value; False when cancelled }
function FilterDialog(Owner: TComponent; Names: TStrings; Current: Integer; out Col: Integer; out Op: TFilterOp;
  out Value: string): Boolean;

implementation

function FilterDialog(Owner: TComponent; Names: TStrings; Current: Integer; out Col: Integer; out Op: TFilterOp;
  out Value: string): Boolean;
var
  f: TForm;
  cc, co: TFlatCombo;
  ev: TEdit;
  o: TFilterOp;
begin
  Result := False;
  Col := 0; Op := foEquals; Value := '';
  f := TForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Filter';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(480);
    f.ClientHeight := S_(240);
    ThemeDialog(f);
    FlatLabel(f, 'Show the rows where', S_(20), S_(18));
    cc := TFlatCombo.Create(f);
    cc.Parent := f;
    cc.SetBounds(S_(20), S_(46), S_(440), S_(32));
    cc.Items.AddStrings(Names);
    if (Current >= 0) and (Current < Names.Count) then cc.ItemIndex := Current else cc.ItemIndex := 0;
    co := TFlatCombo.Create(f);
    co.Parent := f;
    co.SetBounds(S_(20), S_(90), S_(230), S_(32));
    for o := Low(TFilterOp) to High(TFilterOp) do co.Items.Add(FilterOpNames[o]);
    co.ItemIndex := 0;
    ev := FlatField(f, S_(262), S_(90), S_(198));
    FlatButton(f, 'Filter', S_(268), S_(186), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(370), S_(186), S_(90), False, mrCancel);
    f.ActiveControl := ev;
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      Col := cc.ItemIndex;
      Op := TFilterOp(co.ItemIndex);
      Value := ev.Text;
      Result := True;
    end
    else CloseFlatPopups;
  finally
    f.Free;
  end;
end;

end.

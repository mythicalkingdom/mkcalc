unit uTableDlg;
{$mode objfpc}{$H+}
{ The Table Settings window: a table's name, style and totals row, and turning it back into plain cells. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, uTheme, uFlat, uTable;

type
  TTableSettings = record
    Name, Style: string;
    Totals, RowStripes, ColumnStripes, FirstColumn, LastColumn: Boolean;
  end;

  TTableChoice = (tcCancel, tcApply, tcConvert);

function TableDialog(Owner: TComponent; const area: string; var s: TTableSettings): TTableChoice;

implementation

function TableDialog(Owner: TComponent; const area: string; var s: TTableSettings): TTableChoice;
var
  f: TForm;
  EName: TEdit;
  CStyle: TFlatCombo;
  styles: TStringList;
  cTotals, cRows, cCols, cFirst, cLast: TCheckBox;
  i, answer: Integer;

  procedure Family(const word: string; n: Integer);
  var
    k: Integer;
  begin
    for k := 1 to n do
    begin
      styles.Add('TableStyle' + word + IntToStr(k));
      CStyle.Items.Add(word + ' ' + IntToStr(k));
    end;
  end;

  function Tick(const caption: string; y: Integer; checked: Boolean): TCheckBox;
  begin
    Result := TCheckBox.Create(f);
    Result.Parent := f;
    Result.Caption := caption;
    Result.Font.Height := -S_(15);
    Result.SetBounds(S_(20), y, S_(380), S_(24));
    Result.Checked := checked;
  end;

begin
  Result := tcCancel;
  f := TForm.CreateNew(Owner);
  styles := TStringList.Create;
  try
    f.Scaled := False;
    f.Caption := 'Table Settings';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(420);
    f.ClientHeight := S_(372);
    ThemeDialog(f);
    FlatLabel(f, 'Name of the table at ' + area, S_(20), S_(16));
    EName := TEdit.Create(f);
    EName.Parent := f;
    EName.Font.Height := -S_(15);
    EName.SetBounds(S_(20), S_(42), S_(380), S_(30));
    EName.Text := s.Name;
    FlatLabel(f, 'Style', S_(20), S_(84));
    CStyle := TFlatCombo.Create(f);
    CStyle.Parent := f;
    CStyle.SetBounds(S_(20), S_(110), S_(380), S_(32));
    styles.Add('');
    CStyle.Items.Add('(none)');
    Family('Light', 7);
    Family('Medium', 7);
    Family('Dark', 7);
    { one of the file's that is not in the list stays as it is }
    if styles.IndexOf(s.Style) < 0 then
    begin
      styles.Add(s.Style);
      CStyle.Items.Add(s.Style);
    end;
    CStyle.ItemIndex := styles.IndexOf(s.Style);
    cTotals := Tick('Totals row', S_(158), s.Totals);
    cRows := Tick('Banded rows', S_(186), s.RowStripes);
    cCols := Tick('Banded columns', S_(214), s.ColumnStripes);
    cFirst := Tick('Bold first column', S_(242), s.FirstColumn);
    cLast := Tick('Bold last column', S_(270), s.LastColumn);
    FlatButton(f, 'Convert to Cells', S_(20), S_(322), S_(160), False, mrYes);
    FlatButton(f, 'OK', S_(208), S_(322), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(322), S_(90), False, mrCancel);
    answer := f.ShowModal;
    CloseFlatPopups;
    if answer = mrYes then Result := tcConvert;
    if answer <> mrOk then Exit;
    Result := tcApply;
    s.Name := Trim(EName.Text);
    i := CStyle.ItemIndex;
    if (i >= 0) and (i < styles.Count) then s.Style := styles[i];
    s.Totals := cTotals.Checked;
    s.RowStripes := cRows.Checked;
    s.ColumnStripes := cCols.Checked;
    s.FirstColumn := cFirst.Checked;
    s.LastColumn := cLast.Checked;
  finally
    styles.Free;
    f.Free;
  end;
end;

end.

unit uMoveDlg;
{$mode objfpc}{$H+}
{ The Move or Copy Sheet window: to which workbook, before which sheet, and whether the sheet stays where it is too. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, uTheme, uFlat;

{ books: the open workbooks, each with the list of its sheet names in Objects; current: the one the sheet is in.
  Dest: the index of the workbook chosen, -1 a new one; At: the sheet it goes before (their count: the end) }
function MoveSheetDialog(Owner: TComponent; const sheet: string; books: TStrings; current: Integer;
  out Dest, At: Integer; out Copying: Boolean): Boolean;

implementation

type
  TMoveForm = class(TForm)
  public
    Books: TStrings;
    CBook: TFlatCombo;
    List: TFlatListView;
    procedure Fill(Sender: TObject);
  end;

procedure TMoveForm.Fill(Sender: TObject);
var
  i: Integer;
begin
  List.Clear;
  if (CBook.ItemIndex >= 0) and (CBook.ItemIndex < Books.Count) then
    for i := 0 to TStrings(Books.Objects[CBook.ItemIndex]).Count - 1 do List.Add(TStrings(Books.Objects[CBook.ItemIndex])[i]);
  List.Add('(move to end)');
  List.ItemIndex := List.Count - 1;
end;

function MoveSheetDialog(Owner: TComponent; const sheet: string; books: TStrings; current: Integer;
  out Dest, At: Integer; out Copying: Boolean): Boolean;
var
  f: TMoveForm;
  ct: TCheckBox;
  i: Integer;
begin
  Result := False;
  Dest := current;
  At := 0;
  Copying := False;
  f := TMoveForm.CreateNew(Owner);
  try
    f.Books := books;
    f.Scaled := False;
    f.Caption := 'Move or Copy Sheet';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(420);
    f.ClientHeight := S_(420);
    ThemeDialog(f);
    FlatLabel(f, 'Move ' + sheet + ' to workbook', S_(20), S_(16));
    f.CBook := TFlatCombo.Create(f);
    f.CBook.Parent := f;
    f.CBook.SetBounds(S_(20), S_(42), S_(380), S_(32));
    for i := 0 to books.Count - 1 do f.CBook.Items.Add(books[i]);
    f.CBook.Items.Add('(new workbook)');
    f.CBook.ItemIndex := current;
    f.CBook.OnSelect := @f.Fill;
    FlatLabel(f, 'Before sheet', S_(20), S_(90));
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(116), S_(380), S_(200));
    f.Fill(nil);
    ct := TCheckBox.Create(f);
    ct.Parent := f;
    ct.Caption := 'Make a copy';
    ct.Font.Height := -S_(15);
    ct.SetBounds(S_(20), S_(330), S_(380), S_(24));
    FlatButton(f, 'OK', S_(208), S_(372), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(372), S_(90), False, mrCancel);
    Result := f.ShowModal = mrOk;
    CloseFlatPopups;
    if Result then
    begin
      Dest := f.CBook.ItemIndex;
      if Dest >= books.Count then Dest := -1;
      At := f.List.ItemIndex;
      Copying := ct.Checked;
    end;
  finally
    f.Free;
  end;
end;

end.

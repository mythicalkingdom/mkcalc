unit uSlicerDlg;
{$mode objfpc}{$H+}
{ Which fields to make slicers for. }

interface

uses
  Classes, SysUtils, Forms, Controls, CheckLst, LCLType, uTheme, uFlat;

{ names: the columns or fields; picked: those ticked }
function SlicerDialog(Owner: TComponent; const of_: string; names, picked: TStrings): Boolean;

implementation

type
  TSlicerForm = class(TForm)
  public
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TSlicerForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then begin Key := 0; ModalResult := mrOk; end
  else if Key = VK_ESCAPE then begin Key := 0; ModalResult := mrCancel; end;
end;

function SlicerDialog(Owner: TComponent; const of_: string; names, picked: TStrings): Boolean;
var
  f: TSlicerForm;
  list: TCheckListBox;
  i: Integer;
begin
  picked.Clear;
  f := TSlicerForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Slicer';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(340);
    f.ClientHeight := S_(360);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    ThemeDialog(f);
    FlatLabel(f, 'Make a slicer for these ' + of_, S_(20), S_(14));
    list := TCheckListBox.Create(f);
    list.Parent := f;
    list.SetBounds(S_(20), S_(42), S_(300), S_(262));
    list.Items.Assign(names);
    FlatButton(f, 'OK', S_(130), S_(316), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(230), S_(316), S_(90), False, mrCancel);
    Result := f.ShowModal = mrOk;
    if Result then
      for i := 0 to names.Count - 1 do
        if list.Checked[i] then picked.Add(names[i]);
    Result := Result and (picked.Count > 0);
  finally
    f.Free;
  end;
end;

end.

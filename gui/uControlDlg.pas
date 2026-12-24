unit uControlDlg;
{$mode objfpc}{$H+}
{ The window that sets up a form control: what it says, the cell it writes, where a list takes its entries. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uStyles;

const
  ControlTitles: array[ctButton..ctLabel] of string = ('Button', 'Check Box', 'Option Button', 'Drop-Down List', 'List Box',
    'Spin Button', 'Scroll Bar', 'Group Box', 'Label');

{ b.Kind says what it is; refs are shown and typed as A1 or Sheet.A1 }
function ControlDialog(Owner: TComponent; var b: TFormButton; isNew: Boolean): Boolean;

implementation

type
  TControlForm = class(TForm)
  public
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TControlForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then begin Key := 0; ModalResult := mrOk; end
  else if Key = VK_ESCAPE then begin Key := 0; ModalResult := mrCancel; end;
end;

function ControlDialog(Owner: TComponent; var b: TFormButton; isNew: Boolean): Boolean;
var
  f: TControlForm;
  y: Integer;
  eCaption, eLink, eSource, eMacro, eMin, eMax, eStep, ePage: TEdit;

  function Field(const caption, value: string): TEdit;
  begin
    FlatLabel(f, caption, S_(20), y);
    Result := FlatField(f, S_(20), y + S_(24), S_(400));
    Result.Text := value;
    Inc(y, S_(62));
  end;

begin
  f := TControlForm.CreateNew(Owner);
  try
    f.Scaled := False;
    if isNew then f.Caption := 'New ' + ControlTitles[b.Kind] else f.Caption := ControlTitles[b.Kind];
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(440);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    ThemeDialog(f);
    y := S_(14);
    eCaption := nil; eLink := nil; eSource := nil; eMin := nil; eMax := nil; eStep := nil; ePage := nil;
    if b.Kind in [ctButton, ctCheck, ctOption, ctGroup, ctLabel] then eCaption := Field('Text', b.Caption);
    if b.Kind in [ctDrop, ctList] then eSource := Field('Cells that hold the entries (A1:A9 or Lists.A1:A9)', b.Source);
    if b.Kind in [ctCheck, ctOption, ctDrop, ctList, ctSpin, ctScroll] then eLink := Field('Linked cell', b.Link);
    if b.Kind in [ctSpin, ctScroll] then
    begin
      eMin := Field('Lowest', IntToStr(b.Min));
      eMax := Field('Highest', IntToStr(b.Max));
      eStep := Field('Step of an arrow', IntToStr(b.Step));
      if b.Kind = ctScroll then ePage := Field('Step of the bar', IntToStr(b.Page));
    end;
    eMacro := Field('Macro to run when used (none: leave empty)', b.Macro);
    FlatButton(f, 'OK', S_(230), y + S_(6), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(330), y + S_(6), S_(90), False, mrCancel);
    f.ClientHeight := y + S_(56);
    if eCaption <> nil then f.ActiveControl := eCaption
    else if eSource <> nil then f.ActiveControl := eSource
    else if eLink <> nil then f.ActiveControl := eLink;
    Result := f.ShowModal = mrOk;
    if not Result then exit;
    if eCaption <> nil then b.Caption := eCaption.Text;
    if eLink <> nil then b.Link := Trim(eLink.Text);
    if eSource <> nil then b.Source := Trim(eSource.Text);
    b.Macro := Trim(eMacro.Text);
    if eMin <> nil then
    begin
      b.Min := StrToIntDef(Trim(eMin.Text), b.Min);
      b.Max := StrToIntDef(Trim(eMax.Text), b.Max);
      b.Step := StrToIntDef(Trim(eStep.Text), b.Step);
    end;
    if ePage <> nil then b.Page := StrToIntDef(Trim(ePage.Text), b.Page);
  finally
    f.Free;
  end;
end;

end.

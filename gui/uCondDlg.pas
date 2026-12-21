unit uCondDlg;
{$mode objfpc}{$H+}
{ Conditional formats: the rules of a sheet (add, change, delete) and one rule's window. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSheet, uStyles;

{ the rules of the sheet; Sel is the selection, the range a new rule starts with; True when something changed }
function CondListDialog(Owner: TComponent; sh: TSheet; const Sel: TRange): Boolean;

implementation

uses uCondFmt, uHelper, uLimits;

type
  TLook = record
    Name: string;
    Font, Back: Integer;
    Bold: Boolean;
  end;

const
  Looks: array[0..7] of TLook = (
    (Name: 'Light red fill with dark red text'; Font: $9C0006; Back: $FFC7CE; Bold: False),
    (Name: 'Yellow fill with dark yellow text'; Font: $9C5700; Back: $FFEB9C; Bold: False),
    (Name: 'Green fill with dark green text'; Font: $006100; Back: $C6EFCE; Bold: False),
    (Name: 'Light blue fill'; Font: -1; Back: $BDD7EE; Bold: False),
    (Name: 'Gray fill'; Font: -1; Back: $D9D9D9; Bold: False),
    (Name: 'Red text'; Font: $C00000; Back: -1; Bold: False),
    (Name: 'Green text'; Font: $007A33; Back: -1; Bold: False),
    (Name: 'Bold text'; Font: -1; Back: -1; Bold: True));

function RangeText(const q: TCondRule): string;
begin
  Result := ColName(q.C1) + IntToStr(q.R1);
  if (q.R2 <> q.R1) or (q.C2 <> q.C1) then Result := Result + ':' + ColName(q.C2) + IntToStr(q.R2);
end;

function RuleText(const q: TCondRule): string;
begin
  Result := RangeText(q) + '   ' + CondOpNames[q.Op];
  case q.Op of
    8, 9: ;
    10, 11: Result := Result + ' ' + q.V1 + ' and ' + q.V2;
  else
    Result := Result + ' ' + q.V1;
  end;
end;

function LookIndex(const q: TCondRule): Integer;
var
  i: Integer;
begin
  for i := 0 to High(Looks) do
    if (Looks[i].Font = q.FontColor) and (Looks[i].Back = q.BackColor) then Exit(i);
  Result := 0;
end;

type
  TRuleForm = class(TForm)
  public
    ERange, EV1, EV2: TEdit;
    Op, Look: TFlatCombo;
    Bold, Italic: TCheckBox;
    Sh: TSheet;
    Msg: TLabel;
    procedure OpChanged(Sender: TObject);
    procedure Check(Sender: TObject);
  end;

procedure TRuleForm.OpChanged(Sender: TObject);
begin
  EV1.Parent.Visible := not (Op.ItemIndex in [8, 9]);
  EV2.Parent.Visible := Op.ItemIndex in [10, 11];
end;

procedure TRuleForm.Check(Sender: TObject);
var
  g: TRange;
begin
  if not ParseRangeText(Sh, StringReplace(Trim(ERange.Text), ':', '..', []), g) then
  begin
    Msg.Caption := 'The cells must be written like A1 or A1:C5';
    Exit;
  end;
  ModalResult := mrOk;
end;

function RuleDialog(Owner: TComponent; sh: TSheet; var q: TCondRule): Boolean;
var
  f: TRuleForm;
  i: Integer;
  g: TRange;
begin
  Result := False;
  f := TRuleForm.CreateNew(Owner);
  try
    f.Sh := sh;
    f.Scaled := False;
    f.Caption := 'Conditional Format';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(520);
    f.ClientHeight := S_(400);
    ThemeDialog(f);
    FlatLabel(f, 'Cells', S_(20), S_(24));
    f.ERange := FlatField(f, S_(130), S_(18), S_(160));
    f.ERange.Text := RangeText(q);
    FlatLabel(f, 'When the cell', S_(20), S_(72));
    f.Op := TFlatCombo.Create(f);
    f.Op.Parent := f;
    f.Op.SetBounds(S_(130), S_(66), S_(370), S_(32));
    for i := 0 to High(CondOpNames) do f.Op.Items.Add(CondOpNames[i]);
    f.Op.ItemIndex := q.Op;
    f.Op.OnSelect := @f.OpChanged;
    FlatLabel(f, 'Value', S_(20), S_(120));
    f.EV1 := FlatField(f, S_(130), S_(114), S_(170));
    f.EV1.Text := q.V1;
    FlatLabel(f, 'and', S_(310), S_(120));
    f.EV2 := FlatField(f, S_(350), S_(114), S_(150));
    f.EV2.Text := q.V2;
    FlatLabel(f, 'Look', S_(20), S_(176));
    f.Look := TFlatCombo.Create(f);
    f.Look.Parent := f;
    f.Look.SetBounds(S_(130), S_(170), S_(370), S_(32));
    for i := 0 to High(Looks) do f.Look.Items.Add(Looks[i].Name);
    f.Look.ItemIndex := LookIndex(q);
    f.Bold := TCheckBox.Create(f);
    f.Bold.Parent := f;
    f.Bold.Caption := 'Bold as well';
    f.Bold.Font.Height := -S_(15);
    f.Bold.SetBounds(S_(130), S_(220), S_(180), S_(24));
    f.Bold.Checked := q.Bold and not Looks[LookIndex(q)].Bold;
    f.Italic := TCheckBox.Create(f);
    f.Italic.Parent := f;
    f.Italic.Caption := 'Italic as well';
    f.Italic.Font.Height := -S_(15);
    f.Italic.SetBounds(S_(320), S_(220), S_(180), S_(24));
    f.Italic.Checked := q.Italic;
    f.Msg := FlatLabel(f, '', S_(20), S_(280));
    FlatButton(f, 'OK', S_(310), S_(346), S_(90), True).OnClick := @f.Check;
    FlatButton(f, 'Cancel', S_(412), S_(346), S_(90), False, mrCancel);
    f.OpChanged(nil);
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      ParseRangeText(sh, StringReplace(Trim(f.ERange.Text), ':', '..', []), g);
      q := NewCondRule(g, f.Op.ItemIndex, Trim(f.EV1.Text), Trim(f.EV2.Text));
      q.FontColor := Looks[f.Look.ItemIndex].Font;
      q.BackColor := Looks[f.Look.ItemIndex].Back;
      q.Bold := Looks[f.Look.ItemIndex].Bold or f.Bold.Checked;
      q.Italic := f.Italic.Checked;
      Result := True;
    end
    else CloseFlatPopups;
  finally
    f.Free;
  end;
end;

type
  TListForm = class(TForm)
  public
    Sh: TSheet;
    Sel: TRange;
    List: TFlatListView;
    Dirty: Boolean;
    procedure Fill;
    procedure DoAdd(Sender: TObject);
    procedure DoEdit(Sender: TObject);
    procedure DoDelete(Sender: TObject);
    procedure DoUp(Sender: TObject);
  end;

procedure TListForm.Fill;
var
  i, keep: Integer;
begin
  keep := List.ItemIndex;
  List.Clear;
  for i := 0 to Sh.Layout.CondCount - 1 do List.Add(RuleText(Sh.Layout.Cond(i)));
  if List.Count > 0 then List.ItemIndex := Max(0, Min(keep, List.Count - 1));
end;

procedure TListForm.DoAdd(Sender: TObject);
var
  q: TCondRule;
begin
  q := NewCondRule(Sel, 4, '', '');
  q.BackColor := Looks[0].Back;
  q.FontColor := Looks[0].Font;
  if RuleDialog(Self, Sh, q) then
  begin
    Sh.Layout.AddCond(q);
    Dirty := True;
    Fill;
    List.ItemIndex := List.Count - 1;
  end;
end;

procedure TListForm.DoEdit(Sender: TObject);
var
  q: TCondRule;
begin
  if (List.ItemIndex < 0) or (List.ItemIndex >= Sh.Layout.CondCount) then Exit;
  q := Sh.Layout.Cond(List.ItemIndex);
  if RuleDialog(Self, Sh, q) then
  begin
    Sh.Layout.SetCond(List.ItemIndex, q);
    Dirty := True;
    Fill;
  end;
end;

procedure TListForm.DoDelete(Sender: TObject);
begin
  if (List.ItemIndex < 0) or (List.ItemIndex >= Sh.Layout.CondCount) then Exit;
  Sh.Layout.DeleteCond(List.ItemIndex);
  Dirty := True;
  Fill;
end;

procedure TListForm.DoUp(Sender: TObject);
var
  i: Integer;
  a, b: TCondRule;
begin
  i := List.ItemIndex;
  if (i <= 0) or (i >= Sh.Layout.CondCount) then Exit;
  a := Sh.Layout.Cond(i - 1);
  b := Sh.Layout.Cond(i);
  Sh.Layout.SetCond(i - 1, b);
  Sh.Layout.SetCond(i, a);
  Dirty := True;
  Fill;
  List.ItemIndex := i - 1;
end;

function CondListDialog(Owner: TComponent; sh: TSheet; const Sel: TRange): Boolean;
var
  f: TListForm;
begin
  f := TListForm.CreateNew(Owner);
  try
    f.Sh := sh;
    f.Sel := Sel;
    f.Scaled := False;
    f.Caption := 'Conditional Formats';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(600);
    f.ClientHeight := S_(420);
    ThemeDialog(f);
    FlatLabel(f, 'Rules of this sheet (the first one that fits a cell is used)', S_(20), S_(14));
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(44), S_(560), S_(250));
    FlatButton(f, 'Add...', S_(20), S_(310), S_(90), True).OnClick := @f.DoAdd;
    FlatButton(f, 'Edit...', S_(118), S_(310), S_(90), False).OnClick := @f.DoEdit;
    FlatButton(f, 'Delete', S_(216), S_(310), S_(90), False).OnClick := @f.DoDelete;
    FlatButton(f, 'Move Up', S_(314), S_(310), S_(100), False).OnClick := @f.DoUp;
    FlatButton(f, 'Close', S_(490), S_(366), S_(90), False, mrCancel);
    f.Fill;
    f.ShowModal;
    CloseFlatPopups;
    Result := f.Dirty;
  finally
    f.Free;
  end;
end;

end.

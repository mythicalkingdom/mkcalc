unit uValDlg;
{$mode objfpc}{$H+}
{ Data validation (what a cell accepts) and notes: their windows. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSheet, uStyles;

{ the rule for the cells Sel: Rule holds the one to start with; True with Remove = False when OK was pressed (Rule is the answer),
  True with Remove = True when the rule is to be taken away }
function ValidationDialog(Owner: TComponent; sh: TSheet; const Sel: TRange; HasRule: Boolean; var Rule: TValRule; out Remove: Boolean): Boolean;

{ the note of a cell: Text is what it says; True with Text = '' when it is to be deleted }
function NoteDialog(Owner: TComponent; const Cell: string; var Text: string): Boolean;

implementation

uses Math, uValidate, uLimits, uFormula;

type
  TValForm = class(TForm)
  public
    ERange, EV1, EV2, ETitle, EInTitle: TEdit;
    MMsg, MIn: TMemo;
    Kind, Op, Style: TFlatCombo;
    Blank: TCheckBox;
    Sh: TSheet;
    Msg, L1, LAnd: TLabel;
    procedure KindChanged(Sender: TObject);
    procedure Check(Sender: TObject);
  end;

procedure TValForm.KindChanged(Sender: TObject);
var
  isList, any: Boolean;
begin
  isList := Kind.ItemIndex = 2;
  any := Kind.ItemIndex = 5;
  Op.Visible := not (isList or any);
  EV1.Parent.Visible := not any;
  L1.Visible := not any;
  Blank.Visible := not any;
  EV2.Parent.Visible := (not (isList or any)) and (Op.ItemIndex in [0, 1]);
  LAnd.Visible := EV2.Parent.Visible;
  if isList then L1.Caption := 'Items (a,b,c) or cells (A1:A9)'
  else if Kind.ItemIndex = 4 then L1.Caption := 'Date (2026-12-31)'
  else L1.Caption := 'Value';
end;

procedure TValForm.Check(Sender: TObject);
var
  g: TRange;
  d: Double;
begin
  Msg.Caption := '';
  if not ParseRangeText(Sh, StringReplace(Trim(ERange.Text), ':', '..', []), g) then
  begin
    Msg.Caption := 'The cells must be written like A1 or A1:C5';
    Exit;
  end;
  if Kind.ItemIndex = 5 then
  begin
    if (Trim(EInTitle.Text) = '') and (Trim(MIn.Text) = '') then
    begin
      Msg.Caption := 'Write the message to show when the cell is selected';
      Exit;
    end;
  end
  else if Kind.ItemIndex = 4 then
  begin
    if not ValDate(EV1.Text, d) then begin Msg.Caption := 'The date must be written like 2026-12-31'; Exit; end;
    if (Op.ItemIndex in [0, 1]) and not ValDate(EV2.Text, d) then begin Msg.Caption := 'The second date must be written like 2026-12-31'; Exit; end;
  end
  else if Kind.ItemIndex <> 2 then
  begin
    if not IsNumberLiteral(Trim(EV1.Text), d) then begin Msg.Caption := 'The value must be a number'; Exit; end;
    if (Op.ItemIndex in [0, 1]) and not IsNumberLiteral(Trim(EV2.Text), d) then begin Msg.Caption := 'The second value must be a number'; Exit; end;
  end
  else if Trim(EV1.Text) = '' then begin Msg.Caption := 'Give the items of the list'; Exit; end;
  ModalResult := mrOk;
end;

function ValidationDialog(Owner: TComponent; sh: TSheet; const Sel: TRange; HasRule: Boolean; var Rule: TValRule; out Remove: Boolean): Boolean;
var
  f: TValForm;
  i: Integer;
  g: TRange;
begin
  Result := False;
  Remove := False;
  f := TValForm.CreateNew(Owner);
  try
    f.Sh := sh;
    f.Scaled := False;
    f.Caption := 'Data Validation';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(540);
    f.ClientHeight := S_(676);
    ThemeDialog(f);
    FlatLabel(f, 'Cells', S_(20), S_(24));
    f.ERange := FlatField(f, S_(150), S_(18), S_(160));
    f.ERange.Text := ColName(Rule.C1) + IntToStr(Rule.R1);
    if (Rule.R2 <> Rule.R1) or (Rule.C2 <> Rule.C1) then f.ERange.Text := f.ERange.Text + ':' + ColName(Rule.C2) + IntToStr(Rule.R2);
    FlatLabel(f, 'Allow', S_(20), S_(72));
    f.Kind := TFlatCombo.Create(f);
    f.Kind.Parent := f;
    f.Kind.SetBounds(S_(150), S_(66), S_(200), S_(32));
    for i := 0 to High(ValKindNames) do f.Kind.Items.Add(ValKindNames[i]);
    f.Kind.ItemIndex := Rule.Kind;
    f.Kind.OnSelect := @f.KindChanged;
    f.Op := TFlatCombo.Create(f);
    f.Op.Parent := f;
    f.Op.SetBounds(S_(150), S_(110), S_(260), S_(32));
    for i := 0 to High(ValOpNames) do f.Op.Items.Add(ValOpNames[i]);
    f.Op.ItemIndex := Rule.Op;
    f.Op.OnSelect := @f.KindChanged;
    f.L1 := FlatLabel(f, 'Value', S_(20), S_(162));
    f.EV1 := FlatField(f, S_(150), S_(156), S_(200));
    f.EV1.Text := Rule.V1;
    f.LAnd := FlatLabel(f, 'and', S_(362), S_(162));
    f.EV2 := FlatField(f, S_(396), S_(156), S_(124));
    f.EV2.Text := Rule.V2;
    f.Blank := TCheckBox.Create(f);
    f.Blank.Parent := f;
    f.Blank.Caption := 'Ignore blank cells';
    f.Blank.Font.Height := -S_(15);
    f.Blank.SetBounds(S_(150), S_(204), S_(260), S_(24));
    f.Blank.Checked := Rule.AllowBlank;
    FlatLabel(f, 'When it is not accepted', S_(20), S_(250));
    FlatLabel(f, 'Show', S_(20), S_(290));
    f.Style := TFlatCombo.Create(f);
    f.Style.Parent := f;
    f.Style.SetBounds(S_(150), S_(284), S_(200), S_(32));
    for i := 0 to High(ValStyleNames) do f.Style.Items.Add(ValStyleNames[i]);
    f.Style.ItemIndex := Rule.Style;
    FlatLabel(f, 'Title', S_(20), S_(338));
    f.ETitle := FlatField(f, S_(150), S_(332), S_(370));
    f.ETitle.Text := Rule.Title;
    FlatLabel(f, 'Message', S_(20), S_(384));
    f.MMsg := TMemo.Create(f);
    f.MMsg.Parent := f;
    f.MMsg.SetBounds(S_(150), S_(378), S_(370), S_(66));
    f.MMsg.Font.Height := -S_(15);
    f.MMsg.Text := Rule.Msg;
    FlatLabel(f, 'When the cell is selected, show', S_(20), S_(458));
    FlatLabel(f, 'Title', S_(20), S_(498));
    f.EInTitle := FlatField(f, S_(150), S_(492), S_(370));
    f.EInTitle.Text := Rule.InTitle;
    FlatLabel(f, 'Message', S_(20), S_(544));
    f.MIn := TMemo.Create(f);
    f.MIn.Parent := f;
    f.MIn.SetBounds(S_(150), S_(538), S_(370), S_(66));
    f.MIn.Font.Height := -S_(15);
    f.MIn.Text := Rule.InMsg;
    f.Msg := FlatLabel(f, '', S_(20), S_(612));
    FlatButton(f, 'Remove', S_(20), S_(630), S_(90), False, mrYes);
    FlatButton(f, 'OK', S_(330), S_(630), S_(90), True).OnClick := @f.Check;
    FlatButton(f, 'Cancel', S_(430), S_(630), S_(90), False, mrCancel);
    if not HasRule then f.Msg.Caption := '';
    f.KindChanged(nil);
    case f.ShowModal of
      mrOk:
        begin
          CloseFlatPopups;
          ParseRangeText(sh, StringReplace(Trim(f.ERange.Text), ':', '..', []), g);
          Rule := NewValRule(g, f.Kind.ItemIndex, f.Op.ItemIndex, Trim(f.EV1.Text), Trim(f.EV2.Text));
          if f.Kind.ItemIndex in [2, 5] then Rule.Op := 0;
          if f.Kind.ItemIndex = 5 then begin Rule.V1 := ''; Rule.V2 := ''; end;
          Rule.InTitle := Trim(f.EInTitle.Text);
          Rule.InMsg := Trim(f.MIn.Text);
          Rule.AllowBlank := f.Blank.Checked;
          Rule.Style := f.Style.ItemIndex;
          Rule.Title := Trim(f.ETitle.Text);
          Rule.Msg := Trim(f.MMsg.Text);
          Result := True;
        end;
      mrYes:
        begin
          CloseFlatPopups;
          Remove := True;
          Result := True;
        end;
    else
      CloseFlatPopups;
    end;
  finally
    f.Free;
  end;
end;

function NoteDialog(Owner: TComponent; const Cell: string; var Text: string): Boolean;
var
  f: TForm;
  m: TMemo;
begin
  Result := False;
  f := TForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Note';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(480);
    f.ClientHeight := S_(300);
    ThemeDialog(f);
    FlatLabel(f, 'Note for ' + Cell, S_(20), S_(16));
    m := TMemo.Create(f);
    m.Parent := f;
    m.SetBounds(S_(20), S_(46), S_(440), S_(170));
    m.Font.Height := -S_(15);
    m.Text := Text;
    FlatButton(f, 'Delete Note', S_(20), S_(244), S_(120), False, mrYes);
    FlatButton(f, 'OK', S_(270), S_(244), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(370), S_(244), S_(90), False, mrCancel);
    f.ActiveControl := m;
    case f.ShowModal of
      mrOk:
        begin
          CloseFlatPopups;
          Text := Trim(m.Text);
          Result := True;
        end;
      mrYes:
        begin
          CloseFlatPopups;
          Text := '';
          Result := True;
        end;
    else
      CloseFlatPopups;
    end;
  finally
    f.Free;
  end;
end;

end.

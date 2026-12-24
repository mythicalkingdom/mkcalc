unit uCondDlg;
{$mode objfpc}{$H+}
{ Conditional formats: the rules of a sheet (add, change, delete) and one rule's window. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSheet, uStyles;

{ the rules of the sheet; Sel is the selection, the range a new rule starts with; True when something changed }
function CondListDialog(Owner: TComponent; sh: TSheet; const Sel: TRange): Boolean;

implementation

uses uCondFmt, uHelper, uLimits, uFormula, uMacroDlg;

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

type
  TChoice = record
    Name: string;
    Low, Mid, High: Integer;
  end;

const
  Scales: array[0..4] of TChoice = (
    (Name: 'Red (low) - yellow - green (high)'; Low: $F8696B; Mid: $FFEB84; High: $63BE7B),
    (Name: 'Green (low) - yellow - red (high)'; Low: $63BE7B; Mid: $FFEB84; High: $F8696B),
    (Name: 'White (low) - green (high)'; Low: $FFFFFF; Mid: -1; High: $63BE7B),
    (Name: 'White (low) - red (high)'; Low: $FFFFFF; Mid: -1; High: $F8696B),
    (Name: 'White (low) - blue (high)'; Low: $FFFFFF; Mid: -1; High: $5A8AC6));
  Bars: array[0..3] of TChoice = (
    (Name: 'Blue bar'; Low: $638EC6; Mid: -1; High: -1),
    (Name: 'Green bar'; Low: $63BE7B; Mid: -1; High: -1),
    (Name: 'Red bar'; Low: $F8696B; Mid: -1; High: -1),
    (Name: 'Orange bar'; Low: $FFB628; Mid: -1; High: -1));
  IconNames: array[0..16] of string = ('Three arrows', 'Three traffic lights', 'Three marks in circles', 'Three flags',
    'Three grey arrows', 'Three traffic lights with a rim', 'Three signs', 'Cross, exclamation, tick', 'Four arrows',
    'Four grey arrows', 'Four circles, red to black', 'Four ratings', 'Four traffic lights', 'Five arrows', 'Five grey arrows',
    'Five ratings', 'Five quarters');
  { the order the choices are listed in; the last three show something for any number }
  ComboOps: array[0..23] of Integer = (0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 23, 17, 18, 19, 20, 21, 22, 14, 15, 16);

function RangeText(const q: TCondRule): string;
begin
  Result := ColName(q.C1) + IntToStr(q.R1);
  if (q.R2 <> q.R1) or (q.C2 <> q.C1) then Result := Result + ':' + ColName(q.C2) + IntToStr(q.R2);
end;

function RuleText(const q: TCondRule): string;
var
  i: Integer;
begin
  if IsVisualOp(q.Op) or (q.Op = coPeriod) then
  begin
    if q.Op = coPeriod then
    begin
      for i := 0 to High(CondPeriods) do
        if CondPeriods[i] = q.V1 then exit(RangeText(q) + '   date is ' + CondPeriodNames[i]);
    end;
    case q.Op of
      coScale: Result := RangeText(q) + '   colour scale';
      coBar: Result := RangeText(q) + '   data bars';
    else
      Result := RangeText(q) + '   icons: ' + LowerCase(IconNames[q.IconSet]);
    end;
    if q.Stops <> '' then Result := Result + ' (own thresholds)';
    Exit;
  end;
  Result := RangeText(q) + '   ' + CondOpNames[q.Op];
  case q.Op of
    8, 9, coDuplicate, coUnique: ;
    coAbove, coBelow:
      begin
        if q.V2 = '=' then Result := Result + ' or equal to it';
        if q.V1 <> '' then Result := Result + ' by ' + q.V1 + ' standard deviations';
      end;
    coTop, coBottom: Result := Result + ' ' + q.V1 + q.V2;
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
    Op, Look, Style, Period: TFlatCombo;
    LValue, LAnd, LLook: TLabel;
    StyleKind: Integer;           { which list Style holds: the rule type }
    Bold, Italic: TCheckBox;
    Sh: TSheet;
    Msg: TLabel;
    Kept: TCondRule;              { the rule being edited }
    function Chosen: Integer;     { the condition of the choice }
    procedure OpChanged(Sender: TObject);
    procedure Check(Sender: TObject);
  end;

function TRuleForm.Chosen: Integer;
begin
  Result := ComboOps[Max(0, Op.ItemIndex)];
end;

{ whether a rule's colours are none of the ones offered }
function OwnColours(const q: TCondRule): Boolean;
var
  i: Integer;
begin
  Result := False;
  case q.Op of
    coScale:
      begin
        for i := 0 to High(Scales) do
          if (Scales[i].Low = q.Low) and (Scales[i].Mid = q.Mid) and (Scales[i].High = q.High) then exit;
        Result := True;
      end;
    coBar:
      begin
        for i := 0 to High(Bars) do
          if Bars[i].Low = q.Low then exit;
        Result := True;
      end;
  end;
end;

procedure TRuleForm.OpChanged(Sender: TObject);
var
  visual: Boolean;
  i: Integer;
begin
  visual := IsVisualOp(Chosen);
  EV1.Parent.Visible := not (visual or (Chosen in [8, 9, coDuplicate, coUnique, coPeriod]));
  Period.Visible := Chosen = coPeriod;
  LValue.Visible := EV1.Parent.Visible;
  if Chosen = coFormula then LValue.Caption := 'Formula'
  else if Chosen in [coTop, coBottom] then LValue.Caption := 'How many'
  else if Chosen in [coAbove, coBelow] then LValue.Caption := 'Deviations'
  else LValue.Caption := 'Value';
  LValue.Visible := LValue.Visible or (Chosen = coPeriod);
  if Chosen = coPeriod then LValue.Caption := 'Period';
  if Chosen = coFormula then EV1.Parent.Width := S_(370) else EV1.Parent.Width := S_(170);
  EV2.Parent.Visible := Chosen in [10, 11];
  LAnd.Visible := EV2.Parent.Visible;
  Look.Visible := not visual;
  Bold.Visible := not visual;
  Italic.Visible := not visual;
  Style.Visible := visual;
  if visual then LLook.Caption := 'Show' else LLook.Caption := 'Look';
  if visual and (StyleKind <> Chosen) then
  begin
    StyleKind := Chosen;
    Style.Items.Clear;
    case Chosen of
      coScale: for i := 0 to High(Scales) do Style.Items.Add(Scales[i].Name);
      coBar: for i := 0 to High(Bars) do Style.Items.Add(Bars[i].Name);
    else
      for i := 0 to High(IconNames) do Style.Items.Add(IconNames[i]);
    end;
    Style.ItemIndex := 0;
    { colours from another program stay unless one of ours is chosen }
    if (Kept.Op = Chosen) and OwnColours(Kept) then
    begin
      Style.Items.Add('Its own colours');
      Style.ItemIndex := Style.Items.Count - 1;
    end;
  end;
  if Chosen = coFormula then Msg.Caption := 'Written for the first cell, for example =$B2>100'
  else if Chosen in [coTop, coBottom] then Msg.Caption := 'A count such as 10, or a percentage such as 10%'
  else if Chosen in [coAbove, coBelow] then Msg.Caption := 'Standard deviations from the average, or nothing'
  else if visual and (Kept.Op = Chosen) and (Kept.Stops <> '') then Msg.Caption := 'Its own thresholds are kept'
  else Msg.Caption := '';
end;

procedure TRuleForm.Check(Sender: TObject);
var
  g: TRange;
  f: TFormula;
  s: string;
  epos, n: Integer;
begin
  if Chosen in [coTop, coBottom] then
  begin
    s := Trim(EV1.Text);
    if Copy(s, Length(s), 1) = '%' then SetLength(s, Length(s) - 1);
    n := StrToIntDef(Trim(s), 0);
    if (n < 1) or ((Pos('%', EV1.Text) > 0) and (n > 100)) then
    begin
      Msg.Caption := 'Write a whole number such as 10, or a percentage up to 100%';
      Exit;
    end;
  end;
  if (Chosen in [coAbove, coBelow]) and (Trim(EV1.Text) <> '') and ((StrToIntDef(Trim(EV1.Text), 0) < 1) or (StrToIntDef(Trim(EV1.Text), 0) > 3)) then
  begin
    Msg.Caption := 'Write 1, 2 or 3, or leave it empty';
    Exit;
  end;
  if Chosen = coFormula then
  begin
    s := Trim(EV1.Text);
    if Copy(s, 1, 1) <> '=' then s := '=' + s;
    if not CompileFormula(s, f, epos) then
    begin
      Msg.Caption := 'That is not a formula this program can read';
      Exit;
    end;
    f.Free;
  end;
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
  if q.Op = coKept then
  begin
    MessageForm(Owner, 'Conditional Formatting', 'This rule comes from the Excel file and cannot be shown or changed here.' +
      LineEnding + 'It is saved back to .xlsx as it was; it can be removed.', ['OK']);
    Exit(False);
  end;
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
    for i := 0 to High(ComboOps) do
      if IsVisualOp(ComboOps[i]) then f.Op.Items.Add('any number: ' + CondOpNames[ComboOps[i]])
      else f.Op.Items.Add(CondOpNames[ComboOps[i]]);
    for i := 0 to High(ComboOps) do
      if ComboOps[i] = q.Op then f.Op.ItemIndex := i;
    f.Kept := q;
    f.Op.OnSelect := @f.OpChanged;
    f.LValue := FlatLabel(f, 'Value', S_(20), S_(120));
    f.EV1 := FlatField(f, S_(130), S_(114), S_(170));
    if IsVisualOp(q.Op) then f.EV1.Text := ''
    else if q.Op in [coTop, coBottom] then f.EV1.Text := q.V1 + q.V2
    else f.EV1.Text := q.V1;
    f.LAnd := FlatLabel(f, 'and', S_(310), S_(120));
    f.EV2 := FlatField(f, S_(350), S_(114), S_(150));
    f.EV2.Text := q.V2;
    f.LLook := FlatLabel(f, 'Look', S_(20), S_(176));
    f.Look := TFlatCombo.Create(f);
    f.Look.Parent := f;
    f.Look.SetBounds(S_(130), S_(170), S_(370), S_(32));
    for i := 0 to High(Looks) do f.Look.Items.Add(Looks[i].Name);
    if IsVisualOp(q.Op) then f.Look.ItemIndex := 0 else f.Look.ItemIndex := LookIndex(q);   { a scale or sign has no look of its own }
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
    f.Period := TFlatCombo.Create(f);
    f.Period.Parent := f;
    f.Period.SetBounds(S_(130), S_(114), S_(220), S_(32));
    for i := 0 to High(CondPeriodNames) do f.Period.Items.Add(CondPeriodNames[i]);
    f.Period.ItemIndex := 0;
    if q.Op = coPeriod then
      for i := 0 to High(CondPeriods) do
        if CondPeriods[i] = q.V1 then f.Period.ItemIndex := i;
    f.Style := TFlatCombo.Create(f);
    f.Style.Parent := f;
    f.Style.SetBounds(S_(130), S_(170), S_(370), S_(32));
    f.Msg := FlatLabel(f, '', S_(20), S_(280));
    FlatButton(f, 'OK', S_(310), S_(346), S_(90), True).OnClick := @f.Check;
    FlatButton(f, 'Cancel', S_(412), S_(346), S_(90), False, mrCancel);
    f.StyleKind := -1;
    f.OpChanged(nil);
    { the choice a rule being edited has }
    case q.Op of
      coScale: for i := 0 to High(Scales) do
          if (Scales[i].Low = q.Low) and (Scales[i].Mid = q.Mid) and (Scales[i].High = q.High) then f.Style.ItemIndex := i;
      coBar: for i := 0 to High(Bars) do
          if Bars[i].Low = q.Low then f.Style.ItemIndex := i;
      coIcons: f.Style.ItemIndex := q.IconSet;
    end;
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      ParseRangeText(sh, StringReplace(Trim(f.ERange.Text), ':', '..', []), g);
      q := NewCondRule(g, f.Chosen, Trim(f.EV1.Text), Trim(f.EV2.Text));
      if not IsVisualOp(q.Op) then
      begin
        if q.Op in [coTop, coBottom] then
        begin
          if Pos('%', q.V1) > 0 then q.V2 := '%' else q.V2 := '';
          q.V1 := Trim(StringReplace(q.V1, '%', '', []));
        end
        else if q.Op in [coAbove, coBelow] then
        begin
          if f.Kept.Op in [coAbove, coBelow] then q.V2 := f.Kept.V2 else q.V2 := '';     { "or equal", from a file }
        end
        else if q.Op in [coDuplicate, coUnique] then begin q.V1 := ''; q.V2 := ''; end
        else if q.Op = coPeriod then begin q.V1 := CondPeriods[f.Period.ItemIndex]; q.V2 := ''; end;
        if (q.Op = coFormula) and (Copy(q.V1, 1, 1) <> '=') then q.V1 := '=' + q.V1;
        q.FontColor := Looks[f.Look.ItemIndex].Font;
        q.BackColor := Looks[f.Look.ItemIndex].Back;
        q.Bold := Looks[f.Look.ItemIndex].Bold or f.Bold.Checked;
        q.Italic := f.Italic.Checked;
      end
      else
      begin
        q.V1 := '';
        q.V2 := '';
        if f.Kept.Op = q.Op then
        begin
          q.Stops := f.Kept.Stops;
          q.Reverse := f.Kept.Reverse;
          q.HideValue := f.Kept.HideValue;
        end;
        if (q.Op = coIcons) and (IconCount(f.Style.ItemIndex) <> IconCount(f.Kept.IconSet)) then q.Stops := '';
        case q.Op of
          coScale:
            begin
              if f.Kept.Op = coScale then q.V1 := f.Kept.V1;     { where the middle colour is }
              if f.Style.ItemIndex <= High(Scales) then
              begin
                q.Low := Scales[f.Style.ItemIndex].Low;
                q.Mid := Scales[f.Style.ItemIndex].Mid;
                q.High := Scales[f.Style.ItemIndex].High;
              end
              else
              begin
                q.Low := f.Kept.Low; q.Mid := f.Kept.Mid; q.High := f.Kept.High;
              end;
            end;
          coBar: if f.Style.ItemIndex <= High(Bars) then q.Low := Bars[f.Style.ItemIndex].Low else q.Low := f.Kept.Low;
        else
          q.IconSet := f.Style.ItemIndex;
        end;
      end;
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

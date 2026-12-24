unit uPivotDlg;
{$mode objfpc}{$H+}
{ The Pivot Table window: the data, which of its columns go to Rows, Columns, Values and Filters, and a preview. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, ExtCtrls, Grids, CheckLst, Dialogs, uTheme, uFlat,
  uSheet, uWorkbook, uStyles, uPivot, uNumFmt, uWhatIf;

{ def is the table to start with (home: the sheet it is on, or the one the window was opened from).  True with def
  changed when OK was pressed; newSheet: it goes on a sheet of its own (not offered when editing). }
function PivotDialog(Owner: TComponent; book: TWorkbook; home: Integer; var def: TPivotDef; var newSheet: Boolean;
  editing: Boolean): Boolean;
{ "Sheet.A1:D20" for a block, and back; False when it is none }
function PivotRangeText(book: TWorkbook; sheet, r1, c1, r2, c2: Integer): string;
function PivotParseRange(book: TWorkbook; home: Integer; const s: string; out sheet, r1, c1, r2, c2: Integer): Boolean;

implementation

uses LCLType, uLimits, uFormula, uFilter;

const
  { the choices after the date ways }
  SpanDays = 7;
  SpanNumbers = 8;

const
  Rows_ = 0;
  Cols_ = 1;
  Vals_ = 2;
  Filts_ = 3;

const
  { the ways to group dates, as sets of the parts }
  DateWays: array[0..6] of record Cap: string; Y, Q, M: Boolean; end = (
    (Cap: 'Each date'; Y: False; Q: False; M: False), (Cap: 'Years'; Y: True; Q: False; M: False),
    (Cap: 'Quarters'; Y: False; Q: True; M: False), (Cap: 'Months'; Y: False; Q: False; M: True),
    (Cap: 'Years, quarters'; Y: True; Q: True; M: False), (Cap: 'Years, months'; Y: True; Q: False; M: True),
    (Cap: 'All three'; Y: True; Q: True; M: True));

  { the choices of the filter window, after "no filter" }
  LabelWays: array[0..13] of record Cap: string; Op: TPivotOp; end = (
    (Cap: 'equals'; Op: poEquals), (Cap: 'does not equal'; Op: poNotEquals), (Cap: 'begins with'; Op: poBegins),
    (Cap: 'does not begin with'; Op: poNotBegins), (Cap: 'ends with'; Op: poEnds), (Cap: 'does not end with'; Op: poNotEnds),
    (Cap: 'contains'; Op: poContains), (Cap: 'does not contain'; Op: poNotContains), (Cap: 'comes after'; Op: poGreater),
    (Cap: 'is that or after'; Op: poGreaterEq), (Cap: 'comes before'; Op: poLess), (Cap: 'is that or before'; Op: poLessEq),
    (Cap: 'is between'; Op: poBetween), (Cap: 'is not between'; Op: poNotBetween));
  ValueWays: array[0..9] of record Cap: string; Op: TPivotOp; end = (
    (Cap: 'equals'; Op: poEquals), (Cap: 'does not equal'; Op: poNotEquals), (Cap: 'is greater than'; Op: poGreater),
    (Cap: 'is at least'; Op: poGreaterEq), (Cap: 'is less than'; Op: poLess), (Cap: 'is at most'; Op: poLessEq),
    (Cap: 'is between'; Op: poBetween), (Cap: 'is not between'; Op: poNotBetween), (Cap: 'the largest, how many:'; Op: poTop),
    (Cap: 'the smallest, how many:'; Op: poBottom));

type
  TCalcForm = class(TForm)
  public
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

  TPivotForm = class(TForm)
  public
    Book: TWorkbook;
    Home: Integer;
    Def: TPivotDef;
    Editing, Filling: Boolean;
    EData, ECell: TEdit;
    CWhere, CFunc, CShow, COrder, CDates: TFlatCombo;
    Axis: Integer;                { Rows_ or Cols_: where a date field was last picked }
    BZero: TCheckBox;
    Fields: TFlatListView;
    Boxes: array[0..3] of TFlatListView;
    Grid: TStringGrid;
    Msg: TLabel;
    Timer: TTimer;
    function ReadData: Boolean;
    procedure FillFields;
    procedure FillBoxes;
    procedure DataChanged(Sender: TObject);
    procedure Later(Sender: TObject);
    procedure Preview;
    procedure AddTo(Sender: TObject);
    procedure Calculated(Sender: TObject);
    function Columns: TStringArray;
    procedure ValueChoices(i: Integer);
    procedure RemoveFrom(Sender: TObject);
    procedure MoveUp(Sender: TObject);
    procedure ValuePicked(Sender: TObject);
    procedure FuncPicked(Sender: TObject);
    procedure ShowPicked(Sender: TObject);
    procedure Items(Sender: TObject);
    procedure FilterField(Sender: TObject);
    procedure PruneConds;
    procedure WherePicked(Sender: TObject);
    procedure ChoicePicked(Sender: TObject);
    procedure RowPicked(Sender: TObject);
    procedure ColPicked(Sender: TObject);
    procedure DatesPicked(Sender: TObject);
    function AskSpan(const base: string; days: Boolean; out spanned: string): Boolean;
    procedure ShowDates;
    procedure Done(Sender: TObject);
  end;

function PivotRangeText(book: TWorkbook; sheet, r1, c1, r2, c2: Integer): string;
var
  n: string;
begin
  n := book.Names[sheet];
  if (Pos(' ', n) > 0) or (Pos('.', n) > 0) or (Pos('''', n) > 0) then n := '''' + StringReplace(n, '''', '''''', [rfReplaceAll]) + '''';
  Result := n + '.' + ColName(c1) + IntToStr(r1) + ':' + ColName(c2) + IntToStr(r2);
end;

function PivotParseRange(book: TWorkbook; home: Integer; const s: string; out sheet, r1, c1, r2, c2: Integer): Boolean;
var
  t, a, b, n: string;
  p, i: Integer;
  g: TRange;
begin
  Result := False;
  sheet := home;
  t := StringReplace(Trim(s), '..', ':', []);
  p := Pos(':', t);
  if p = 0 then exit;
  a := Copy(t, 1, p - 1);
  b := Copy(t, p + 1, MaxInt);
  p := Length(a);
  while (p > 0) and not (a[p] in ['.', '!']) do Dec(p);
  if p > 0 then
  begin
    n := Copy(a, 1, p - 1);
    a := Copy(a, p + 1, MaxInt);
    if (Length(n) >= 2) and (n[1] = '''') and (n[Length(n)] = '''') then
      n := StringReplace(Copy(n, 2, Length(n) - 2), '''''', '''', [rfReplaceAll]);
    sheet := -1;
    for i := 0 to book.Count - 1 do
      if SameText(book.Names[i], n) then sheet := i;
    if sheet < 0 then exit;
  end;
  if not ParseRangeText(book[sheet], StringReplace(a, '$', '', [rfReplaceAll]) + '..' + StringReplace(b, '$', '', [rfReplaceAll]), g) then exit;
  r1 := g.R1; c1 := g.C1; r2 := g.R2; c2 := g.C2;
  Result := r2 > r1;
end;

procedure TCalcForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then begin Key := 0; ModalResult := mrOk; end
  else if Key = VK_ESCAPE then begin Key := 0; ModalResult := mrCancel; end;
end;

function TPivotForm.ReadData: Boolean;
var
  s, r1, c1, r2, c2: Integer;
begin
  Result := PivotParseRange(Book, Home, EData.Text, s, r1, c1, r2, c2) and (c2 - c1 < 200);
  if Result then
  begin
    Def.SourceSheet := Book[s].SheetId;
    Def.SR1 := r1; Def.SC1 := c1; Def.SR2 := r2; Def.SC2 := c2;
  end
  else Def.SourceSheet := 0;
end;

procedure TPivotForm.FillFields;
var
  s: string;
  i: Integer;
begin
  Fields.Clear;
  if Def.SourceSheet = 0 then exit;
  for s in Columns do Fields.Add(s);
  { the calculated fields come after the columns of the data }
  for i := 0 to High(Def.Calcs) do Fields.Add(Def.Calcs[i].Name);
  if Fields.Count > 0 then Fields.ItemIndex := 0;
end;

function TPivotForm.Columns: TStringArray;
begin
  Result := PivotFieldNames(Book.ById(Def.SourceSheet), Def.SR1, Def.SC1, Def.SR2, Def.SC2);
end;

{ the total and the showing of value i; a calculated field is worked from totals, so it has no kind of total }
procedure TPivotForm.ValueChoices(i: Integer);
begin
  if (i < 0) or (i > High(Def.Values)) then exit;
  CFunc.ItemIndex := Ord(Def.Values[i].Func);
  CFunc.Enabled := PivotCalcIndex(Def, Def.Values[i].Field) < 0;
  if CShow <> nil then CShow.ItemIndex := Ord(Def.Values[i].Show);
end;

{ a new calculated field, or the one picked among the fields }
procedure TPivotForm.Calculated(Sender: TObject);
var
  f: TCalcForm;
  EName, EFormula: TEdit;
  names: TStringArray;
  called, formula, err: string;
  old, i, n: Integer;
begin
  if Timer.Enabled then Later(nil);
  if Def.SourceSheet = 0 then begin Msg.Caption := 'Give the data first.'; exit; end;
  names := Columns;
  old := Fields.ItemIndex - Length(names);
  if (old < 0) or (old > High(Def.Calcs)) then old := -1;
  f := TCalcForm.CreateNew(Self);
  try
    f.Scaled := False;
    f.Caption := 'Calculated Field';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(460);
    f.ClientHeight := S_(230);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    ThemeDialog(f);
    FlatLabel(f, 'Name', S_(20), S_(14));
    EName := FlatField(f, S_(20), S_(38), S_(420));
    FlatLabel(f, 'Formula on the totals of the fields, such as Qty*''Unit Price''', S_(20), S_(80));
    EFormula := FlatField(f, S_(20), S_(104), S_(420));
    if old >= 0 then
    begin
      EName.Text := Def.Calcs[old].Name;
      EFormula.Text := Def.Calcs[old].Formula;
      FlatLabel(f, 'Empty the formula to remove the field.', S_(20), S_(144));
    end;
    FlatButton(f, 'OK', S_(250), S_(180), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(350), S_(180), S_(90), False, mrCancel);
    if old >= 0 then f.ActiveControl := EFormula else f.ActiveControl := EName;
    if f.ShowModal <> mrOk then exit;
    called := Trim(EName.Text);
    formula := Trim(EFormula.Text);
  finally
    f.Free;
  end;
  if Copy(formula, 1, 1) = '=' then Delete(formula, 1, 1);
  Def.Calcs := Copy(Def.Calcs);
  if (old >= 0) and (formula = '') then
  begin
    { gone, with its values }
    n := 0;
    for i := 0 to High(Def.Values) do
      if not SameText(Def.Values[i].Field, Def.Calcs[old].Name) then begin Def.Values[n] := Def.Values[i]; Inc(n); end;
    SetLength(Def.Values, n);
    Delete(Def.Calcs, old, 1);
    Def.Conds := nil;
  end
  else
  begin
    err := '';
    if called = '' then err := 'Give the field a name.';
    for i := 0 to High(names) do
      if SameText(names[i], called) then err := 'The data already has a column of that name.';
    for i := 0 to High(Def.Calcs) do
      if (i <> old) and SameText(Def.Calcs[i].Name, called) then err := 'There is already a calculated field of that name.';
    if err = '' then err := PivotCalcCheck(Book, Def, names, formula);
    if err <> '' then begin Msg.Caption := err; exit; end;
    if old >= 0 then
    begin
      for i := 0 to High(Def.Values) do
        if SameText(Def.Values[i].Field, Def.Calcs[old].Name) then Def.Values[i].Field := called;
      Def.Calcs[old].Name := called;
      Def.Calcs[old].Formula := formula;
    end
    else
    begin
      { a new one is put straight into Values }
      n := Length(Def.Calcs);
      SetLength(Def.Calcs, n + 1);
      Def.Calcs[n].Name := called;
      Def.Calcs[n].Formula := formula;
      n := Length(Def.Values);
      SetLength(Def.Values, n + 1);
      Def.Values[n] := Default(TPivotValue);
      Def.Values[n].Field := called;
    end;
  end;
  FillFields;
  FillBoxes;
  Preview;
end;

function Filtered(const def: TPivotDef; const field: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to High(def.Conds) do
    if def.Conds[i].Field = field then Result := '  (filtered)';
end;

{ a filter goes with its field: one that is no longer among the rows or columns takes it along.  The list is made
  anew, as the one before may be shared. }
procedure TPivotForm.PruneConds;
var
  kept: array of TPivotCond;
  i: Integer;
  s: string;
  there: Boolean;
begin
  kept := nil;
  for i := 0 to High(Def.Conds) do
  begin
    there := False;
    for s in Def.RowFields do there := there or (s = Def.Conds[i].Field);
    for s in Def.ColFields do there := there or (s = Def.Conds[i].Field);
    if there and not (Def.Conds[i].ByValue and ((Def.Conds[i].Value < 0) or (Def.Conds[i].Value > High(Def.Values)))) then
      Insert(Def.Conds[i], kept, Length(kept));
  end;
  Def.Conds := kept;
end;

{ the filters of a field of the rows or columns: one on its labels, one on a value it totals }
procedure TPivotForm.FilterField(Sender: TObject);
var
  f: TForm;
  k, i, n: Integer;
  list: array of string;
  field, err: string;
  cLabel, cValue, cWay: TFlatCombo;
  la, lb, va, vb: TEdit;
  lab, val, c: TPivotCond;
  hasLab, hasVal, ok: Boolean;
  kept: array of TPivotCond;
  x: Double;

  function Combo(y, x_, w: Integer): TFlatCombo;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(S_(x_), S_(y), S_(w), S_(32));
  end;

begin
  k := TControl(Sender).Tag;
  i := Boxes[k].ItemIndex;
  if k = Rows_ then list := Def.RowFields else list := Def.ColFields;
  if (i < 0) or (i > High(list)) then
  begin
    Msg.Caption := 'Pick a field in Rows or Columns first, then filter it.';
    exit;
  end;
  field := list[i];
  hasLab := False;
  hasVal := False;
  lab := Default(TPivotCond);
  val := Default(TPivotCond);
  for c in Def.Conds do
    if c.Field = field then
      if c.ByValue then begin val := c; hasVal := True; end
      else begin lab := c; hasLab := True; end;
  f := TForm.CreateNew(Self);
  try
    f.Scaled := False;
    f.Caption := 'Filter: ' + PivotCaption(field);
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(520);
    f.ClientHeight := S_(520);
    ThemeDialog(f);
    FlatLabel(f, 'Show the items whose label', S_(20), S_(20));
    cLabel := Combo(44, 20, 230);
    cLabel.Items.Add('(any)');
    for n := 0 to High(LabelWays) do cLabel.Items.Add(LabelWays[n].Cap);
    cLabel.ItemIndex := 0;
    for n := 0 to High(LabelWays) do
      if hasLab and (LabelWays[n].Op = lab.Op) then cLabel.ItemIndex := n + 1;
    la := FlatField(f, S_(260), S_(44), S_(115));
    lb := FlatField(f, S_(385), S_(44), S_(115));
    la.Text := lab.A;
    lb.Text := lab.B;
    FlatLabel(f, 'and whose', S_(20), S_(100));
    cValue := Combo(94, 110, 390);
    for n := 0 to High(Def.Values) do cValue.Items.Add(PivotValueTitle(Def.Values[n]));
    if Length(Def.Values) > 0 then cValue.ItemIndex := EnsureRange(val.Value, 0, High(Def.Values));
    cWay := Combo(136, 20, 230);
    cWay.Items.Add('(any)');
    for n := 0 to High(ValueWays) do cWay.Items.Add(ValueWays[n].Cap);
    cWay.ItemIndex := 0;
    for n := 0 to High(ValueWays) do
      if hasVal and (ValueWays[n].Op = val.Op) then cWay.ItemIndex := n + 1;
    va := FlatField(f, S_(260), S_(136), S_(115));
    vb := FlatField(f, S_(385), S_(136), S_(115));
    va.Text := val.A;
    vb.Text := val.B;
    FlatLabel(f, 'The second box is for "between".', S_(20), S_(190)).Font.Color := Theme.Muted;
    FlatButton(f, 'OK', S_(310), S_(470), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(410), S_(470), S_(90), False, mrCancel);
    repeat
      if f.ShowModal <> mrOk then exit;
      err := '';
      if cWay.ItemIndex > 0 then
      begin
        ok := PivotNumber(va.Text, x);
        if Length(Def.Values) = 0 then err := 'Put a field in Values before filtering by one.'
        else if not ok then err := 'A filter on a value needs a number.'
        else if (ValueWays[cWay.ItemIndex - 1].Op in [poTop, poBottom]) and ((x < 1) or (Frac(x) <> 0)) then
          err := 'Say how many as a whole number, such as 10.'
        else if (ValueWays[cWay.ItemIndex - 1].Op in [poBetween, poNotBetween]) and not PivotNumber(vb.Text, x) then
          err := '"Between" needs a number in both boxes.';
      end;
      if err <> '' then MessageDlg('Filter', err, mtInformation, [mbOK], 0);
    until err = '';
    kept := nil;
    for c in Def.Conds do
      if c.Field <> field then Insert(c, kept, Length(kept));
    if cLabel.ItemIndex > 0 then
    begin
      lab := Default(TPivotCond);
      lab.Field := field;
      lab.Op := LabelWays[cLabel.ItemIndex - 1].Op;
      lab.A := la.Text;
      if lab.Op in [poBetween, poNotBetween] then lab.B := lb.Text;
      Insert(lab, kept, Length(kept));
    end;
    if cWay.ItemIndex > 0 then
    begin
      val := Default(TPivotCond);
      val.Field := field;
      val.ByValue := True;
      val.Value := Max(0, cValue.ItemIndex);
      val.Op := ValueWays[cWay.ItemIndex - 1].Op;
      val.A := Trim(va.Text);
      if val.Op in [poBetween, poNotBetween] then val.B := Trim(vb.Text);
      Insert(val, kept, Length(kept));
    end;
    Def.Conds := kept;
    FillBoxes;
    Preview;
  finally
    f.Free;
  end;
end;

procedure TPivotForm.FillBoxes;
var
  i, k: Integer;
  keep: array[0..3] of Integer;
  s: string;
begin
  Filling := True;
  for k := 0 to 3 do begin keep[k] := Boxes[k].ItemIndex; Boxes[k].Clear; end;
  for s in Def.RowFields do Boxes[Rows_].Add(PivotCaption(s) + Filtered(Def, s));
  for s in Def.ColFields do Boxes[Cols_].Add(PivotCaption(s) + Filtered(Def, s));
  for i := 0 to High(Def.Values) do Boxes[Vals_].Add(PivotValueTitle(Def.Values[i]));
  for i := 0 to High(Def.Filters) do
  begin
    s := PivotCaption(Def.Filters[i].Field);
    if Def.Filters[i].Hidden <> PivotAllItems then s := s + '  (some)' else s := s + '  (all)';
    Boxes[Filts_].Add(s);
  end;
  for k := 0 to 3 do
    if Boxes[k].Count > 0 then Boxes[k].ItemIndex := Max(0, Min(keep[k], Boxes[k].Count - 1));
  ValueChoices(Boxes[Vals_].ItemIndex);
  Filling := False;
  ShowDates;
end;

{ the grouping of the field picked in Rows or Columns }
procedure TPivotForm.ShowDates;
var
  i, k: Integer;
  list: array of string;
  base, s: string;
  y, q, m: Boolean;
begin
  if (CDates = nil) or (Axis < 0) then exit;
  if Axis = Rows_ then list := Def.RowFields else list := Def.ColFields;
  i := Boxes[Axis].ItemIndex;
  if (i < 0) or (i > High(list)) then begin CDates.ItemIndex := 0; exit; end;
  base := PivotBase(list[i]);
  y := False; q := False; m := False;
  for s in list do
    if SameText(PivotBase(s), base) then
      case PivotPart(s) of
        ppYear: y := True;
        ppQuarter: q := True;
        ppMonth: m := True;
      end;
  if PivotPart(list[i]) = ppDays then begin CDates.ItemIndex := SpanDays; exit; end;
  if PivotPart(list[i]) = ppRange then begin CDates.ItemIndex := SpanNumbers; exit; end;
  for k := 0 to High(DateWays) do
    if (DateWays[k].Y = y) and (DateWays[k].Q = q) and (DateWays[k].M = m) then CDates.ItemIndex := k;
end;

procedure TPivotForm.RowPicked(Sender: TObject);
begin
  if Filling then exit;
  Axis := Rows_;
  ShowDates;
end;

procedure TPivotForm.ColPicked(Sender: TObject);
begin
  if Filling then exit;
  Axis := Cols_;
  ShowDates;
end;

{ asks how wide the groups are to be; the field as grouped in name }
function TPivotForm.AskSpan(const base: string; days: Boolean; out spanned: string): Boolean;
var
  low, high, from, wide: Double;
  start, size: string;
begin
  Result := False;
  spanned := '';
  if not PivotBounds(Book.ById(Def.SourceSheet), Def, base, low, high) then exit;
  { a round width that makes about ten groups }
  wide := 1;
  if high > low then wide := Power(10, Floor(Log10(high - low) - 0.5));
  if wide <= 0 then wide := 1;
  if days then size := '7' else size := FloatToStr(wide);
  if days then start := '' else start := FloatToStr(Floor(low / wide) * wide);
  if not GroupSizeDialog(Self, days, start, size) then exit;
  if not TryStrToFloat(size, wide) or (wide <= 0) or (days and (wide <> Floor(wide))) then
  begin
    if days then Msg.Caption := 'The number of days has to be a whole number above zero.'
    else Msg.Caption := 'The width has to be a number above zero.';
    exit;
  end;
  if days then from := Floor(low)
  else if not TryStrToFloat(start, from) then begin Msg.Caption := 'Start at needs a number.'; exit; end;
  if (high - from) / wide > 1000 then begin Msg.Caption := 'That would be more than a thousand groups.'; exit; end;
  if days then spanned := PivotRanged(base, ppDays, from, wide) else spanned := PivotRanged(base, ppRange, from, wide);
  Result := True;
end;

procedure TPivotForm.DatesPicked(Sender: TObject);
var
  i, k, at, n: Integer;
  list, out_: array of string;
  base, spanned: string;

  procedure Put(const s: string);
  begin
    SetLength(out_, Length(out_) + 1);
    out_[High(out_)] := s;
  end;

begin
  k := CDates.ItemIndex;
  if (k < 0) or (Axis < 0) then exit;
  if Axis = Rows_ then list := Def.RowFields else list := Def.ColFields;
  i := Boxes[Axis].ItemIndex;
  if (i < 0) or (i > High(list)) then
  begin
    Msg.Caption := 'Pick a date field in Rows or Columns first.';
    exit;
  end;
  base := PivotBase(list[i]);
  if (k > 0) and (k <> SpanNumbers) and not PivotHasDates(Book.ById(Def.SourceSheet), Def, base) then
  begin
    Msg.Caption := '"' + base + '" does not hold dates.';
    CDates.ItemIndex := 0;
    exit;
  end;
  spanned := '';
  if (k = SpanDays) or (k = SpanNumbers) then
  begin
    if (k = SpanNumbers) and not PivotHasNumbers(Book.ById(Def.SourceSheet), Def, base) then
    begin
      Msg.Caption := '"' + base + '" does not hold numbers.';
      CDates.ItemIndex := 0;
      exit;
    end;
    if not AskSpan(base, k = SpanDays, spanned) then begin ShowDates; exit; end;
  end;
  { the field's entries give way to those of the parts chosen, where the first of them stood }
  out_ := nil;
  at := -1;
  for n := 0 to High(list) do
    if SameText(PivotBase(list[n]), base) then
    begin
      if at >= 0 then continue;
      at := Length(out_);
      if k <= High(DateWays) then
      begin
        if DateWays[k].Y then Put(PivotGrouped(base, ppYear));
        if DateWays[k].Q then Put(PivotGrouped(base, ppQuarter));
        if DateWays[k].M then Put(PivotGrouped(base, ppMonth));
      end;
      if k = 0 then Put(base);
      if spanned <> '' then Put(spanned);
    end
    else Put(list[n]);
  if Axis = Rows_ then
  begin
    SetLength(Def.RowFields, Length(out_));
    for n := 0 to High(out_) do Def.RowFields[n] := out_[n];
  end
  else
  begin
    SetLength(Def.ColFields, Length(out_));
    for n := 0 to High(out_) do Def.ColFields[n] := out_[n];
  end;
  { what was left out by the old grouping means nothing now }
  n := 0;
  for i := 0 to High(Def.Filters) do
    if not SameText(PivotBase(Def.Filters[i].Field), base) then begin Def.Filters[n] := Def.Filters[i]; Inc(n); end;
  SetLength(Def.Filters, n);
  PruneConds;
  Boxes[Axis].ItemIndex := at;
  FillBoxes;
  Preview;
end;

procedure TPivotForm.DataChanged(Sender: TObject);
begin
  Timer.Enabled := False;
  Timer.Enabled := True;
end;

procedure TPivotForm.Later(Sender: TObject);
begin
  Timer.Enabled := False;
  ReadData;
  FillFields;
  Preview;
end;

{ filters that leave nothing out are dropped }
function Tidy(const def: TPivotDef): TPivotDef;
var
  i, n: Integer;
begin
  Result := def;
  Result.Filters := nil;
  n := 0;
  for i := 0 to High(def.Filters) do
    if def.Filters[i].Hidden <> PivotAllItems then
    begin
      SetLength(Result.Filters, n + 1);
      Result.Filters[n] := def.Filters[i];
      Inc(n);
    end;
end;

procedure TPivotForm.Preview;
var
  g: TPivotGrid;
  err: string;
  i, j, w: Integer;
  s, ink: string;
begin
  Grid.RowCount := 1;
  Grid.ColCount := 1;
  Grid.Cells[0, 0] := '';
  Grid.ColWidths[0] := S_(100);
  if Def.SourceSheet = 0 then err := 'Give the data as a block with its headings, such as A1:D20.'
  else err := PivotCompute(Book, Tidy(Def), g);
  if (err = '') and (Length(g) = 0) then err := 'There is nothing to show.';
  if err <> '' then
  begin
    Msg.Caption := err;
    exit;
  end;
  Grid.RowCount := Min(200, Length(g));
  Grid.ColCount := Min(50, Length(g[0]));
  for j := 0 to Grid.ColCount - 1 do
  begin
    w := S_(60);
    for i := 0 to Grid.RowCount - 1 do
    begin
      case g[i][j].Kind of
        pcText: s := g[i][j].Text;
        pcNumber:
          if (g[i][j].NumFmt <> '') and IsDateCode(g[i][j].NumFmt) then s := FormatByCode(g[i][j].Num, g[i][j].NumFmt, ink)
          else s := NumToRaw(g[i][j].Num);
      else
        s := '';
      end;
      Grid.Cells[j, i] := s;
      w := Max(w, Min(S_(220), Canvas.TextWidth(s) + S_(16)));
    end;
    Grid.ColWidths[j] := w;
  end;
  Msg.Caption := Format('%d rows by %d columns', [Length(g), Length(g[0])]);
end;

procedure TPivotForm.AddTo(Sender: TObject);
var
  to_, i, r, n, numbers: Integer;
  field: string;
  src: TSheet;
  x: Double;
  fs: TFormatSettings;

  procedure Drop(var list: array of string; var count: Integer);
  var
    k, m: Integer;
  begin
    m := 0;
    for k := 0 to High(list) do
      if not SameText(PivotBase(list[k]), field) then begin list[m] := list[k]; Inc(m); end;
    count := m;
  end;

begin
  if Fields.ItemIndex < 0 then exit;
  to_ := TControl(Sender).Tag;
  if Fields.ItemIndex > High(Columns) then
  begin
    { a calculated field is a value and nothing else }
    if to_ <> Vals_ then begin Msg.Caption := 'A calculated field can only be a value.'; exit; end;
    i := Fields.ItemIndex - Length(Columns);
    if i > High(Def.Calcs) then exit;
    n := Length(Def.Values);
    SetLength(Def.Values, n + 1);
    Def.Values[n] := Default(TPivotValue);
    Def.Values[n].Field := Def.Calcs[i].Name;
    FillBoxes;
    Boxes[Vals_].ItemIndex := n;
    ValueChoices(n);
    Preview;
    exit;
  end;
  field := Columns[Fields.ItemIndex];
  if to_ = Vals_ then
  begin
    { a sum for a column of numbers, else a count }
    src := Book.ById(Def.SourceSheet);
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    numbers := 0;
    for r := Def.SR1 + 1 to Min(Def.SR2, Def.SR1 + 200) do
      if TryStrToFloat(AutoText(src, r, Def.SC1 + Fields.ItemIndex), x, fs) then Inc(numbers);
    n := Length(Def.Values);
    SetLength(Def.Values, n + 1);
    Def.Values[n].Field := field;
    Def.Values[n].Title := '';
    Def.Values[n].Show := shPlain;
    if numbers > 0 then Def.Values[n].Func := pfSum else Def.Values[n].Func := pfCount;
    FillBoxes;
    Boxes[Vals_].ItemIndex := n;
    ValueChoices(n);
  end
  else
  begin
    { a field groups or filters in one place only }
    Drop(Def.RowFields, n); SetLength(Def.RowFields, n);
    Drop(Def.ColFields, n); SetLength(Def.ColFields, n);
    n := 0;
    for i := 0 to High(Def.Filters) do
      if not SameText(PivotBase(Def.Filters[i].Field), field) then begin Def.Filters[n] := Def.Filters[i]; Inc(n); end;
    SetLength(Def.Filters, n);
    case to_ of
      Rows_: Insert(field, Def.RowFields, Length(Def.RowFields));
      Cols_: Insert(field, Def.ColFields, Length(Def.ColFields));
    else
      begin
        SetLength(Def.Filters, n + 1);
        Def.Filters[n].Field := field;
        Def.Filters[n].Hidden := PivotAllItems;
      end;
    end;
    PruneConds;
    if to_ in [Rows_, Cols_] then Axis := to_;
    FillBoxes;
    if to_ = Rows_ then Boxes[Rows_].ItemIndex := High(Def.RowFields)
    else if to_ = Cols_ then Boxes[Cols_].ItemIndex := High(Def.ColFields);
    ShowDates;
  end;
  Preview;
end;

procedure TPivotForm.RemoveFrom(Sender: TObject);
var
  k, i, n: Integer;
  kept: array of TPivotCond;
  c: TPivotCond;
begin
  k := TControl(Sender).Tag;
  i := Boxes[k].ItemIndex;
  if i < 0 then exit;
  if k = Vals_ then
  begin
    { the filters that go by a value follow it }
    kept := nil;
    for n := 0 to High(Def.Conds) do
    begin
      c := Def.Conds[n];
      if c.ByValue and (c.Value = i) then continue;
      if c.ByValue and (c.Value > i) then Dec(c.Value);
      Insert(c, kept, Length(kept));
    end;
    Def.Conds := kept;
  end;
  case k of
    Rows_: Delete(Def.RowFields, i, 1);
    Cols_: Delete(Def.ColFields, i, 1);
    Vals_: Delete(Def.Values, i, 1);
    Filts_: Delete(Def.Filters, i, 1);
  end;
  PruneConds;
  FillBoxes;
  Preview;
end;

procedure TPivotForm.MoveUp(Sender: TObject);
var
  k, i: Integer;
  s: string;
  v: TPivotValue;
  n: Integer;
  kept: array of TPivotCond;
begin
  k := TControl(Sender).Tag;
  i := Boxes[k].ItemIndex;
  if i < 1 then exit;
  case k of
    Rows_: begin s := Def.RowFields[i]; Def.RowFields[i] := Def.RowFields[i - 1]; Def.RowFields[i - 1] := s; end;
    Cols_: begin s := Def.ColFields[i]; Def.ColFields[i] := Def.ColFields[i - 1]; Def.ColFields[i - 1] := s; end;
    Vals_:
      begin
        v := Def.Values[i]; Def.Values[i] := Def.Values[i - 1]; Def.Values[i - 1] := v;
        kept := Copy(Def.Conds);
        for n := 0 to High(kept) do
          if kept[n].ByValue then
            if kept[n].Value = i then kept[n].Value := i - 1
            else if kept[n].Value = i - 1 then kept[n].Value := i;
        Def.Conds := kept;
      end;
  end;
  Boxes[k].ItemIndex := i - 1;
  FillBoxes;
  Preview;
end;

procedure TPivotForm.ValuePicked(Sender: TObject);
var
  i: Integer;
begin
  if Filling then exit;
  ValueChoices(Boxes[Vals_].ItemIndex);
end;

procedure TPivotForm.ShowPicked(Sender: TObject);
var
  i: Integer;
begin
  i := Boxes[Vals_].ItemIndex;
  if (i < 0) or (i > High(Def.Values)) or (CShow.ItemIndex < 0) then exit;
  Def.Values[i].Show := TPivotShow(CShow.ItemIndex);
  Preview;
end;

procedure TPivotForm.FuncPicked(Sender: TObject);
var
  i: Integer;
begin
  i := Boxes[Vals_].ItemIndex;
  if (i < 0) or (i > High(Def.Values)) or (CFunc.ItemIndex < 0) then exit;
  Def.Values[i].Func := TPivotFunc(CFunc.ItemIndex);
  Def.Values[i].Title := '';
  FillBoxes;
  Preview;
end;

{ the items of a filter field, each with a tick }
procedure TPivotForm.Items(Sender: TObject);
var
  f: TForm;
  list: TCheckListBox;
  names, hidden: TStringList;
  i, k, n: Integer;
  s: string;
begin
  i := Boxes[Filts_].ItemIndex;
  if (i < 0) or (Def.SourceSheet = 0) then
  begin
    Msg.Caption := 'Put a field in Filters first, then choose its items.';
    exit;
  end;
  names := TStringList.Create;
  hidden := TStringList.Create;
  f := TForm.CreateNew(Self);
  try
    PivotItems(Book.ById(Def.SourceSheet), Def, Def.Filters[i].Field, names);
    if Def.Filters[i].Hidden <> PivotAllItems then
      for s in Def.Filters[i].Hidden.Split([#10]) do hidden.Add(s);
    if Def.Filters[i].Hidden = '' then hidden.Add('');
    f.Scaled := False;
    f.Caption := 'Show these: ' + Def.Filters[i].Field;
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(320);
    f.ClientHeight := S_(400);
    ThemeDialog(f);
    list := TCheckListBox.Create(f);
    list.Parent := f;
    list.SetBounds(S_(20), S_(20), S_(280), S_(320));
    for k := 0 to names.Count - 1 do
    begin
      if names[k] = '' then list.Items.Add('(blank)') else list.Items.Add(names[k]);
      list.Checked[k] := True;
      for n := 0 to hidden.Count - 1 do
        if AnsiSameText(hidden[n], names[k]) then list.Checked[k] := False;
    end;
    FlatButton(f, 'OK', S_(110), S_(352), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(210), S_(352), S_(90), False, mrCancel);
    if f.ShowModal <> mrOk then exit;
    s := '';
    n := 0;
    for k := 0 to names.Count - 1 do
      if not list.Checked[k] then
      begin
        if n > 0 then s := s + #10;
        s := s + names[k];
        Inc(n);
      end;
    if n = 0 then s := PivotAllItems;
    Def.Filters[i].Hidden := s;
    FillBoxes;
    Preview;
  finally
    f.Free;
    names.Free;
    hidden.Free;
  end;
end;

procedure TPivotForm.WherePicked(Sender: TObject);
begin
  ECell.Enabled := Editing or (CWhere.ItemIndex = 1);
end;

procedure TPivotForm.ChoicePicked(Sender: TObject);
begin
  Def.Sort := TPivotSort(Max(0, COrder.ItemIndex));
  Def.HideZero := BZero.Checked;
  Preview;
end;

procedure TPivotForm.Done(Sender: TObject);
var
  g: TPivotGrid;
  err: string;
  c, r: Integer;
begin
  if Timer.Enabled then Later(nil);
  if Def.SourceSheet = 0 then err := 'Give the data as a block with its headings, such as A1:D20.'
  else err := PivotCompute(Book, Tidy(Def), g);
  if (err = '') and (Editing or (CWhere.ItemIndex = 1)) then
    if ParseAddr(Trim(ECell.Text), c, r) then begin Def.R := r; Def.C := c; end
    else err := 'Give the first cell of the table, such as F1.';
  if err <> '' then Msg.Caption := err else ModalResult := mrOk;
end;

function PivotDialog(Owner: TComponent; book: TWorkbook; home: Integer; var def: TPivotDef; var newSheet: Boolean;
  editing: Boolean): Boolean;
const
  Titles: array[0..3] of string = ('Rows', 'Columns', 'Values', 'Filters');
  Places: array[0..3, 0..1] of Integer = ((290, 62), (540, 62), (290, 232), (540, 232));
var
  f: TPivotForm;
  k, i, x, y, src: Integer;
  b: TControl;
  func: TPivotFunc;
begin
  Result := False;
  f := TPivotForm.CreateNew(Owner);
  try
    f.Book := book;
    f.Home := home;
    f.Def := def;
    { a filter of the table is one that leaves something out }
    SetLength(f.Def.RowFields, Length(f.Def.RowFields));
    SetLength(f.Def.ColFields, Length(f.Def.ColFields));
    SetLength(f.Def.Values, Length(f.Def.Values));
    SetLength(f.Def.Calcs, Length(f.Def.Calcs));
    SetLength(f.Def.Filters, Length(f.Def.Filters));
    SetLength(f.Def.Conds, Length(f.Def.Conds));
    f.Editing := editing;
    f.Axis := Rows_;
    f.Scaled := False;
    f.Caption := 'Pivot Table';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(780);
    f.ClientHeight := S_(740);
    ThemeDialog(f);
    FlatLabel(f, 'Data', S_(20), S_(24));
    f.EData := FlatField(f, S_(80), S_(18), S_(300));
    src := 0;
    for i := 0 to book.Count - 1 do
      if book[i].SheetId = def.SourceSheet then src := i;
    if def.SourceSheet <> 0 then f.EData.Text := PivotRangeText(book, src, def.SR1, def.SC1, def.SR2, def.SC2);
    f.EData.OnChange := @f.DataChanged;
    FlatLabel(f, 'Put it', S_(410), S_(24));
    f.CWhere := TFlatCombo.Create(f);
    f.CWhere.Parent := f;
    f.CWhere.SetBounds(S_(470), S_(18), S_(180), S_(32));
    f.CWhere.Items.Add('On a new sheet');
    f.CWhere.Items.Add('At cell');
    f.CWhere.ItemIndex := Ord(editing);
    f.CWhere.Enabled := not editing;
    f.CWhere.OnSelect := @f.WherePicked;
    f.ECell := FlatField(f, S_(660), S_(18), S_(100));
    if editing then f.ECell.Text := ColName(def.C) + IntToStr(def.R) else f.ECell.Text := 'A1';
    f.ECell.Enabled := editing;

    FlatLabel(f, 'Fields of the data', S_(20), S_(62));
    f.Fields := TFlatListView.Create(f);
    f.Fields.Parent := f;
    f.Fields.SetBounds(S_(20), S_(86), S_(240), S_(208));
    FlatButton(f, 'Calculated field...', S_(20), S_(300), S_(240), False).OnClick := @f.Calculated;
    for k := 0 to 3 do
    begin
      x := S_(20 + (k mod 2) * 124);
      y := S_(340 + (k div 2) * 38);
      b := FlatButton(f, 'To ' + Titles[k], x, y, S_(116), False);
      b.Tag := k;
      b.OnClick := @f.AddTo;
    end;
    for k := 0 to 3 do
    begin
      x := S_(Places[k, 0]);
      y := S_(Places[k, 1]);
      FlatLabel(f, Titles[k], x, y);
      f.Boxes[k] := TFlatListView.Create(f);
      f.Boxes[k].Parent := f;
      f.Boxes[k].SetBounds(x, y + S_(24), S_(220), S_(96));
      { the boxes of rows and columns have three buttons }
      if k in [Rows_, Cols_] then i := 70 else i := 100;
      b := FlatButton(f, 'Remove', x, y + S_(126), S_(i), False);
      b.Tag := k;
      b.OnClick := @f.RemoveFrom;
      if k in [Rows_, Cols_] then
      begin
        b := FlatButton(f, 'Up', x + S_(74), y + S_(126), S_(56), False);
        b.Tag := k;
        b.OnClick := @f.MoveUp;
        b := FlatButton(f, 'Filter...', x + S_(134), y + S_(126), S_(86), False);
        b.Tag := k;
        b.OnClick := @f.FilterField;
      end
      else if k = Vals_ then
      begin
        b := FlatButton(f, 'Move up', x + S_(110), y + S_(126), S_(110), False);
        b.Tag := k;
        b.OnClick := @f.MoveUp;
      end
      else FlatButton(f, 'Items...', x + S_(110), y + S_(126), S_(110), False).OnClick := @f.Items;
    end;
    f.Boxes[Vals_].OnSelect := @f.ValuePicked;
    f.Boxes[Rows_].OnSelect := @f.RowPicked;
    f.Boxes[Cols_].OnSelect := @f.ColPicked;
    FlatLabel(f, 'Total by', S_(290), S_(400));
    f.CFunc := TFlatCombo.Create(f);
    f.CFunc.Parent := f;
    f.CFunc.SetBounds(S_(370), S_(394), S_(140), S_(32));
    for func := Low(TPivotFunc) to High(TPivotFunc) do f.CFunc.Items.Add(PivotFuncNames[func]);
    f.CFunc.ItemIndex := 0;
    f.CFunc.OnSelect := @f.FuncPicked;

    FlatLabel(f, 'Group', S_(540), S_(400));
    f.CDates := TFlatCombo.Create(f);
    f.CDates.Parent := f;
    f.CDates.SetBounds(S_(596), S_(394), S_(164), S_(32));
    for k := 0 to High(DateWays) do f.CDates.Items.Add(DateWays[k].Cap);
    f.CDates.Items.Add('Spans of days...');
    f.CDates.Items.Add('Number ranges...');
    f.CDates.ItemIndex := 0;
    f.CDates.OnSelect := @f.DatesPicked;
    FlatLabel(f, 'Show value', S_(20), S_(486));
    f.CShow := TFlatCombo.Create(f);
    f.CShow.Parent := f;
    f.CShow.SetBounds(S_(110), S_(480), S_(240), S_(32));
    f.CShow.Items.Add('As it is');
    f.CShow.Items.Add('% of grand total');
    f.CShow.Items.Add('% of row total');
    f.CShow.Items.Add('% of column total');
    f.CShow.Items.Add('Running total down the rows');
    f.CShow.Items.Add('Difference from the row above');
    f.CShow.ItemIndex := 0;
    f.CShow.OnSelect := @f.ShowPicked;
    FlatLabel(f, 'Order', S_(20), S_(446));
    f.COrder := TFlatCombo.Create(f);
    f.COrder.Parent := f;
    f.COrder.SetBounds(S_(80), S_(440), S_(240), S_(32));
    f.COrder.Items.Add('By name');
    f.COrder.Items.Add('By total, smallest first');
    f.COrder.Items.Add('By total, largest first');
    f.COrder.ItemIndex := Ord(def.Sort);
    f.COrder.OnSelect := @f.ChoicePicked;
    f.BZero := TCheckBox.Create(f);
    f.BZero.Parent := f;
    f.BZero.SetBounds(S_(370), S_(444), S_(320), S_(26));
    f.BZero.Caption := 'Leave out lines that total zero';
    f.BZero.Font.Color := Theme.Text;
    f.BZero.Checked := def.HideZero;
    f.BZero.OnChange := @f.ChoicePicked;
    f.Grid := TStringGrid.Create(f);
    f.Grid.Parent := f;
    f.Grid.SetBounds(S_(20), S_(522), S_(740), S_(138));
    f.Grid.FixedCols := 0;
    f.Grid.FixedRows := 0;
    f.Grid.Options := f.Grid.Options - [goEditing] + [goColSizing];
    f.Grid.Font.Height := -S_(14);
    f.Grid.DefaultRowHeight := S_(22);
    f.Msg := FlatLabel(f, '', S_(20), S_(668));
    f.Msg.Font.Color := Theme.Muted;
    FlatButton(f, 'OK', S_(560), S_(692), S_(95), True).OnClick := @f.Done;
    FlatButton(f, 'Cancel', S_(665), S_(692), S_(95), False, mrCancel);
    f.Timer := TTimer.Create(f);
    f.Timer.Enabled := False;
    f.Timer.Interval := 400;
    f.Timer.OnTimer := @f.Later;

    f.ReadData;
    f.FillFields;
    f.FillBoxes;
    f.Preview;
    if f.ShowModal <> mrOk then exit;
    def := Tidy(f.Def);
    newSheet := not editing and (f.CWhere.ItemIndex = 0);
    Result := True;
  finally
    f.Free;
  end;
end;

end.

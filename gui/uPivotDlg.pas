unit uPivotDlg;
{$mode objfpc}{$H+}
{ The Pivot Table window: the data, which of its columns go to Rows, Columns, Values and Filters, and a preview. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, ExtCtrls, Grids, CheckLst, uTheme, uFlat,
  uSheet, uWorkbook, uStyles, uPivot, uNumFmt;

{ def is the table to start with (home: the sheet it is on, or the one the window was opened from).  True with def
  changed when OK was pressed; newSheet: it goes on a sheet of its own (not offered when editing). }
function PivotDialog(Owner: TComponent; book: TWorkbook; home: Integer; var def: TPivotDef; var newSheet: Boolean;
  editing: Boolean): Boolean;
{ "Sheet.A1:D20" for a block, and back; False when it is none }
function PivotRangeText(book: TWorkbook; sheet, r1, c1, r2, c2: Integer): string;
function PivotParseRange(book: TWorkbook; home: Integer; const s: string; out sheet, r1, c1, r2, c2: Integer): Boolean;

implementation

uses uLimits, uFormula, uFilter;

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

type
  TPivotForm = class(TForm)
  public
    Book: TWorkbook;
    Home: Integer;
    Def: TPivotDef;
    Editing, Filling: Boolean;
    EData, ECell: TEdit;
    CWhere, CFunc, COrder, CDates: TFlatCombo;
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
    procedure RemoveFrom(Sender: TObject);
    procedure MoveUp(Sender: TObject);
    procedure ValuePicked(Sender: TObject);
    procedure FuncPicked(Sender: TObject);
    procedure Items(Sender: TObject);
    procedure WherePicked(Sender: TObject);
    procedure ChoicePicked(Sender: TObject);
    procedure RowPicked(Sender: TObject);
    procedure ColPicked(Sender: TObject);
    procedure DatesPicked(Sender: TObject);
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
begin
  Fields.Clear;
  if Def.SourceSheet = 0 then exit;
  for s in PivotFieldNames(Book.ById(Def.SourceSheet), Def.SR1, Def.SC1, Def.SR2, Def.SC2) do Fields.Add(s);
  if Fields.Count > 0 then Fields.ItemIndex := 0;
end;

procedure TPivotForm.FillBoxes;
var
  i, k: Integer;
  keep: array[0..3] of Integer;
  s: string;
begin
  Filling := True;
  for k := 0 to 3 do begin keep[k] := Boxes[k].ItemIndex; Boxes[k].Clear; end;
  for s in Def.RowFields do Boxes[Rows_].Add(PivotCaption(s));
  for s in Def.ColFields do Boxes[Cols_].Add(PivotCaption(s));
  for i := 0 to High(Def.Values) do Boxes[Vals_].Add(PivotValueTitle(Def.Values[i]));
  for i := 0 to High(Def.Filters) do
  begin
    s := PivotCaption(Def.Filters[i].Field);
    if Def.Filters[i].Hidden <> PivotAllItems then s := s + '  (some)' else s := s + '  (all)';
    Boxes[Filts_].Add(s);
  end;
  for k := 0 to 3 do
    if Boxes[k].Count > 0 then Boxes[k].ItemIndex := Max(0, Min(keep[k], Boxes[k].Count - 1));
  i := Boxes[Vals_].ItemIndex;
  if (i >= 0) and (i <= High(Def.Values)) then CFunc.ItemIndex := Ord(Def.Values[i].Func);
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

procedure TPivotForm.DatesPicked(Sender: TObject);
var
  i, k, at, n: Integer;
  list, out_: array of string;
  base: string;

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
  if (k > 0) and not PivotHasDates(Book.ById(Def.SourceSheet), Def, base) then
  begin
    Msg.Caption := '"' + base + '" does not hold dates.';
    CDates.ItemIndex := 0;
    exit;
  end;
  { the field's entries give way to those of the parts chosen, where the first of them stood }
  out_ := nil;
  at := -1;
  for n := 0 to High(list) do
    if SameText(PivotBase(list[n]), base) then
    begin
      if at >= 0 then continue;
      at := Length(out_);
      if DateWays[k].Y then Put(PivotGrouped(base, ppYear));
      if DateWays[k].Q then Put(PivotGrouped(base, ppQuarter));
      if DateWays[k].M then Put(PivotGrouped(base, ppMonth));
      if k = 0 then Put(base);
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
  field := PivotFieldNames(Book.ById(Def.SourceSheet), Def.SR1, Def.SC1, Def.SR2, Def.SC2)[Fields.ItemIndex];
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
    if numbers > 0 then Def.Values[n].Func := pfSum else Def.Values[n].Func := pfCount;
    FillBoxes;
    Boxes[Vals_].ItemIndex := n;
    CFunc.ItemIndex := Ord(Def.Values[n].Func);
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
  k, i: Integer;
begin
  k := TControl(Sender).Tag;
  i := Boxes[k].ItemIndex;
  if i < 0 then exit;
  case k of
    Rows_: Delete(Def.RowFields, i, 1);
    Cols_: Delete(Def.ColFields, i, 1);
    Vals_: Delete(Def.Values, i, 1);
    Filts_: Delete(Def.Filters, i, 1);
  end;
  FillBoxes;
  Preview;
end;

procedure TPivotForm.MoveUp(Sender: TObject);
var
  k, i: Integer;
  s: string;
  v: TPivotValue;
begin
  k := TControl(Sender).Tag;
  i := Boxes[k].ItemIndex;
  if i < 1 then exit;
  case k of
    Rows_: begin s := Def.RowFields[i]; Def.RowFields[i] := Def.RowFields[i - 1]; Def.RowFields[i - 1] := s; end;
    Cols_: begin s := Def.ColFields[i]; Def.ColFields[i] := Def.ColFields[i - 1]; Def.ColFields[i - 1] := s; end;
    Vals_: begin v := Def.Values[i]; Def.Values[i] := Def.Values[i - 1]; Def.Values[i - 1] := v; end;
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
  i := Boxes[Vals_].ItemIndex;
  if (i >= 0) and (i <= High(Def.Values)) then CFunc.ItemIndex := Ord(Def.Values[i].Func);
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
    SetLength(f.Def.Filters, Length(f.Def.Filters));
    f.Editing := editing;
    f.Axis := Rows_;
    f.Scaled := False;
    f.Caption := 'Pivot Table';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(780);
    f.ClientHeight := S_(700);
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
    f.Fields.SetBounds(S_(20), S_(86), S_(240), S_(246));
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
      b := FlatButton(f, 'Remove', x, y + S_(126), S_(100), False);
      b.Tag := k;
      b.OnClick := @f.RemoveFrom;
      if k <> Filts_ then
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

    FlatLabel(f, 'Dates', S_(540), S_(400));
    f.CDates := TFlatCombo.Create(f);
    f.CDates.Parent := f;
    f.CDates.SetBounds(S_(596), S_(394), S_(164), S_(32));
    for k := 0 to High(DateWays) do f.CDates.Items.Add(DateWays[k].Cap);
    f.CDates.ItemIndex := 0;
    f.CDates.OnSelect := @f.DatesPicked;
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
    f.Grid.SetBounds(S_(20), S_(482), S_(740), S_(138));
    f.Grid.FixedCols := 0;
    f.Grid.FixedRows := 0;
    f.Grid.Options := f.Grid.Options - [goEditing] + [goColSizing];
    f.Grid.Font.Height := -S_(14);
    f.Grid.DefaultRowHeight := S_(22);
    f.Msg := FlatLabel(f, '', S_(20), S_(628));
    f.Msg.Font.Color := Theme.Muted;
    FlatButton(f, 'OK', S_(560), S_(652), S_(95), True).OnClick := @f.Done;
    FlatButton(f, 'Cancel', S_(665), S_(652), S_(95), False, mrCancel);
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

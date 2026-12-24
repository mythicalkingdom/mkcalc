unit uWhatIf;
{$mode objfpc}{$H+}
{ Data > Goal Seek and Data > Subtotals: the work, and the windows that ask how. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, CheckLst, uTheme, uFlat, uSheet, uStyles, uFormula, uCalc,
  uLimits, uCsv, uEditOps, uConsolidate;

{ changes the cell (chR, chC) until the formula in (setR, setC) gives target.  True: the changing cell holds the answer
  and found is it.  False: nothing found, and the cell is left as it was }
function SeekGoal(sh: TSheet; calc: TCalc; setR, setC, chR, chC: Integer; target: Double; out found: Double): Boolean;

{ deletes the rows of the block that hold a SUBTOTAL formula; returns how many went, and the block shrinks to match }
function RemoveSubtotalRows(sh: TSheet; var g: TRange): Integer;

{ g has its headings in the first row.  After each run of equal entries in column key a line of totals is put in for the
  columns given (func: SUBTOTAL's number), and a grand total at the end; the lines are grouped so that they fold.
  Returns '' or why nothing could be done }
function AddSubtotalRows(sh: TSheet; const g: TRange; key, func: Integer; const cols: array of Integer): string;

function GoalSeekDialog(Owner: TComponent; var setCell, target, changeCell: string): Boolean;
{ names: the columns; key and func are the places picked in the lists; chosen: the places ticked (as text) }
function SubtotalDialog(Owner: TComponent; names: TStrings; var key, func: Integer; chosen: TStrings; out removeAll: Boolean): Boolean;

{ data: the block to draw; at: the cells to draw in; kind 0 line, 1 column, 2 gain or loss }
function SparklineDialog(Owner: TComponent; var data, at: string; var kind: Integer; var ends, negative: Boolean): Boolean;

{ refs: the blocks, one a line }
function ConsolidateDialog(Owner: TComponent; var refs: string; var func: TConsFunc; var top, left: Boolean): Boolean;

function DataTableDialog(Owner: TComponent; var rowCell, colCell: string): Boolean;

{ how wide each group of a pivot field is to be; days: spans of days, else ranges of numbers, with where they start }
function GroupSizeDialog(Owner: TComponent; days: Boolean; var start, size: string): Boolean;

{ the scenarios of a sheet; pick is the one chosen in the list, name what a new one is to be called.  Returns 0 to close,
  1 to show the chosen one, 2 to delete it, 3 to add one }
function ScenarioDialog(Owner: TComponent; names: TStrings; const cells: string; var pick: Integer; var name: string): Integer;

const
  SubtotalNames: array[0..4] of record Name: string; Code: Integer end = (
    (Name: 'Sum'; Code: 9), (Name: 'Count'; Code: 3), (Name: 'Average'; Code: 1), (Name: 'Largest'; Code: 4),
    (Name: 'Smallest'; Code: 5));

implementation

function SeekGoal(sh: TSheet; calc: TCalc; setR, setC, chR, chC: Integer; target: Double; out found: Double): Boolean;
var
  cell: TCell;
  old: string;
  x0, x1, x2, f0, f1, f2, lo, hi, flo, fhi, step, near_: Double;
  i, k: Integer;

  { how far off the formula is with x in the changing cell; False when it gives no number there }
  function Off(x: Double; out f: Double): Boolean;
  var
    fs: TFormatSettings;
    c: TCell;
  begin
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    sh.Put(chR, chC, FloatToStr(x, fs));
    calc.Recalc;
    c := sh.Find(setR, setC);
    f := 0;
    Result := (c <> nil) and (c.Formula <> nil) and (c.Val.Kind = vkNum);
    if Result then f := c.Val.Num - target;
    if Result and (IsNan(f) or IsInfinite(f)) then Result := False;
  end;

  function Near(f: Double): Boolean;
  begin
    Result := Abs(f) <= near_;
  end;

  function Done(x: Double): Boolean;
  var
    f, r: Double;
    d: Integer;
  begin
    { a round figure, when one does as well: 5 rather than 4.99999999999 }
    for d := 0 to 9 do
    begin
      r := RoundTo(x, -d);
      if (Abs(r - x) <= 1e-7 * Max(1, Abs(x))) and Off(r, f) and Near(f) then
      begin
        found := r;
        exit(True);
      end;
    end;
    Off(x, f);
    found := x;
    Result := True;
  end;

begin
  Result := False;
  found := 0;
  cell := sh.Find(chR, chC);
  if cell = nil then old := '' else old := cell.Raw;
  if (cell = nil) or not IsNumberLiteral(old, x0) then x0 := 0;
  near_ := 1e-9 * Max(1, Abs(target));
  { first the straight line through two tries, again and again }
  if Off(x0, f0) then
  begin
    if Near(f0) then exit(Done(x0));
    x1 := x0 + Max(Abs(x0) * 0.01, 0.01);
    if Off(x1, f1) then
      for i := 1 to 60 do
      begin
        if Near(f1) then exit(Done(x1));
        if (f1 = f0) then break;
        x2 := x1 - f1 * (x1 - x0) / (f1 - f0);
        if IsNan(x2) or (Abs(x2) > 1e15) then break;
        k := 0;
        while (k < 30) and not Off(x2, f2) do
        begin
          x2 := (x1 + x2) / 2;           { stepped to where there is no answer: come half way back }
          Inc(k);
        end;
        if k >= 30 then break;
        x0 := x1; f0 := f1;
        x1 := x2; f1 := f2;
      end;
  end;
  { then look ever further out for a change of sign, and halve the stretch }
  lo := 0;
  if not IsNumberLiteral(old, lo) then lo := 0;
  if Off(lo, flo) then
  begin
    step := 0.001;
    while step < 1e13 do
    begin
      for k := 0 to 1 do
      begin
        if k = 0 then hi := lo + step else hi := lo - step;
        if Off(hi, fhi) and ((fhi > 0) <> (flo > 0)) then
        begin
          for i := 1 to 200 do
          begin
            x1 := (lo + hi) / 2;
            if not Off(x1, f1) then break;
            if Near(f1) then exit(Done(x1));
            if (f1 > 0) = (flo > 0) then begin lo := x1; flo := f1; end else hi := x1;
          end;
          { a jump rather than a root }
          step := 1e14;
          break;
        end;
      end;
      step := step * 4;
    end;
  end;
  sh.Put(chR, chC, old);
  calc.Recalc;
end;

function IsSubtotalRow(sh: TSheet; r, c1, c2: Integer): Boolean;
var
  c: Integer;
  cell: TCell;
begin
  Result := False;
  for c := c1 to c2 do
  begin
    cell := sh.Find(r, c);
    if (cell <> nil) and (cell.Formula <> nil) and (Pos('SUBTOTAL(', UpperCase(cell.Raw)) > 0) then exit(True);
  end;
end;

function RemoveSubtotalRows(sh: TSheet; var g: TRange): Integer;
var
  r: Integer;
begin
  Result := 0;
  for r := g.R2 downto g.R1 + 1 do
    if IsSubtotalRow(sh, r, g.C1, g.C2) then
    begin
      sh.Layout.SetGroupLevel(True, r, 0);
      if DeleteRows(sh, r, r) <> '' then Continue;
      Inc(Result);
      Dec(g.R2);
    end;
  if Result > 0 then
    for r := g.R1 + 1 to g.R2 do
      sh.Layout.SetGroupLevel(True, r, 0);
end;

function ColName(c: Integer): string;
begin
  Result := '';
  while c > 0 do
  begin
    Dec(c);
    Result := Chr(Ord('A') + c mod 26) + Result;
    c := c div 26;
  end;
end;

function AddSubtotalRows(sh: TSheet; const g: TRange; key, func: Integer; const cols: array of Integer): string;
var
  starts, sizes: array of Integer;
  labels: array of string;
  n, i, k, r, at, first, last: Integer;
  t: string;

  procedure Total(row, from, upto: Integer; const caption: string);
  var
    i: Integer;
    st: TCellStyle;
  begin
    sh.Put(row, key, '''' + caption);
    st := sh.Layout.StyleOf(row - 1, key);
    st.Bold := True;
    sh.Layout.SetStyle(row, key, st);
    for i := 0 to High(cols) do
    begin
      if cols[i] = key then Continue;
      sh.Put(row, cols[i], Format('=SUBTOTAL(%d;%s%d:%s%d)', [func, ColName(cols[i]), from, ColName(cols[i]), upto]));
      { shown as the figures above it are }
      if func <> 3 then
      begin
        st := sh.Layout.StyleOf(from, cols[i]);
        st.Bold := True;
        sh.Layout.SetStyle(row, cols[i], st);
      end;
    end;
  end;

begin
  Result := '';
  if g.R2 <= g.R1 then exit('There are no rows of figures under the headings');
  n := 0;
  starts := nil; sizes := nil; labels := nil;
  for r := g.R1 + 1 to g.R2 do
  begin
    t := CellText(sh, r, key, True);
    if (n > 0) and (AnsiCompareText(t, labels[n - 1]) = 0) then
    begin
      Inc(sizes[n - 1]);
      Continue;
    end;
    SetLength(starts, n + 1);
    SetLength(sizes, n + 1);
    SetLength(labels, n + 1);
    starts[n] := r;
    sizes[n] := 1;
    labels[n] := t;
    Inc(n);
  end;
  { room: two lines at the end (the last total and the grand total), one after each earlier group, from the bottom up }
  Result := InsertRows(sh, g.R2 + 1, 2);
  if Result <> '' then exit;
  for i := n - 2 downto 0 do
  begin
    Result := InsertRows(sh, starts[i] + sizes[i], 1);
    if Result <> '' then exit;
  end;
  first := g.R1 + 1;
  at := first;
  for i := 0 to n - 1 do
  begin
    last := at + sizes[i] - 1;
    for k := at to last do sh.Layout.SetGroupLevel(True, k, 2);
    Total(last + 1, at, last, Trim(labels[i] + ' Total'));
    sh.Layout.SetGroupLevel(True, last + 1, 1);
    at := last + 2;
  end;
  Total(at, first, at - 1, 'Grand Total');
  sh.Layout.SetGroupLevel(True, at, 0);
  sh.Layout.SummaryAbove := False;
end;

{ ---------------------------------------------------------------- the windows }

type
  TAskWindow = class(TForm)
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TAskWindow.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = 27 then ModalResult := mrCancel
  else if Key = 13 then ModalResult := mrOk
  else Exit;
  Key := 0;
end;

function NewAsk(Owner: TComponent; const title: string; w, h: Integer): TAskWindow;
begin
  Result := TAskWindow.CreateNew(Owner);
  Result.Scaled := False;
  Result.Caption := title;
  Result.BorderStyle := bsDialog;
  Result.Position := poOwnerFormCenter;
  Result.ClientWidth := w;
  Result.ClientHeight := h;
  ThemeDialog(Result);
  Result.KeyPreview := True;
  Result.OnKeyDown := @Result.Keys;
end;

function GoalSeekDialog(Owner: TComponent; var setCell, target, changeCell: string): Boolean;
var
  f: TAskWindow;
  eSet, eTarget, eChange: TEdit;
begin
  Result := False;
  f := NewAsk(Owner, 'Goal Seek', S_(380), S_(210));
  try
    FlatLabel(f, 'Set the cell', S_(20), S_(22));
    eSet := FlatField(f, S_(200), S_(16), S_(160));
    eSet.Text := setCell;
    FlatLabel(f, 'To the value', S_(20), S_(66));
    eTarget := FlatField(f, S_(200), S_(60), S_(160));
    eTarget.Text := target;
    FlatLabel(f, 'By changing the cell', S_(20), S_(110));
    eChange := FlatField(f, S_(200), S_(104), S_(160));
    eChange.Text := changeCell;
    FlatButton(f, 'OK', S_(164), S_(156), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(270), S_(156), S_(90), False, mrCancel);
    f.ActiveControl := eTarget;
    if f.ShowModal <> mrOk then Exit;
    setCell := Trim(eSet.Text);
    target := Trim(eTarget.Text);
    changeCell := Trim(eChange.Text);
    Result := True;
  finally
    f.Free;
  end;
end;

function DataTableDialog(Owner: TComponent; var rowCell, colCell: string): Boolean;
var
  f: TAskWindow;
  eRow, eCol: TEdit;
begin
  Result := False;
  f := NewAsk(Owner, 'Data Table', S_(420), S_(220));
  try
    FlatLabel(f, 'Row input cell', S_(20), S_(22));
    eRow := FlatField(f, S_(200), S_(16), S_(200));
    eRow.Text := rowCell;
    FlatLabel(f, 'Column input cell', S_(20), S_(66));
    eCol := FlatField(f, S_(200), S_(60), S_(200));
    eCol.Text := colCell;
    FlatLabel(f, 'Select the values and formulas, then give the cell', S_(20), S_(104)).Font.Color := Theme.Muted;
    FlatLabel(f, 'each set of values goes into.  One may be left empty.', S_(20), S_(124)).Font.Color := Theme.Muted;
    FlatButton(f, 'OK', S_(204), S_(170), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(170), S_(90), False, mrCancel);
    f.ActiveControl := eRow;
    if f.ShowModal <> mrOk then Exit;
    rowCell := Trim(eRow.Text);
    colCell := Trim(eCol.Text);
    Result := True;
  finally
    f.Free;
  end;
end;

function GroupSizeDialog(Owner: TComponent; days: Boolean; var start, size: string): Boolean;
var
  f: TAskWindow;
  eStart, eSize: TEdit;
  y: Integer;
begin
  Result := False;
  f := NewAsk(Owner, 'Group', S_(360), S_(170));
  try
    y := 16;
    eStart := nil;
    if not days then
    begin
      FlatLabel(f, 'Start at', S_(20), S_(y + 6));
      eStart := FlatField(f, S_(180), S_(y), S_(160));
      eStart.Text := start;
      Inc(y, 44);
    end;
    if days then FlatLabel(f, 'Days in each group', S_(20), S_(y + 6))
    else FlatLabel(f, 'Width of each group', S_(20), S_(y + 6));
    eSize := FlatField(f, S_(180), S_(y), S_(160));
    eSize.Text := size;
    FlatButton(f, 'OK', S_(144), S_(120), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(250), S_(120), S_(90), False, mrCancel);
    f.ActiveControl := eSize;
    if f.ShowModal <> mrOk then Exit;
    if eStart <> nil then start := Trim(eStart.Text);
    size := Trim(eSize.Text);
    Result := True;
  finally
    f.Free;
  end;
end;

function ScenarioDialog(Owner: TComponent; names: TStrings; const cells: string; var pick: Integer; var name: string): Integer;
var
  f: TAskWindow;
  list: TListBox;
  eName: TEdit;
begin
  Result := 0;
  f := NewAsk(Owner, 'Scenarios', S_(440), S_(380));
  try
    FlatLabel(f, 'Scenarios of this sheet', S_(20), S_(14));
    list := TListBox.Create(f);
    list.Parent := f;
    list.Font.Height := -S_(14);
    list.SetBounds(S_(20), S_(40), S_(300), S_(180));
    list.Items.Assign(names);
    if (pick >= 0) and (pick < names.Count) then list.ItemIndex := pick
    else if names.Count > 0 then list.ItemIndex := 0;
    FlatButton(f, 'Show', S_(330), S_(40), S_(90), True, mrYes).Enabled := names.Count > 0;
    FlatButton(f, 'Delete', S_(330), S_(82), S_(90), False, mrNo).Enabled := names.Count > 0;
    FlatLabel(f, 'New, with the values ' + cells + ' has now', S_(20), S_(240));
    eName := FlatField(f, S_(20), S_(266), S_(300));
    eName.Text := name;
    FlatButton(f, 'Add', S_(330), S_(266), S_(90), False, mrRetry);
    FlatButton(f, 'Close', S_(330), S_(326), S_(90), False, mrCancel);
    f.ActiveControl := eName;
    case f.ShowModal of
      mrYes: Result := 1;
      mrNo: Result := 2;
      mrRetry: Result := 3;
    end;
    pick := list.ItemIndex;
    name := Trim(eName.Text);
  finally
    f.Free;
  end;
end;

function SubtotalDialog(Owner: TComponent; names: TStrings; var key, func: Integer; chosen: TStrings; out removeAll: Boolean): Boolean;
var
  f: TAskWindow;
  cKey, cFunc: TFlatCombo;
  list: TCheckListBox;
  i: Integer;
  answer: TModalResult;
begin
  Result := False;
  removeAll := False;
  f := NewAsk(Owner, 'Subtotals', S_(420), S_(440));
  try
    FlatLabel(f, 'At each change in', S_(20), S_(22));
    cKey := TFlatCombo.Create(f);
    cKey.Parent := f;
    cKey.SetBounds(S_(180), S_(16), S_(220), S_(32));
    for i := 0 to names.Count - 1 do cKey.Items.Add(names[i]);
    cKey.ItemIndex := key;
    FlatLabel(f, 'Use', S_(20), S_(66));
    cFunc := TFlatCombo.Create(f);
    cFunc.Parent := f;
    cFunc.SetBounds(S_(180), S_(60), S_(220), S_(32));
    for i := 0 to High(SubtotalNames) do cFunc.Items.Add(SubtotalNames[i].Name);
    cFunc.ItemIndex := func;
    FlatLabel(f, 'Add the total to', S_(20), S_(108));
    list := TCheckListBox.Create(f);
    list.Parent := f;
    list.Font.Height := -S_(14);
    list.SetBounds(S_(20), S_(134), S_(380), S_(196));
    list.Items.Assign(names);
    for i := 0 to list.Count - 1 do list.Checked[i] := chosen.IndexOf(IntToStr(i)) >= 0;
    FlatLabel(f, 'Sort by that column first, so that like entries are together.', S_(20), S_(340)).Font.Color := Theme.Muted;
    FlatButton(f, 'Remove All', S_(20), S_(386), S_(120), False, mrNo);
    FlatButton(f, 'OK', S_(204), S_(386), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(386), S_(90), False, mrCancel);
    answer := f.ShowModal;
    if answer = mrNo then
    begin
      removeAll := True;
      exit(True);
    end;
    if answer <> mrOk then Exit;
    key := cKey.ItemIndex;
    func := cFunc.ItemIndex;
    chosen.Clear;
    for i := 0 to list.Count - 1 do
      if list.Checked[i] then chosen.Add(IntToStr(i));
    Result := (key >= 0) and (chosen.Count > 0);
  finally
    f.Free;
  end;
end;

function ConsolidateDialog(Owner: TComponent; var refs: string; var func: TConsFunc; var top, left: Boolean): Boolean;
var
  f: TAskWindow;
  cFunc: TFlatCombo;
  memo: TMemo;
  cTop, cLeft: TCheckBox;
  k: TConsFunc;
begin
  Result := False;
  f := NewAsk(Owner, 'Consolidate', S_(440), S_(430));
  try
    FlatLabel(f, 'Function', S_(20), S_(22));
    cFunc := TFlatCombo.Create(f);
    cFunc.Parent := f;
    cFunc.SetBounds(S_(130), S_(16), S_(200), S_(32));
    for k := Low(TConsFunc) to High(TConsFunc) do cFunc.Items.Add(ConsFuncNames[k]);
    cFunc.ItemIndex := Ord(func);
    FlatLabel(f, 'Blocks to bring together, one a line', S_(20), S_(64));
    memo := TMemo.Create(f);
    memo.Parent := f;
    memo.Font.Height := -S_(14);
    memo.ScrollBars := ssAutoVertical;
    memo.SetBounds(S_(20), S_(90), S_(400), S_(170));
    memo.Text := refs;
    FlatLabel(f, 'Such as  North!A1:C9  or  ''South End''!A1:C9', S_(20), S_(268)).Font.Color := Theme.Muted;
    cTop := TCheckBox.Create(f);
    cTop.Parent := f;
    cTop.Caption := 'Match by the labels of the top row';
    cTop.SetBounds(S_(20), S_(296), S_(400), S_(26));
    cTop.Checked := top;
    cLeft := TCheckBox.Create(f);
    cLeft.Parent := f;
    cLeft.Caption := 'Match by the labels of the left column';
    cLeft.SetBounds(S_(20), S_(324), S_(400), S_(26));
    cLeft.Checked := left;
    FlatButton(f, 'OK', S_(224), S_(376), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(330), S_(376), S_(90), False, mrCancel);
    f.KeyPreview := False;
    f.ActiveControl := memo;
    if f.ShowModal <> mrOk then exit;
    CloseFlatPopups;
    refs := memo.Text;
    func := TConsFunc(cFunc.ItemIndex);
    top := cTop.Checked;
    left := cLeft.Checked;
    Result := True;
  finally
    f.Free;
  end;
end;

function SparklineDialog(Owner: TComponent; var data, at: string; var kind: Integer; var ends, negative: Boolean): Boolean;
var
  f: TAskWindow;
  eData, eAt: TEdit;
  cKind: TFlatCombo;
  cEnds, cNeg: TCheckBox;
begin
  Result := False;
  f := NewAsk(Owner, 'Sparklines', S_(420), S_(300));
  try
    FlatLabel(f, 'Numbers to draw', S_(20), S_(22));
    eData := FlatField(f, S_(200), S_(16), S_(200));
    eData.Text := data;
    FlatLabel(f, 'Draw them in', S_(20), S_(66));
    eAt := FlatField(f, S_(200), S_(60), S_(200));
    eAt.Text := at;
    FlatLabel(f, 'Kind', S_(20), S_(110));
    cKind := TFlatCombo.Create(f);
    cKind.Parent := f;
    cKind.SetBounds(S_(200), S_(104), S_(200), S_(32));
    cKind.Items.Add('Line');
    cKind.Items.Add('Columns');
    cKind.Items.Add('Gain or loss');
    cKind.ItemIndex := kind;
    cEnds := TCheckBox.Create(f);
    cEnds.Parent := f;
    cEnds.Caption := 'Mark the highest and lowest';
    cEnds.SetBounds(S_(20), S_(154), S_(380), S_(26));
    cEnds.Checked := ends;
    cNeg := TCheckBox.Create(f);
    cNeg.Parent := f;
    cNeg.Caption := 'Show values below zero in red';
    cNeg.SetBounds(S_(20), S_(184), S_(380), S_(26));
    cNeg.Checked := negative;
    FlatButton(f, 'OK', S_(204), S_(246), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(246), S_(90), False, mrCancel);
    f.ActiveControl := eAt;
    if f.ShowModal <> mrOk then exit;
    CloseFlatPopups;
    data := Trim(eData.Text);
    at := Trim(eAt.Text);
    kind := cKind.ItemIndex;
    ends := cEnds.Checked;
    negative := cNeg.Checked;
    Result := True;
  finally
    f.Free;
  end;
end;

end.

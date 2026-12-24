program compare;
{$mode objfpc}{$H+}
{ For the sample workbooks (see run.sh):  compare <book.xlsx> <inputs.tsv> <values.tsv>
  Types the numbers Excel typed, calculates, and compares every formula with what Excel got. 
  }

uses
  cwstring, SysUtils, Classes, Math, uSheet, uWorkbook, uCalc, uXlsx, uFormula, uLimits;

const
  Shown = 12;

var
  book: TWorkbook;
  calc: TCalc;
  left, inputs, values: TStringList;
  i: Integer;

function Plain(const s: string): string;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(s) do
  begin
    if (s[i] = '\') and (i < Length(s)) then
    begin
      Inc(i);
      case s[i] of 'n': Result := Result + #10; 't': Result := Result + #9; else Result := Result + s[i]; end;
    end
    else Result := Result + s[i];
    Inc(i);
  end;
end;

function SheetCalled(const name: string): TSheet;
var
  i: Integer;
begin
  for i := 0 to book.Count - 1 do
    if SameText(book.Names[i], name) then exit(book[i]);
  Result := nil;
end;

function ColName(c: Integer): string;
begin
  Result := '';
  while c > 0 do
  begin
    Result := Chr(Ord('A') + (c - 1) mod 26) + Result;
    c := (c - 1) div 26;
  end;
end;

function Changes(const raw: string): Boolean;
var
  u: string;
begin
  u := UpperCase(raw);
  Result := (Pos('NOW(', u) > 0) or (Pos('TODAY(', u) > 0) or (Pos('RAND', u) > 0);
end;

function SameRaw(const raw, kind, want: string): Boolean;
var
  x, y: Double;
begin
  if kind = 's' then Result := (raw = want) or (raw = '''' + want) or (raw = '"' + want)
  else Result := TryStrToFloat(raw, x) and TryStrToFloat(want, y) and (Abs(x - y) <= 1e-7 * Max(1, Abs(y)));
end;

procedure Compare(const title: string);
var
  f: TStringList;
  line, got, want: string;
  i, total, same, unread, changing, held: Integer;
  sh: TSheet;
  cell: TCell;
  x, y: Double;
  ok: Boolean;
begin
  total := 0; same := 0; unread := 0; changing := 0; held := 0;
  f := TStringList.Create;
  f.Delimiter := #9;
  f.StrictDelimiter := True;
  f.QuoteChar := #1;
  for i := 0 to values.Count - 1 do
  begin
    line := values[i];
    f.DelimitedText := line;
    if f.Count < 4 then continue;
    while f.Count < 5 do f.Add('');
    sh := SheetCalled(Plain(f[0]));
    if sh = nil then continue;
    Inc(total);
    cell := sh.Find(StrToInt(f[1]), StrToInt(f[2]));
    { (and an empty text there leaves no cell at all) }
    { blank in Excel and blank here: nothing to compare (the recording lists the covered cells of a merge) }
    if (cell = nil) and (f[3] = 's') and (f[4] = '') then begin Dec(total); continue; end;
    { (a cell of an array formula's block holds its value and no formula of its own) }
    if (cell <> nil) and (cell.Formula = nil) and SameRaw(cell.Raw, f[3], Plain(f[4])) then begin Inc(held); continue; end;
    if (cell = nil) or (cell.Formula = nil) then
    begin
      Inc(unread);
      if (unread <= 3) or (ParamCount > 3) then
      begin
        got := '';
        if cell <> nil then got := cell.Raw;
        WriteLn('  not a formula here: ', Plain(f[0]), '!', ColName(StrToInt(f[2])), f[1], '  holds ', Copy(got, 1, 80));
      end;
      continue;
    end;
    if Changes(cell.Raw) then begin Inc(changing); continue; end;
    { a formula shown as text is written the program's own way (; between arguments, ARRAYFORMULA) and not Excel's }
    if Pos('=FORMULATEXT(', UpperCase(cell.Raw)) = 1 then begin Dec(total); continue; end;
    { #NAME?: a function Excel does not have (workbooks written by another program) }
    if (f[3] = 'e') and (f[4] = '-2146826259') then begin Dec(total); continue; end;
    want := Plain(f[4]);
    got := '';
    ok := False;
    case f[3] of
      'n', 'b':
        begin
          y := StrToFloat(want);
          x := cell.Val.Num;
          ok := (cell.Val.Kind = vkNum) and (Abs(x - y) <= 1e-7 * Max(1, Abs(y)));
        end;
      'e': ok := cell.Val.Kind in [vkErr, vkNA];
      's': ok := ((cell.Val.Kind = vkStr) and (cell.Val.Str = want)) or (cell.Val.IsEmpty and (want = ''));
    end;
    if ok then begin Inc(same); continue; end;
    case cell.Val.Kind of
      vkNum: got := FloatToStr(cell.Val.Num);
      vkStr: got := '"' + cell.Val.Str + '"';
      vkNA: got := '#N/A';
      vkErr: got := '#error ' + IntToStr(cell.Val.ErrCode);
    end;
    if (total - same - unread - changing - held <= Shown) or (ParamCount > 3) then
      WriteLn('  ', Plain(f[0]), '!', ColName(StrToInt(f[2])), f[1], '  ', Copy(cell.Raw, 1, 90), '  Excel ', Copy(want, 1, 30), '  here ', Copy(got, 1, 30));
  end;
  f.Free;
  WriteLn(title, ': ', same, ' of ', total - changing, ' formulas the same; ', total - same - unread - changing - held,
    ' differ, ', unread, ' not read, ', held, ' held as values that agree', '  (', changing, ' that change by themselves left out)');
end;

procedure TypeInputs;
var
  f: TStringList;
  i: Integer;
  sh: TSheet;
  cell: TCell;
  x, y: Double;
begin
  f := TStringList.Create;
  f.Delimiter := #9;
  f.StrictDelimiter := True;
  f.QuoteChar := #1;
  for i := 0 to inputs.Count - 1 do
  begin
    f.DelimitedText := inputs[i];
    if f.Count < 4 then continue;
    sh := SheetCalled(Plain(f[0]));
    if sh = nil then continue;
    sh.Put(StrToInt(f[1]), StrToInt(f[2]), f[3]);
  end;
  f.Free;
end;

begin
  DefaultFormatSettings.DecimalSeparator := '.';
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;         { (as the window has them) }
  MaxRow := HardMaxRow;
  book := TWorkbook.Create;
  book.Add('x');
  left := TStringList.Create;
  inputs := TStringList.Create;
  values := TStringList.Create;
  inputs.LoadFromFile(ParamStr(2));
  values.LoadFromFile(ParamStr(3));
  { (a byte order mark is not part of the first sheet's name) }
  for i := 0 to 0 do
  begin
    if (inputs.Count > 0) and (Copy(inputs[0], 1, 3) = #$EF#$BB#$BF) then inputs[0] := Copy(inputs[0], 4, MaxInt);
    if (values.Count > 0) and (Copy(values[0], 1, 3) = #$EF#$BB#$BF) then values[0] := Copy(values[0], 4, MaxInt);
  end;
  LoadXlsx(book, ParamStr(1), left);
  for i := 0 to left.Count - 1 do WriteLn('  left out: ', left[i]);
  calc := TCalc.CreateBook(book);
  calc.Recalc;                { (the workbook as it was, so a circle starts from where Excel's did) }
  TypeInputs;
  calc.Recalc;
  Compare('with ' + IntToStr(inputs.Count) + ' numbers changed');
end.

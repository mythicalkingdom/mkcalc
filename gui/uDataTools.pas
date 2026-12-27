unit uDataTools;
{$mode objfpc}{$H+}
{ Data > Remove Duplicates and Data > Text to Columns: the work, and the windows that ask how. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, CheckLst, uTheme, uFlat, uSheet, uLimits, uEditOps, uCsv;

{ removes the rows of the block that repeat an earlier one in the chosen columns (sheet columns; compared as they show,
  capitals aside).  The rows kept move up.  Returns how many went; msg says why nothing could be done }
function RemoveDuplicateRows(sh: TSheet; g: TRange; const cols: array of Integer; hasHeader: Boolean; out msg: string): Integer;

{ cuts the text of each cell of column g.C1 (rows g.R1..g.R2) at the separators and writes the pieces from (g.R1, g.C1)
  rightwards, as if typed.  together: separators side by side count as one.  Formulas are left alone.
  Returns the number of columns the widest row took }
function SplitColumn(sh: TSheet; const g: TRange; const seps: string; together: Boolean): Integer;
{ how many cells to the right of the column already hold something the pieces would write over }
function SplitWouldCover(sh: TSheet; const g: TRange; const seps: string; together: Boolean): Integer;

function DuplicatesDialog(Owner: TComponent; names: TStrings; var header: Boolean; chosen: TStrings): Boolean;
function SplitDialog(Owner: TComponent; const sample: string; out seps: string; out together: Boolean): Boolean;
{ the width or height to give the selected columns or rows: mrOk with value as typed, mrYes for the usual size
  (shown as usual), else mrCancel }
function SizeDialog(Owner: TComponent; const what, usual: string; var value: string): TModalResult;
{ File > Export JSON: headings and onlySelection come in as suggested and go out as chosen; hasSelection: more than one
  cell is selected }
function JsonDialog(Owner: TComponent; var headings, onlySelection: Boolean; hasSelection: Boolean): Boolean;

implementation

procedure Pieces(const line, seps: string; together: Boolean; parts: TStrings);
var
  k: Integer;
  cur: string;
  quoted, was: Boolean;
begin
  parts.Clear;
  cur := '';
  quoted := False;
  was := False;
  k := 1;
  while k <= Length(line) do
  begin
    if quoted then
    begin
      if line[k] <> '"' then cur := cur + line[k]
      else if (k < Length(line)) and (line[k + 1] = '"') then begin cur := cur + '"'; Inc(k); end
      else quoted := False;
    end
    else if (line[k] = '"') and (cur = '') then begin quoted := True; was := True; end
    else if Pos(line[k], seps) > 0 then
    begin
      if not together or (cur <> '') or was or (parts.Count = 0) then parts.Add(cur);
      cur := '';
      was := False;
    end
    else cur := cur + line[k];
    Inc(k);
  end;
  parts.Add(cur);
end;

function TextAt(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
begin
  Result := '';
  cell := sh.Find(r, c);
  if (cell = nil) or (cell.Formula <> nil) then Exit;
  Result := CellText(sh, r, c, True);
end;

function SplitWouldCover(sh: TSheet; const g: TRange; const seps: string; together: Boolean): Integer;
var
  parts: TStringList;
  r, i: Integer;
  cell: TCell;
begin
  Result := 0;
  parts := TStringList.Create;
  try
    for r := g.R1 to g.R2 do
    begin
      if TextAt(sh, r, g.C1) = '' then Continue;
      Pieces(TextAt(sh, r, g.C1), seps, together, parts);
      for i := 1 to parts.Count - 1 do
      begin
        cell := sh.Find(r, g.C1 + i);
        if (cell <> nil) and ((cell.Formula <> nil) or (CellText(sh, r, g.C1 + i, True) <> '')) then Inc(Result);
      end;
    end;
  finally
    parts.Free;
  end;
end;

function SplitColumn(sh: TSheet; const g: TRange; const seps: string; together: Boolean): Integer;
var
  parts: TStringList;
  r, i: Integer;
  s: string;
  d: Double;
begin
  Result := 0;
  parts := TStringList.Create;
  try
    for r := g.R1 to g.R2 do
    begin
      if TextAt(sh, r, g.C1) = '' then Continue;
      Pieces(TextAt(sh, r, g.C1), seps, together, parts);
      if parts.Count > Result then Result := parts.Count;
      for i := 0 to parts.Count - 1 do
      begin
        if g.C1 + i > MaxCol then Break;
        s := Trim(parts[i]);
        { a piece never becomes a formula }
        if (s <> '') and (s[1] in ['=', '@', '+']) and not TryStrToFloat(s, d) then s := '''' + s;
        sh.Put(r, g.C1 + i, s);
      end;
    end;
  finally
    parts.Free;
  end;
end;

function RemoveDuplicateRows(sh: TSheet; g: TRange; const cols: array of Integer; hasHeader: Boolean; out msg: string): Integer;
var
  seen: TStringList;
  keep: array of Integer;
  i, k, n, p, at: Integer;
  sig: string;
begin
  Result := 0;
  msg := '';
  if hasHeader then Inc(g.R1);
  n := g.R2 - g.R1 + 1;
  if (n < 2) or (Length(cols) = 0) then Exit;
  SetLength(keep, n);
  p := 0;
  seen := TStringList.Create;
  try
    seen.Sorted := True;
    seen.CaseSensitive := True;
    for i := 0 to n - 1 do
    begin
      sig := '';
      for k := 0 to High(cols) do sig := sig + UpperCase(CellText(sh, g.R1 + i, cols[k], True)) + #1;
      if seen.Find(sig, at) then Continue;
      seen.Add(sig);
      keep[p] := i;
      Inc(p);
    end;
  finally
    seen.Free;
  end;
  if p = n then Exit;
  for i := p to n - 1 do keep[i] := -1;
  msg := ReorderRows(sh, g, keep);
  if msg = '' then Result := n - p;
end;

{ ---------------------------------------------------------------- the windows }

type
  TToolWindow = class(TForm)
  public
    Seps: array[0..3] of TCheckBox;
    Together: TCheckBox;
    Other: TEdit;
    Preview: TLabel;
    Sample: string;
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure Changed(Sender: TObject);
    function Chosen: string;
  end;

procedure TToolWindow.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = 27 then ModalResult := mrCancel
  else if Key = 13 then ModalResult := mrOk
  else Exit;
  Key := 0;
end;

function TToolWindow.Chosen: string;
const
  Ch: array[0..3] of Char = (#9, ';', ',', ' ');
var
  i: Integer;
begin
  Result := '';
  for i := 0 to 3 do
    if Seps[i].Checked then Result := Result + Ch[i];
  if Other.Text <> '' then Result := Result + Other.Text[1];
end;

procedure TToolWindow.Changed(Sender: TObject);
var
  parts: TStringList;
  i: Integer;
  s: string;
begin
  parts := TStringList.Create;
  try
    Pieces(Sample, Chosen, Together.Checked, parts);
    s := '';
    for i := 0 to parts.Count - 1 do
    begin
      if i > 0 then s := s + '   |   ';
      s := s + parts[i];
    end;
    Preview.Caption := Copy(s, 1, 60);
  finally
    parts.Free;
  end;
end;

function NewWindow(Owner: TComponent; const title: string; w, h: Integer): TToolWindow;
begin
  Result := TToolWindow.CreateNew(Owner);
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

function Tick(f: TForm; const caption: string; x, y: Integer; checked: Boolean): TCheckBox;
begin
  Result := TCheckBox.Create(f);
  Result.Parent := f;
  Result.Caption := caption;
  Result.Font.Height := -S_(15);
  Result.SetBounds(x, y, S_(190), S_(24));
  Result.Checked := checked;
end;

function DuplicatesDialog(Owner: TComponent; names: TStrings; var header: Boolean; chosen: TStrings): Boolean;
var
  f: TToolWindow;
  list: TCheckListBox;
  cHead: TCheckBox;
  i: Integer;
begin
  Result := False;
  f := NewWindow(Owner, 'Remove Duplicates', S_(400), S_(400));
  try
    FlatLabel(f, 'Rows are the same when these columns are the same:', S_(20), S_(14));
    list := TCheckListBox.Create(f);
    list.Parent := f;
    list.Font.Height := -S_(14);
    list.SetBounds(S_(20), S_(42), S_(360), S_(248));
    list.Items.Assign(names);
    for i := 0 to list.Count - 1 do list.Checked[i] := True;
    cHead := Tick(f, 'First row is a header', S_(20), S_(302), header);
    FlatButton(f, 'OK', S_(184), S_(346), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(290), S_(346), S_(90), False, mrCancel);
    if f.ShowModal <> mrOk then Exit;
    header := cHead.Checked;
    chosen.Clear;
    for i := 0 to list.Count - 1 do
      if list.Checked[i] then chosen.Add(IntToStr(i));
    Result := chosen.Count > 0;
  finally
    f.Free;
  end;
end;

function SplitDialog(Owner: TComponent; const sample: string; out seps: string; out together: Boolean): Boolean;
const
  Names_: array[0..3] of string = ('Tab', 'Semicolon', 'Comma', 'Space');
var
  f: TToolWindow;
  i: Integer;
begin
  Result := False;
  seps := '';
  together := False;
  f := NewWindow(Owner, 'Text to Columns', S_(420), S_(320));
  try
    FlatLabel(f, 'Cut the text at:', S_(20), S_(14));
    for i := 0 to 3 do
      f.Seps[i] := Tick(f, Names_[i], S_(20) + (i mod 2) * S_(200), S_(42) + (i div 2) * S_(30), False);
    { the separator the first cell seems to use }
    if Pos(#9, sample) > 0 then f.Seps[0].Checked := True
    else if Pos(';', sample) > 0 then f.Seps[1].Checked := True
    else if Pos(',', sample) > 0 then f.Seps[2].Checked := True
    else f.Seps[3].Checked := True;
    FlatLabel(f, 'Other:', S_(20), S_(112));
    f.Other := TEdit.Create(f);
    f.Other.Parent := f;
    f.Other.Font.Height := -S_(15);
    f.Other.MaxLength := 1;
    f.Other.SetBounds(S_(80), S_(106), S_(60), S_(30));
    f.Together := Tick(f, 'Side by side count as one', S_(20), S_(148), f.Seps[3].Checked);
    f.Together.Width := S_(380);
    FlatLabel(f, 'The first cell becomes:', S_(20), S_(186));
    f.Sample := sample;
    f.Preview := FlatLabel(f, '', S_(20), S_(214));
    for i := 0 to 3 do f.Seps[i].OnChange := @f.Changed;
    f.Other.OnChange := @f.Changed;
    f.Together.OnChange := @f.Changed;
    f.Changed(nil);
    FlatButton(f, 'OK', S_(204), S_(266), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(266), S_(90), False, mrCancel);
    if f.ShowModal <> mrOk then Exit;
    seps := f.Chosen;
    together := f.Together.Checked;
    Result := seps <> '';
  finally
    f.Free;
  end;
end;

function JsonDialog(Owner: TComponent; var headings, onlySelection: Boolean; hasSelection: Boolean): Boolean;
var
  f: TToolWindow;
  cHead, cSel: TCheckBox;
begin
  Result := False;
  f := NewWindow(Owner, 'Export JSON', S_(420), S_(200));
  try
    FlatLabel(f, 'Each row becomes an object, with the values shown here.', S_(20), S_(14));
    cHead := Tick(f, 'First row is column headings', S_(20), S_(48), headings);
    cHead.Width := S_(380);
    cSel := Tick(f, 'Only the selected cells', S_(20), S_(84), onlySelection and hasSelection);
    cSel.Width := S_(380);
    cSel.Enabled := hasSelection;
    FlatButton(f, 'Export...', S_(204), S_(146), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(310), S_(146), S_(90), False, mrCancel);
    if f.ShowModal <> mrOk then Exit;
    headings := cHead.Checked;
    onlySelection := cSel.Checked;
    Result := True;
  finally
    f.Free;
  end;
end;

function SizeDialog(Owner: TComponent; const what, usual: string; var value: string): TModalResult;
var
  f: TToolWindow;
  e: TEdit;
begin
  f := NewWindow(Owner, what, S_(360), S_(150));
  try
    FlatLabel(f, what + ':', S_(20), S_(24));
    e := FlatField(f, S_(150), S_(18), S_(190));
    e.Text := value;
    FlatButton(f, 'Default (' + usual + ')', S_(20), S_(96), S_(120), False, mrYes);
    FlatButton(f, 'OK', S_(150), S_(96), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(250), S_(96), S_(90), False, mrCancel);
    f.ActiveControl := e;
    e.SelectAll;
    Result := f.ShowModal;
    if Result = mrOk then value := e.Text;
  finally
    f.Free;
  end;
end;

end.

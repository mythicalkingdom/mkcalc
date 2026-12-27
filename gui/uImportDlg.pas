{ SPDX-License-Identifier: GPL-3.0-or-later }
unit uImportDlg;
{$mode objfpc}{$H+}
{ The window that says how a text file (CSV, TSV) is to be read: separator, quotes, encoding, decimal mark, the
  first line, and what each column is, with the start of the file shown as it will come in. }

interface

uses
  Classes, uCsv;

type
  TTextImport = record
    Options: TCsvOptions;
    Encoding: TCsvEncoding;
  end;
  PTextImport = ^TTextImport;

{ how a file is read when nothing is asked }
function UsualImport(const fileName: string): TTextImport;
{ bytes: the file.  setup comes in as suggested and goes out as chosen; ask: show this window when a text file is
  opened.  False when cancelled }
function ImportDialog(Owner: TComponent; const fileName, bytes: string; var setup: TTextImport; var ask: Boolean): Boolean;

implementation

uses
  SysUtils, Math, Forms, Controls, StdCtrls, ExtCtrls, Grids, Graphics, LCLType, uTheme, uFlat, uSheet, uWorkbook,
  uCalc, uFormula, uLimits;

const
  PreviewRows = 60;
  PreviewCols = 100;
  Delimiters: array[0..5] of Char = (#0, ',', ';', #9, '|', ' ');
  Quotes: array[0..2] of Char = ('"', '''', #0);
  TypeNames: array[TCsvColumn] of string = ('General', 'Text', 'Number', 'Date M/D/Y', 'Date D/M/Y', 'Date Y/M/D',
    'Left out');

type
  TImportForm = class(TForm)
  public
    Sample: string;               { the start of the file, whole lines }
    Setup: TTextImport;
    CSep, CQuote, CCode, CPoint, CType: TFlatCombo;
    EOther, ELine: TEdit;
    Trimmed, Merged, Ask: TCheckBox;
    Found: TLabel;
    Grid: TStringGrid;
    Filling: Boolean;
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure Changed(Sender: TObject);
    procedure TypeChosen(Sender: TObject);
    procedure Moved(Sender: TObject);
    procedure Look(Sender: TObject; aCol, aRow: Integer; aState: TGridDrawState);
    procedure Gather;
    procedure Show_;
  end;

function UsualImport(const fileName: string): TTextImport;
begin
  Result.Options := DefaultCsvOptions;
  Result.Encoding := ceAuto;
  if LowerCase(ExtractFileExt(fileName)) = '.tsv' then Result.Options.Delimiter := #9;
end;

procedure TImportForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_ESCAPE then ModalResult := mrCancel
  else if Key = VK_RETURN then ModalResult := mrOk
  else Exit;
  Key := 0;
end;

{ the controls into Setup (the column types are there already) }
procedure TImportForm.Gather;
begin
  with Setup.Options do
  begin
    if CSep.ItemIndex <= High(Delimiters) then Delimiter := Delimiters[CSep.ItemIndex]
    else if EOther.Text <> '' then Delimiter := EOther.Text[1]
    else Delimiter := #0;
    Quote := Quotes[Max(0, CQuote.ItemIndex)];
    DecimalComma := CPoint.ItemIndex = 1;
    FirstLine := Max(1, StrToIntDef(Trim(ELine.Text), 1));
    TrimSpaces := Trimmed.Checked;
    MergeDelimiters := Merged.Checked;
  end;
  if CCode.ItemIndex >= 0 then Setup.Encoding := TCsvEncoding(CCode.ItemIndex);
end;

procedure TImportForm.Show_;
var
  decoded, found_: string;
  opt: TCsvOptions;
  book: TWorkbook;
  sh: TSheet;
  calc: TCalc;
  rows: TList;
  r, c, nr, nc, i: Integer;
  d: Char;
  cell: TCell;
begin
  Gather;
  decoded := DecodeText(Sample, Setup.Encoding);
  d := Setup.Options.Delimiter;
  if d = #0 then
  begin
    d := GuessDelimiter(decoded);
    case d of
      ',': found_ := 'a comma';
      ';': found_ := 'a semicolon';
      #9: found_ := 'a tab';
    else
      found_ := 'a bar';
    end;
    Found.Caption := 'Found: ' + found_;
  end
  else Found.Caption := '';
  { how many columns there are }
  nc := 1;
  rows := TList.Create;
  try
    ParseCsv(decoded, d, Setup.Options.Quote, rows, Setup.Options.MergeDelimiters);
    nr := Min(PreviewRows, Max(0, rows.Count - Setup.Options.FirstLine + 1));
    for i := 0 to rows.Count - 1 do
    begin
      nc := Max(nc, TStringList(rows[i]).Count);
      TObject(rows[i]).Free;
    end;
  finally
    rows.Free;
  end;
  nc := Min(nc, PreviewCols);
  { a column left out is still shown, as it is in the file }
  opt := Setup.Options;
  opt.Delimiter := d;
  opt.Columns := Copy(Setup.Options.Columns);
  for i := 0 to High(opt.Columns) do
    if opt.Columns[i] = ccSkip then opt.Columns[i] := ccText;
  book := TWorkbook.Create;
  sh := book.Add('Sheet1');
  calc := TCalc.CreateBook(book);
  Filling := True;
  try
    LoadCsvText(sh, decoded, opt);
    calc.Recalc;
    Grid.ColCount := nc;
    Grid.RowCount := nr + 1;
    for c := 0 to nc - 1 do
    begin
      if c < Length(Setup.Options.Columns) then
        Grid.Cells[c, 0] := ColName(c + 1) + ': ' + TypeNames[Setup.Options.Columns[c]]
      else
        Grid.Cells[c, 0] := ColName(c + 1) + ': ' + TypeNames[ccGeneral];
      for r := 1 to nr do
      begin
        Grid.Cells[c, r] := CellText(sh, r, c + 1, True);
        cell := sh.Find(r, c + 1);
        { marked when it comes in as a number or a date, to be shown to the right as in the sheet }
        Grid.Objects[c, r] := TObject(PtrInt(Ord((cell <> nil) and (cell.Raw <> '') and (cell.Raw[1] <> '''') and
          (cell.Formula = nil))));
      end;
    end;
  finally
    Filling := False;
    calc.Free;
    book.Free;
  end;
  Grid.Invalidate;
  Moved(nil);
end;

procedure TImportForm.Changed(Sender: TObject);
begin
  if Filling then Exit;
  EOther.Enabled := CSep.ItemIndex > High(Delimiters);
  Show_;
end;

{ the type goes to every selected column }
procedure TImportForm.TypeChosen(Sender: TObject);
var
  c, old: Integer;
  sel: TGridRect;
begin
  if Filling or (CType.ItemIndex < 0) then Exit;
  sel := Grid.Selection;
  old := Length(Setup.Options.Columns);
  if sel.Right >= old then SetLength(Setup.Options.Columns, sel.Right + 1);
  for c := Max(0, sel.Left) to sel.Right do Setup.Options.Columns[c] := TCsvColumn(CType.ItemIndex);
  Show_;
  Grid.Selection := sel;
end;

procedure TImportForm.Moved(Sender: TObject);
var
  c: Integer;
begin
  if Filling then Exit;
  c := Grid.Col;
  Filling := True;
  if (c >= 0) and (c < Length(Setup.Options.Columns)) then CType.ItemIndex := Ord(Setup.Options.Columns[c])
  else CType.ItemIndex := 0;
  Filling := False;
end;

procedure TImportForm.Look(Sender: TObject; aCol, aRow: Integer; aState: TGridDrawState);
var
  style: TTextStyle;
begin
  if aRow = 0 then
  begin
    if not (gdSelected in aState) then Grid.Canvas.Brush.Color := Theme.Panel;
    Grid.Canvas.Font.Color := Theme.Muted;
    Exit;
  end;
  if (aCol < Length(Setup.Options.Columns)) and (Setup.Options.Columns[aCol] = ccSkip) then
    Grid.Canvas.Font.Color := Theme.Muted;
  { numbers and dates to the right, as they will be in the sheet }
  style := Grid.Canvas.TextStyle;
  if Grid.Objects[aCol, aRow] <> nil then style.Alignment := taRightJustify;
  Grid.Canvas.TextStyle := style;
end;

function ImportDialog(Owner: TComponent; const fileName, bytes: string; var setup: TTextImport; var ask: Boolean): Boolean;
var
  f: TImportForm;
  i, cut: Integer;
  t: TCsvColumn;

  function Combo(x, y, w: Integer; const items: array of string; index: Integer): TFlatCombo;
  var
    k: Integer;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(S_(x), S_(y), S_(w), S_(32));
    for k := 0 to High(items) do Result.Items.Add(items[k]);
    Result.ItemIndex := index;
  end;

  function Tick(x, y, w: Integer; const caption: string; checked: Boolean): TCheckBox;
  begin
    Result := TCheckBox.Create(f);
    Result.Parent := f;
    Result.Caption := caption;
    Result.Font.Height := -S_(15);
    Result.SetBounds(S_(x), S_(y), S_(w), S_(24));
    Result.Checked := checked;
  end;

begin
  Result := False;
  f := TImportForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Import ' + ExtractFileName(fileName);
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(760);
    f.ClientHeight := S_(560);
    ThemeDialog(f);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    f.Setup := setup;
    f.Setup.Options.Columns := Copy(setup.Options.Columns);
    { the start of the file is enough to look at; UTF-16 is taken whole, a cut could halve a character }
    f.Sample := bytes;
    if (Length(bytes) > 200000) and (Copy(bytes, 1, 2) <> #$FF#$FE) and (Copy(bytes, 1, 2) <> #$FE#$FF) then
    begin
      cut := 200000;
      while (cut > 1) and not (bytes[cut] in [#10, #13]) do Dec(cut);
      if cut > 1 then f.Sample := Copy(bytes, 1, cut);
    end;
    f.Filling := True;

    FlatLabel(f, 'Separator', S_(20), S_(24));
    f.CSep := Combo(130, 16, 200, ['Find it', 'Comma', 'Semicolon', 'Tab', 'Bar  |', 'Space', 'Other'], 0);
    for i := 0 to High(Delimiters) do
      if setup.Options.Delimiter = Delimiters[i] then f.CSep.ItemIndex := i;
    f.EOther := FlatField(f, S_(338), S_(16), S_(60));
    f.EOther.MaxLength := 1;
    f.Found := FlatLabel(f, '', S_(130), S_(52));
    f.Found.Font.Color := Theme.Muted;
    FlatLabel(f, 'Text quote', S_(420), S_(24));
    f.CQuote := Combo(540, 16, 200, ['Double  "', 'Single  ''', 'None'], 0);

    FlatLabel(f, 'Encoding', S_(20), S_(86));
    f.CCode := Combo(130, 78, 200, ['Find it', 'UTF-8', 'Windows-1252'], Ord(setup.Encoding));
    FlatLabel(f, 'Decimal mark', S_(420), S_(86));
    f.CPoint := Combo(540, 78, 200, ['Point  1,234.5', 'Comma  1.234,5'], Ord(setup.Options.DecimalComma));

    FlatLabel(f, 'Start at line', S_(20), S_(130));
    f.ELine := FlatField(f, S_(130), S_(122), S_(80));
    f.ELine.Text := IntToStr(Max(1, setup.Options.FirstLine));
    f.Trimmed := Tick(240, 126, 170, 'Trim spaces', setup.Options.TrimSpaces);
    f.Merged := Tick(420, 126, 320, 'Separators side by side are one', setup.Options.MergeDelimiters);

    FlatLabel(f, 'Column type', S_(20), S_(178));
    f.CType := Combo(130, 170, 200, [], -1);
    for t := Low(TCsvColumn) to High(TCsvColumn) do f.CType.Items.Add(TypeNames[t]);
    f.CType.ItemIndex := 0;
    FlatLabel(f, 'for the selected columns; drag across to select several', S_(344), S_(178)).Font.Color := Theme.Muted;

    f.Grid := TStringGrid.Create(f);
    f.Grid.Parent := f;
    f.Grid.SetBounds(S_(20), S_(212), S_(720), S_(280));
    f.Grid.FixedCols := 0;
    f.Grid.FixedRows := 0;
    f.Grid.ColCount := 1;
    f.Grid.RowCount := 1;
    f.Grid.DefaultColWidth := S_(130);
    f.Grid.DefaultRowHeight := S_(24);
    f.Grid.Font.Height := -S_(14);
    f.Grid.Options := f.Grid.Options + [goRangeSelect, goColSizing] - [goEditing];
    f.Grid.OnPrepareCanvas := @f.Look;

    f.Ask := Tick(20, 516, 420, 'Show this window when opening text files', ask);
    FlatButton(f, 'Import', S_(550), S_(508), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(650), S_(508), S_(90), False, mrCancel);

    f.EOther.Enabled := False;
    f.Filling := False;
    f.Show_;
    f.CSep.OnSelect := @f.Changed;
    f.CQuote.OnSelect := @f.Changed;
    f.CCode.OnSelect := @f.Changed;
    f.CPoint.OnSelect := @f.Changed;
    f.CType.OnSelect := @f.TypeChosen;
    f.EOther.OnChange := @f.Changed;
    f.ELine.OnChange := @f.Changed;
    f.Trimmed.OnChange := @f.Changed;
    f.Merged.OnChange := @f.Changed;
    f.Grid.OnClick := @f.Moved;
    Result := f.ShowModal = mrOk;
    CloseFlatPopups;
    if Result then
    begin
      f.Gather;
      setup := f.Setup;
      ask := f.Ask.Checked;
    end;
  finally
    f.Free;
  end;
end;

end.

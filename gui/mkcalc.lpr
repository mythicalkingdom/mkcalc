program mkcalc;
{$mode objfpc}{$H+}
{ mkcalc - a spreadsheet (Lazarus / LCL) on mksheet, with the look of mkwrite and mkpresent.
  mkcalc --selftest [--shot file.png]  drives the window and checks what it does (headless: xvfb-run). }
uses
  {$IFDEF UNIX}cthreads,{$ENDIF}
  Interfaces, uOfficeCrypt, uControls, uSlicer, uTable, uTableDlg, Forms, SysUtils, Classes, Graphics, Controls, Clipbrd, LCLType, Types,
  uLimits, uFormula, uFuncLib, uSheet, uWorkbook, uStyles, uGrid, uCalcMain, uVersion, uPasteDlg, uTheme, uSheetPdf, uCondFmt, uFlat, uNumFmt, uComplete, uFilter, uValidate, uSheetModel, Process, uQuery, uDbSession, uDbConnList, uDbConn, uQueryDlg, uChart, uChartDlg, uChartPaint, uPreviewDlg, uVbaValue, uVbaRun, uVbaExcel, uVbaProj, uMacroDlg, uSpellDlg, uConsolidate, BGRABitmap, BGRABitmapTypes;

procedure SnapForm(f: TForm; const name: string);
var
  b: TBitmap;
begin
  Application.ProcessMessages;
  b := TBitmap.Create;
  try
    b.Width := f.Width; b.Height := f.Height;
    b.Canvas.CopyRect(Rect(0, 0, b.Width, b.Height), f.Canvas, Rect(0, 0, b.Width, b.Height));
    b.SaveToFile(name);
  finally
    b.Free;
  end;
end;

type
  TValStub = class
    Msg: string;
    Allow: Boolean;
    function Refuse(const Rule: TValRule; const M: string): Boolean;
  end;

  TAboutShot = class
    FileName: string;
    procedure Take(Data: PtrInt);
  end;

var
  MainForm: TMainForm;
  Fails, Total: Integer;
  Shot, Shot2, Dir: string;
  vm: TSheetModel;
  ph, pt: string;
  vr: TValRule;
  ci: Integer;
  AboutShot: TAboutShot;
  ValStub: TValStub;

type
  { answers the Spelling window in a test }
  TTestSpeller = class
    function Ask(const word: string; suggestions: TStrings; out change: string): TSpellAnswer;
  end;

var
  Speller: TTestSpeller;
  Said: string;

function TTestSpeller.Ask(const word: string; suggestions: TStrings; out change: string): TSpellAnswer;
begin
  Said := Said + word + ';';
  change := '';
  if word = 'recieved' then begin change := 'received'; exit(saReplaceAll); end;
  if word = 'paymnt' then begin change := 'payment'; exit(saReplace); end;
  Result := saIgnore;
end;

procedure Check(c: Boolean; const w: string);
begin
  Inc(Total);
  if not c then begin Inc(Fails); WriteLn('FAIL: ', w); end;
end;

var
  FilterBlock: TFilterArea;

procedure Put(r, c: Integer; const text: string);
begin
  MainForm.Grid.SelectCell(r, c);
  MainForm.Grid.TypeText(text);
  MainForm.Grid.CommitEdit;
end;

function Shown(r, c: Integer): string;
begin
  Result := MainForm.Grid.Model.CellText(r, c);
end;

procedure Key(g: TFlatGrid; k: Word; shift: TShiftState);
var
  kk: Word;
begin
  kk := k;
  g.Editor.OnKeyDown(g.Editor, kk, shift);
end;

procedure Snap(const name: string);
var
  b: TBitmap;
begin
  Application.ProcessMessages;
  b := TBitmap.Create;
  try
    b.Width := MainForm.Width; b.Height := MainForm.Height;
    b.Canvas.CopyRect(Rect(0, 0, b.Width, b.Height), MainForm.Canvas, Rect(0, 0, b.Width, b.Height));
    b.SaveToFile(name);
  finally
    b.Free;
  end;
end;

function TValStub.Refuse(const Rule: TValRule; const M: string): Boolean;
begin
  Msg := M;
  Result := Allow;
end;

procedure TAboutShot.Take(Data: PtrInt);
var
  f: TForm;
  b: TBitmap;
begin
  Application.ProcessMessages;
  f := Screen.ActiveForm;
  if (f <> nil) and (f <> MainForm) then
  begin
    b := TBitmap.Create;
    try
      b.Width := f.Width; b.Height := f.Height;
      b.Canvas.CopyRect(Rect(0, 0, b.Width, b.Height), f.Canvas, Rect(0, 0, b.Width, b.Height));
      b.SaveToFile(FileName);
    finally
      b.Free;
    end;
    f.ModalResult := mrCancel;
  end
  else
    Application.QueueAsyncCall(@Take, 0);
end;

{ charts: on the sheet, moved and deleted with the keys, undone, saved and printed }
procedure ChartChecks;
var
  g: TFlatGrid;
  d: TChartDef;
  sh, sh2: TSheet;
  rc, rc2: TRect;
  blk: TRange;
  r, c: Integer;
  fn, pdf: string;
begin
  MainForm.WriteFile(Dir + 'keep.ods');       { saved, so that nothing is asked }
  MainForm.Run(cmNew);
  g := MainForm.Grid;
  Put(0, 0, 'Month'); Put(0, 1, 'North'); Put(0, 2, 'South');
  Put(1, 0, 'Jan'); Put(1, 1, '120'); Put(1, 2, '90');
  Put(2, 0, 'Feb'); Put(2, 1, '150'); Put(2, 2, '95');
  Put(3, 0, 'Mar'); Put(3, 1, '170'); Put(3, 2, '130');
  sh := MainForm.Workbook[0];
  Check(ParseChartRange(MainForm.Workbook, sh, 'A1:C4', sh2, blk) and (sh2 = sh) and (blk.C2 = 3), 'a range of the sheet');
  Check(ParseChartRange(MainForm.Workbook, sh, 'Sheet1.A1:B2', sh2, blk) and (blk.R2 = 2), 'a range with its sheet');
  Check(not ParseChartRange(MainForm.Workbook, sh, 'Nowhere.A1:B2', sh2, blk), 'no such sheet');
  d := NewChart(ckColumn);
  ChartFromBlock(sh, NormRange(1, 1, 4, 3), False, True, True, d);
  d.Name := sh.Layout.NewChartName;
  d.Title := 'Sales';
  d.Row := 2; d.Col := 5;
  sh.Layout.AddChart(d);
  g.Model.Changed;
  Application.ProcessMessages;
  rc := g.ObjectRect(0);
  Check((rc.Right > rc.Left + 200) and (rc.Bottom > rc.Top + 100), 'the chart has a place on the grid');
  g.SelectedObject := 0;
  g.PressKey(VK_RIGHT, [ssShift]);
  g.PressKey(VK_DOWN, [ssShift]);
  rc2 := g.ObjectRect(0);
  Check((rc2.Left > rc.Left) and (rc2.Top > rc.Top) and (rc2.Right - rc2.Left = rc.Right - rc.Left), 'arrow keys move it');
  Check(MainForm.Modified, 'and the workbook is changed');
  MainForm.Run(cmUndo); MainForm.Run(cmUndo);
  rc2 := g.ObjectRect(0);
  Check((rc2.Left = rc.Left) and (rc2.Top = rc.Top), 'undo puts it back');
  { copy, cut and paste }
  g.SelectCell(8, 1);
  g.SelectedObject := 0;
  MainForm.Run(cmCopy);
  g.SelectedObject := -1;
  MainForm.Run(cmPaste);
  Check(sh.Layout.ChartCount = 2, 'a copied chart is pasted: ' + IntToStr(sh.Layout.ChartCount));
  if sh.Layout.ChartCount = 2 then
    Check((sh.Layout.Chart(1).Row = 9) and (sh.Layout.Chart(1).Col = 2) and (sh.Layout.Chart(1).Name <> sh.Layout.Chart(0).Name) and
      (sh.Layout.Chart(1).Title = 'Sales'), 'at the cursor, with a name of its own');
  MainForm.Run(cmPaste);
  Check((sh.Layout.ChartCount = 3) and (sh.Layout.Chart(2).DX = 12), 'again while selected: a little aside');
  MainForm.Run(cmCut);
  Check(sh.Layout.ChartCount = 2, 'Cut takes the chart away');
  g.SelectedObject := -1;
  MainForm.Run(cmPaste);
  Check(sh.Layout.ChartCount = 3, 'and Paste brings it back');
  MainForm.Run(cmUndo); MainForm.Run(cmUndo); MainForm.Run(cmUndo); MainForm.Run(cmUndo);
  Check(sh.Layout.ChartCount = 1, 'each step is undone: ' + IntToStr(sh.Layout.ChartCount));
  { cells copied later are what Paste gives }
  g.SelectedObject := -1;
  g.SelectCell(1, 1);
  MainForm.Run(cmCopy);
  g.SelectCell(10, 1);
  MainForm.Run(cmPaste);
  Check((sh.Layout.ChartCount = 1) and (Shown(10, 1) = '120'), 'a copy of cells takes over the clipboard');
  MainForm.Run(cmUndo);

  g.SelectedObject := 0;
  g.PressKey(VK_DELETE);
  Check(sh.Layout.ChartCount = 0, 'Delete takes it away');
  Check(Shown(1, 1) = '120', 'and leaves the cells');
  MainForm.Run(cmUndo);
  Check(sh.Layout.ChartCount = 1, 'undo brings it back');
  g.SelectedObject := 0;
  g.PressKey(VK_ESCAPE);
  Check(g.SelectedObject = -1, 'Escape lets it go');
  g.SelectCell(2, 0);
  MainForm.Run(cmInsertRow);
  d := sh.Layout.Chart(0);
  Check((d.Series[0].Values.R2 = 5) and (d.Row = 2), 'an inserted row widens the data');
  MainForm.Run(cmUndo);
  Check(sh.Layout.Chart(0).Series[0].Values.R2 = 4, 'and undo narrows it');
  if Shot2 <> '' then
  begin
    g.SelectedObject := 0;
    Snap(Shot2 + '.chart.png');
  end;
  g.SelectedObject := -1;

  { printing: the chart is past the cells with values, and on the pages }
  if Shot2 <> '' then pdf := Shot2 + '.chart.pdf' else pdf := GetTempDir + 'mkcalc-chart-test.pdf';
  Check(MainForm.PrintToPdf(pdf, DefaultSheetPageSetup, False) >= 1, 'printed');
  Check(TSheetModel(g.Model).ChartExtent(r, c) and (c >= 9) and (r >= 10), 'the pages reach the chart: ' + IntToStr(r) + ' ' + IntToStr(c));
  if Shot2 = '' then DeleteFile(pdf);

  fn := GetTempDir + 'mkcalc-chart-test.ods';
  MainForm.WriteFile(fn);
  MainForm.WriteFile(Dir + 'keep.ods');       { saved, so that nothing is asked }
  MainForm.Run(cmNew);
  MainForm.OpenUser(fn);
  Check((MainForm.Workbook[0].Layout.ChartCount = 1) and (MainForm.Workbook[0].Layout.Chart(0).Title = 'Sales') and
    (Length(MainForm.Workbook[0].Layout.Chart(0).Series) = 2), 'saved and opened again');
  Check(MainForm.Grid.ObjectRect(0).Right > 200, 'and shown');
  MainForm.WriteFile(Dir + 'keep.ods');
  DeleteFile(fn);
end;

{ every kind of chart: drawn, printed and saved }
procedure ChartKinds;
var
  g: TFlatGrid;
  sh: TSheet;
  d: TChartDef;
  k: TChartKind;
  B, one: TBGRABitmap;
  n: Integer;
  fn: string;

  procedure Line(r, c: Integer; const cells: array of string);
  var
    i: Integer;
  begin
    for i := 0 to High(cells) do Put(r, c + i, cells[i]);
  end;

begin
  MainForm.WriteFile(Dir + 'keep.ods');
  MainForm.Run(cmNew);
  g := MainForm.Grid;
  Line(0, 0, ['Month', 'North', 'South', 'Target']);
  Line(1, 0, ['Jan', '120', '90', '130']);
  Line(2, 0, ['Feb', '150', '95', '140']);
  Line(3, 0, ['Mar', '170', '130', '150']);
  Line(4, 0, ['Apr', '160', '155', '170']);
  Line(5, 0, ['May', '210', '160', '180']);
  Line(7, 0, ['x', 'Apples', 'size', 'Pears', 'size']);
  Line(8, 0, ['1', '10', '3', '20', '5']);
  Line(9, 0, ['2', '25', '9', '12', '2']);
  Line(10, 0, ['4', '18', '6', '30', '8']);
  Line(12, 0, ['Day', 'Open', 'High', 'Low', 'Close']);
  Line(13, 0, ['Mon', '50', '58', '47', '55']);
  Line(14, 0, ['Tue', '55', '57', '49', '51']);
  Line(15, 0, ['Wed', '51', '63', '50', '62']);
  Line(16, 0, ['Thu', '62', '66', '58', '59']);
  sh := MainForm.Workbook[0];
  B := TBGRABitmap.Create(1500, 960, BGRAWhite);
  n := 0;
  for k := Low(TChartKind) to High(TChartKind) do
  begin
    d := NewChart(k);
    case k of
      ckBubble: ChartFromBlock(sh, NormRange(8, 1, 11, 5), False, True, False, d);
      ckStock: ChartFromBlock(sh, NormRange(13, 1, 17, 5), False, True, True, d);
    else ChartFromBlock(sh, NormRange(1, 1, 6, 4), False, True, True, d);
    end;
    d.Name := 'K' + IntToStr(n);
    d.Title := ChartKindNames[k];
    d.Row := 20 + n * 16; d.Col := 1;
    sh.Layout.AddChart(d);
    one := TBGRABitmap.Create(480, 288, BGRAWhite);
    PaintChart(one, Rect(0, 0, 480, 288), 1.0, MainForm.Workbook, sh, d);
    B.PutImage((n mod 3) * 500 + 10, (n div 3) * 240 + 0, one.Resample(360, 216), dmSet);
    one.Free;
    Inc(n);
  end;
  g.Model.Changed;
  Application.ProcessMessages;
  if Shot2 <> '' then B.SaveToFile(Shot2 + '.kinds.png');
  B.Free;
  Check(MainForm.PrintToPdf(Dir + 'kinds.pdf', DefaultSheetPageSetup, False) >= 2, 'every kind printed');
  fn := Dir + 'kinds.ods';
  MainForm.WriteFile(fn);
  MainForm.Run(cmNew);
  MainForm.OpenUser(fn);
  sh := MainForm.Workbook[0];
  Check(sh.Layout.ChartCount = n, 'every kind saved and opened again: ' + IntToStr(sh.Layout.ChartCount));
  for k := Low(TChartKind) to High(TChartKind) do
    Check((Ord(k) < sh.Layout.ChartCount) and (sh.Layout.Chart(Ord(k)).Kind = k), 'still a ' + ChartKindNames[k]);
  MainForm.WriteFile(Dir + 'keep.ods');
  DeleteFile(fn);
  DeleteFile(Dir + 'kinds.pdf');

  { the variations: percentages, 3D looks, volume }
  if Shot2 <> '' then
  begin
    MainForm.Run(cmNew);
    g := MainForm.Grid;
    Line(0, 0, ['Month', 'North', 'South', 'East']);
    Line(1, 0, ['Jan', '120', '90', '60']);
    Line(2, 0, ['Feb', '150', '95', '75']);
    Line(3, 0, ['Mar', '-40', '130', '90']);
    Line(4, 0, ['Apr', '160', '155', '110']);
    Line(6, 0, ['Day', 'Volume', 'Open', 'High', 'Low', 'Close']);
    Line(7, 0, ['Mon', '1200', '50', '58', '47', '55']);
    Line(8, 0, ['Tue', '900', '55', '57', '49', '51']);
    Line(9, 0, ['Wed', '2100', '51', '63', '50', '62']);
    Line(10, 0, ['Thu', '1500', '62', '66', '58', '59']);
    sh := MainForm.Workbook[0];
    B := TBGRABitmap.Create(1500, 960, BGRAWhite);
    for n := 0 to 11 do
    begin
      case n of
        0, 3: k := ckColumn;
        1, 4: k := ckBar;
        2, 7: k := ckArea;
        5: k := ckColumnLine;
        6: k := ckLine;
        8, 9: k := ckPie;
      else k := ckStock;
      end;
      d := NewChart(k);
      if k = ckStock then ChartFromBlock(sh, NormRange(7, 1, 11, 6), False, True, True, d)
      else ChartFromBlock(sh, NormRange(1, 1, 5, 4), False, True, True, d);
      d.Stacked := n in [0, 1, 2, 5];
      d.Percent := n in [0, 1, 2];
      d.Depth := n in [3, 4, 6, 7, 8];
      d.Volume := k = ckStock;
      d.Labels := n in [0, 3, 9];
      d.Title := ChartKindNames[k];
      if d.Percent then d.Title := d.Title + ', percent';
      if d.Depth then d.Title := d.Title + ', 3D';
      if d.Volume then d.Title := 'Stock with volume';
      if n = 11 then d.Depth := True;          { no such look: it stays flat }
      one := TBGRABitmap.Create(480, 288, BGRAWhite);
      PaintChart(one, Rect(0, 0, 480, 288), 1.0, MainForm.Workbook, sh, d);
      B.PutImage((n mod 3) * 500 + 10, (n div 3) * 240, one.Resample(480, 232), dmSet);
      one.Free;
    end;
    B.SaveToFile(Shot2 + '.vars.png');
    B.Free;
    MainForm.WriteFile(Dir + 'keep.ods');
  end;
end;

var
  PreviewSeen: Integer;

procedure ProbePreview(f: TPreviewForm);
var
  i: Integer;
begin
  PreviewSeen := f.Count;
  if Shot2 <> '' then
  begin
    SnapForm(f, Shot2 + '.preview.png');
    if f.Count > 1 then
    begin
      f.ShowPage(f.Count - 1);
      Application.ProcessMessages;
      SnapForm(f, Shot2 + '.preview2.png');
    end;
  end;
  for i := 0 to f.Count do f.ShowPage(i);
  Check(f.Page = f.Count - 1, 'the preview does not go past the last page');
end;

{$I ../mksheet/tests/vbafixture.inc}

{ a macro run as from the window, with no boxes shown, and taken back with Undo }
procedure MacroChecks;
const
  Src: AnsiString = 'Sub Report()'#10'Range("A1") = "Total"'#10'Range("B1").Formula = "=2*21"'#10'ActiveSheet.Name = "Done"'#10 +
    'Worksheets.Add'#10'MsgBox "ok"'#10'End Sub'#10;

  { column B of the data table below }
  function Shown(r: Integer): string;
  var
    x: TCell;
  begin
    x := TSheetModel(MainForm.Grid.Model).Sheet.Find(r + 1, 2);
    if x = nil then Result := '' else Result := x.Raw;
  end;

var
  s: string;
  fb: TFormButton;
  k: Integer;
  book: TWorkbook;
  host: TGuiMacroHost;
  runner: TVbaRunner;
  mods: TVbaModules;
  count, i: Integer;
  name: string;
  before, start: string;
  sheets_: AnsiString;

  function Names_(b: TWorkbook): string;
  var
    k: Integer;
  begin
    Result := b.Names[0];
    for k := 1 to b.Count - 1 do Result := Result + ',' + b.Names[k];
  end;

  procedure Run_(const macro: string);
  var
    k: Integer;
  begin
    host := TGuiMacroHost.CreateGui(MainForm, MainForm.Workbook, nil, MainForm.Workbook[0]);
    host.Quiet := True;
    runner := TVbaRunner.Create(host);
    host.Pool := runner.Pool;
    for k := 0 to High(mods) do runner.AddModule(mods[k].Name, mods[k].Source);
  end;

var
  at: Integer;
begin
  MainForm.Run(cmNew);
  book := MainForm.Workbook;
  book.Macros := Fixture(Src);
  mods := ReadVbaProject(book.Macros);
  count := book.Count;
  name := book.Names[0];
  Run_('Report');
  host.Calc := MainForm.Calculator;
  try
    MainForm.RunMacroNamed(host, runner, 'Report', 'Report');
  finally
    runner.Free;
    host.Free;
  end;
  Application.ProcessMessages;
  book := MainForm.Workbook;
  Check(MainForm.MacroError = '', 'the macro ran: ' + MainForm.MacroError);
  Check((book.Count = count + 1) and (book.Find('Done') <> nil), 'it renamed a sheet and added one');
  i := book.IndexOf(book.Find('Done'));
  Check((book[i].Find(1, 2) <> nil) and (book[i].Find(1, 2).Val.Num = 42), 'and wrote a formula');
  MainForm.Run(cmUndo);
  Application.ProcessMessages;
  Check((book.Count = count) and (book.Names[0] = name) and (book[0].Find(1, 1) = nil), 'one Undo takes the whole run back');
  MainForm.Run(cmRedo);
  Application.ProcessMessages;
  Check((book.Count = count + 1) and (book.Find('Done') <> nil) and (book.Find('Done').Find(1, 1) <> nil), 'and Redo does it again');
  MainForm.Run(cmUndo);

  { a data table: made from the selection, followed when an input changes, gone when cleared }
  k := MainForm.Workbook.Count;
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '2'); Put(1, 0, '=A1*10');
  Put(3, 1, '=A2'); Put(4, 0, '3'); Put(5, 0, '4');
  MainForm.Grid.SelectCell(3, 0);
  MainForm.Grid.SelectCell(5, 1, True);
  s := MainForm.MakeDataTable('', 'A1');
  Check(s = '', 'a data table is made: ' + s);
  Check(Shown(4) + ' ' + Shown(5) = '30 40', 'and worked out: ' + Shown(4) + ' ' + Shown(5));
  MainForm.Grid.SelectCell(4, 1);
  MainForm.Grid.SelectCell(5, 1, True);
  MainForm.Run(cmClear);
  Check((Shown(4) = '') and (Shown(5) = ''), 'clearing all its answers takes it away');
  MainForm.Run(cmUndo);
  Check(Shown(5) = '40', 'and Undo brings it back');
  while MainForm.Workbook.Count > k do MainForm.Run(cmUndo);

  { a name for a calculation, made and taken back }
  k := MainForm.Workbook.Count;
  MainForm.Run(cmInsertSheet);
  Check(MainForm.Workbook.SetNamedFormula('TaxRate', '=0.07', TSheetModel(MainForm.Grid.Model).Sheet) = '', 'a named constant is made');
  Put(0, 0, '=100*TaxRate');
  Check(Abs(TSheetModel(MainForm.Grid.Model).Sheet.Find(1, 1).Val.Num - 7) < 1e-9, 'and used in a formula');
  MainForm.Workbook.ClearKeptNames;
  while MainForm.Workbook.Count > k do MainForm.Run(cmUndo);

  { a filtered list: copying, clearing and filling leave the rows taken away alone }
  k := MainForm.Workbook.Count;
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'Kind'); Put(0, 1, 'Qty');
  Put(1, 0, 'a'); Put(1, 1, '1'); Put(2, 0, 'b'); Put(2, 1, '2'); Put(3, 0, 'a'); Put(3, 1, '3');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(3, 1, True);
  MainForm.Run(cmAutoFilter);
  with TSheetModel(MainForm.Grid.Model).Sheet do
  begin
    Check(FilterAreaAt(TSheetModel(MainForm.Grid.Model).Sheet, 1, 1, FilterBlock), 'the list has its buttons');
    SetAreaCriterion(TSheetModel(MainForm.Grid.Model).Sheet, FilterBlock, 1, 'a', True);
    ApplyFilters(TSheetModel(MainForm.Grid.Model).Sheet, FilterBlock);
    Check(Layout.RowHidden(3), 'the list is filtered');
    MainForm.Grid.SelectCell(1, 0);
    MainForm.Grid.SelectCell(3, 1, True);
    MainForm.Run(cmCopy);
    MainForm.Grid.SelectCell(1, 3);
    MainForm.Run(cmPaste);
    Check((Find(2, 5).Raw = '1') and (Find(3, 5).Raw = '3') and (Find(4, 5) = nil), 'only the shown rows are pasted');
    MainForm.Grid.SelectCell(4, 1);
    MainForm.Run(cmAutoSum);
    MainForm.Grid.CommitEdit;
    Check((Find(5, 2) <> nil) and (Pos('SUBTOTAL(9', UpperCase(Find(5, 2).Raw)) > 0) and (Find(5, 2).Val.Num = 4),
      'AutoSum under a filtered list totals what is shown');
    MainForm.Grid.SelectCell(1, 1);
    MainForm.Grid.SelectCell(3, 1, True);
    MainForm.Run(cmClear);
    Check((Find(3, 2).Raw = '2') and ((Find(2, 2) = nil) or (Find(2, 2).Raw = '')), 'clearing keeps what the filter hides');
  end;
  while MainForm.Workbook.Count > k do MainForm.Run(cmUndo);

  { entry as Excel takes it }
  k := MainForm.Workbook.Count;
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '5'); Put(1, 0, '7');
  Put(0, 2, '=ROUND(SUM(A1:A2)/3,2');
  Put(1, 2, '50%'); Put(1, 2, '15'); Put(2, 2, '$1,200');
  with TSheetModel(MainForm.Grid.Model).Sheet do
  begin
    Check((Find(1, 3).Formula <> nil) and (Find(1, 3).Val.Num = 4), 'missing brackets are added');
    Check(Find(2, 3).Raw = '0.15', 'a number typed into a percent cell is a percent: ' + Find(2, 3).Raw);
    Check((Find(3, 3).Raw = '1200') and (Layout.StyleOf(3, 3).NumFmt = '$#,##0'), 'money typed is a number');
  end;
  while MainForm.Workbook.Count > k do MainForm.Run(cmUndo);

  { scenarios: named sets of values }
  k := MainForm.Workbook.Count;
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '5'); Put(0, 1, 'low');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(0, 1, True);
  Check(MainForm.AddScenario('Now') = '', 'a scenario is added');
  Put(0, 0, '9'); Put(0, 1, 'high');
  Check(MainForm.ShowScenario(0) = '', 'and shown');
  Check(TSheetModel(MainForm.Grid.Model).Sheet.Find(1, 1).Raw = '5', 'its values are back');
  MainForm.Run(cmUndo);
  Check(TSheetModel(MainForm.Grid.Model).Sheet.Find(1, 1).Raw = '9', 'and Undo takes that back');
  MainForm.DeleteScenario(0);
  Check(TSheetModel(MainForm.Grid.Model).Sheet.Layout.ScenarioList = nil, 'deleted');
  while MainForm.Workbook.Count > k do MainForm.Run(cmUndo);

  { a button of the sheet runs its macro when clicked }
  MainForm.Run(cmInsertSheet);
  book := MainForm.Workbook;
  book.Macros := Fixture(Src);
  fb := Default(TFormButton);
  fb.R1 := 2; fb.C1 := 3; fb.R2 := 4; fb.C2 := 4; fb.Caption := 'Report'; fb.Macro := '[0]!Report';
  for i := 0 to book.Count - 1 do
    if TSheetModel(MainForm.Grid.Model).Sheet = book[i] then book[i].Layout.AddButton(fb);
  count := book.Count;
  TSheetModel(MainForm.Grid.Model).Changed;
  MainForm.FQuietMacros := True;
  Check(TSheetModel(MainForm.Grid.Model).ObjectCount = 1, 'the button is on the sheet');
  Check(TSheetModel(MainForm.Grid.Model).ObjectClick(0), 'and takes a click');
  Application.ProcessMessages;
  book := MainForm.Workbook;
  Check((book.Count = count + 1) and (book.Find('Done') <> nil), 'its macro ran: ' + MainForm.MacroError);
  MainForm.Run(cmUndo);
  MainForm.Run(cmUndo);              { (and the sheet inserted for it) }
  MainForm.FQuietMacros := False;

  { macros that run by themselves: only when the question was answered with yes }
  MainForm.FQuietMacros := True;
  MainForm.SingleDocument := False;
  at := MainForm.DocIndex;
  MainForm.CloseAnswer := mrNo;
  for k := 0 to 1 do
  begin
    MainForm.Run(cmNew);
    MainForm.FEventAnswer := k = 1;
    book := MainForm.Workbook;
    book.Macros := Fixture('Sub Workbook_Open()'#10'[E1]="open"'#10'End Sub'#10 +
      'Sub Worksheet_Change(ByVal t)'#10'[E2]=t.Address'#10'End Sub'#10 +
      'Sub Workbook_BeforeSave(ByVal u, c)'#10'c=True'#10'End Sub'#10);
    book.CodeName := 'Module1';
    book[0].Layout.CodeName := 'Module1';
    MainForm.QueueEvent(meOpen, Rect(0, 0, 0, 0));
    Application.ProcessMessages;
    Put(1, 1, '5');
    Application.ProcessMessages;
    if k = 0 then
    begin
      Check((book[0].Find(1, 5) = nil) and (book[0].Find(2, 5) = nil), 'refused: nothing runs by itself');
      Check(MainForm.EventBeforeSave(False), 'and nothing stops a save');
    end
    else
    begin
      Check((book[0].Find(1, 5) <> nil) and (book[0].Find(1, 5).Raw = '''open'), 'Workbook_Open ran');
      Check((book[0].Find(2, 5) <> nil) and (book[0].Find(2, 5).Raw = '''$B$2'), 'Worksheet_Change ran on the cell typed');
      Check(not MainForm.EventBeforeSave(False), 'Workbook_BeforeSave cancels the save: ' + MainForm.MacroError);
    end;
    book.Macros := '';
    MainForm.Run(cmClose);                { the tab made for it goes again }
    MainForm.SelectDocument(at);
  end;
  MainForm.CloseAnswer := mrNone;
  MainForm.FQuietMacros := False;

  { sheets added, copied, moved, renamed and deleted by a macro all go back }
  book := MainForm.Workbook;
  start := Names_(book);
  sheets_ := 'Sub Report()'#10'ActiveSheet.Name="K"'#10'Range("A1")="x"'#10'Sheets.Add(After:=Sheets(1)).Name="G"'#10;
  sheets_ := sheets_ + 'Sheets("K").Copy After:=Sheets(2)'#10'ActiveSheet.Name="E"'#10'Sheets("E").Move Before:=Sheets(1)'#10;
  sheets_ := sheets_ + 'Sheets("K").Move Before:=Sheets(1)'#10'Sheets("G").Name="H"'#10'Sheets("H").Delete'#10'End Sub'#10;
  book.Macros := Fixture(sheets_);
  mods := ReadVbaProject(book.Macros);
  Run_('Report');
  host.Calc := MainForm.Calculator;
  try
    MainForm.RunMacroNamed(host, runner, 'Report', 'Report');
  finally
    runner.Free;
    host.Free;
  end;
  Application.ProcessMessages;
  book := MainForm.Workbook;
  Check(MainForm.MacroError = '', 'the sheet macro ran: ' + MainForm.MacroError);
  before := Names_(book);
  Check(before = 'K,E', 'the sheets it leaves: ' + before);
  MainForm.Run(cmUndo);
  Application.ProcessMessages;
  Check(Names_(book) = start, 'Undo gives the sheets back as they were: ' + Names_(book));
  Check(book[0].Find(1, 1) = nil, 'and empty');
  MainForm.Run(cmRedo);
  Application.ProcessMessages;
  Check(Names_(book) = before, 'Redo does it again: ' + Names_(book));
  Check((book[0].Find(1, 1) <> nil) and (book[0].Find(1, 1).Raw = '''x'), 'with its cells');
  MainForm.Run(cmUndo);
  book.Macros := '';
end;

{ a row put in: formulas of another sheet follow, and Undo takes both back }
procedure OtherSheetChecks;
var
  book: TWorkbook;
  a, b: TSheet;
  name: string;
begin
  book := MainForm.Workbook;
  a := book[MainForm.SheetIndex];
  name := book.Names[book.IndexOf(a)];
  Put(5, 0, '7');
  MainForm.Run(cmInsertSheet);
  b := book[MainForm.SheetIndex];
  Put(0, 0, '=' + name + '.A6');
  MainForm.ShowSheet(book.IndexOf(a));
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmInsertRow);
  Check(b.Find(1, 1).Raw = '=' + name + '.A7', 'another sheet follows a row put in: ' + b.Find(1, 1).Raw);
  MainForm.Run(cmUndo);
  Check((b.Find(1, 1).Raw = '=' + name + '.A6') and (MainForm.SheetIndex = book.IndexOf(a)), 'Undo puts both back, showing the sheet worked on');
  MainForm.Run(cmRedo);
  Check((b.Find(1, 1).Raw = '=' + name + '.A7') and (MainForm.SheetIndex = book.IndexOf(a)), 'and Redo does both');
  MainForm.Run(cmUndo);
end;

{ a print area and repeated rows, and cells put in and taken out from the menus }
procedure PageChecks;
var
  sh: TSheet;
  ps: TSheetPageSetup;
  i, whole: Integer;
begin
  MainForm.Run(cmInsertSheet);
  sh := MainForm.Workbook[MainForm.SheetIndex];
  for i := 1 to 200 do begin sh.Put(i, 1, IntToStr(i)); sh.Put(i, 2, IntToStr(i * 2)); end;
  MainForm.Calculator.Recalc;
  ps := DefaultSheetPageSetup;
  whole := MainForm.PrintToPdf(Dir + 'area.pdf', ps, False);
  Check(whole >= 4, 'two hundred rows take several pages: ' + IntToStr(whole));
  MainForm.Grid.SelectCell(0, 0); MainForm.Grid.SelectCell(9, 1, True);
  MainForm.Run(cmPrintArea);
  Check((Length(sh.Layout.PrintAreas) = 1) and (MainForm.PrintToPdf(Dir + 'area.pdf', ps, False) = 1), 'a print area is one page');
  MainForm.Run(cmUndo);
  Check(Length(sh.Layout.PrintAreas) = 0, 'Undo takes the print area away');
  MainForm.Grid.SelectCell(0, 0); MainForm.Grid.SelectCell(19, 0, True);
  MainForm.Run(cmRepeatRows);
  Check((sh.Layout.TitleRow2 = 20) and (MainForm.PrintToPdf(Dir + 'area.pdf', ps, False) > whole), 'twenty repeated rows take more pages');
  MainForm.Run(cmRepeatClear);
  Check(MainForm.PrintToPdf(Dir + 'area.pdf', ps, False) = whole, 'and no more after Stop Repeating');

  MainForm.Grid.SelectCell(1, 0);
  MainForm.Run(cmInsertDown);
  Check((sh.Find(2, 1) = nil) and (sh.Find(3, 1).Raw = '2') and (sh.Find(2, 2).Raw = '4'), 'Cells, Shifting Down');
  MainForm.Run(cmDeleteUp);
  Check(sh.Find(2, 1).Raw = '2', 'Cells, Shifting Up');
  MainForm.Run(cmInsertRight);
  Check((sh.Find(2, 2).Raw = '2') and (sh.Find(2, 3).Raw = '4'), 'Cells, Shifting Right');
  MainForm.Run(cmDeleteLeft);
  Check((sh.Find(2, 1).Raw = '2') and (sh.Find(2, 2).Raw = '4'), 'Cells, Shifting Left');
  MainForm.Run(cmUndo);
  Check(sh.Find(2, 3).Raw = '4', 'and Undo');
  MainForm.DeleteSheetAt(MainForm.SheetIndex, False);
end;

{ several workbooks open at once, each with its own sheets, names, undo and unsaved mark }
{ Move or Copy Sheet }
procedure ArrayChecks;
var
  g: TFlatGrid;
  k: Word;

  function Raw(r, c: Integer): string;
  var
    x: TCell;
  begin
    x := MainForm.Workbook[MainForm.CurrentSheet].Find(r + 1, c + 1);
    if x = nil then Result := '' else Result := x.Raw;
  end;

begin
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  MainForm.Run(cmNew);
  g := MainForm.Grid;
  Put(0, 0, '3'); Put(1, 0, '4');
  Put(0, 1, '10'); Put(1, 1, '20');
  g.SelectCell(3, 0);
  MainForm.SetFormulaText('=SUM(A1:A2*A1:A2)');
  MainForm.FormulaKey(VK_RETURN, [ssCtrl, ssShift]);
  Application.ProcessMessages;
  Check((Raw(3, 0) = '=ARRAYFORMULA(SUM(A1:A2*A1:A2))') and (g.Model.CellText(3, 0) = '25'), 'Ctrl+Shift+Enter in the formula bar: ' + Raw(3, 0));
  Check(MainForm.FormulaText = '{=SUM(A1:A2*A1:A2)}', 'shown in braces: ' + MainForm.FormulaText);
  Check(g.Model.EditText(3, 0) = '=SUM(A1:A2*A1:A2)', 'edited without them');
  MainForm.FormulaKey(VK_RETURN);
  Check(Raw(3, 0) = '=ARRAYFORMULA(SUM(A1:A2*A1:A2))', 'left as it was, it stays an array formula');
  { a block over the selection }
  g.SelectCell(0, 3);
  g.SelectCell(1, 3, True);
  g.TypeText('=A1:A2*B1:B2');
  g.Editor.Text := '=A1:A2*B1:B2';
  MainForm.FormulaKey(VK_ESCAPE);
  g.CancelEdit;
  g.SelectCell(0, 3);
  g.SelectCell(1, 3, True);
  MainForm.SetFormulaText('=A1:A2*B1:B2');
  MainForm.FormulaKey(VK_RETURN, [ssCtrl, ssShift]);
  Check((g.Model.CellText(0, 3) = '30') and (g.Model.CellText(1, 3) = '80'), 'a block: ' + g.Model.CellText(0, 3) + ' ' + g.Model.CellText(1, 3));
  g.SelectCell(1, 3);
  g.Model.SetCellText(1, 3, '99');
  Check(g.Model.CellText(1, 3) = '80', 'one cell of a block is not typed over');
  MainForm.SetFormulaText('=A1:A2+B1:B2');
  MainForm.FormulaKey(VK_RETURN, [ssCtrl, ssShift]);
  Check((g.Model.CellText(0, 3) = '13') and (g.Model.CellText(1, 3) = '24'), 'from any of its cells the whole block is changed');
  MainForm.Run(cmUndo);
  Check((g.Model.CellText(0, 3) = '30') and (g.Model.CellText(1, 3) = '80'), 'and undone');
  { and from the cell editor }
  g.SelectCell(5, 0);
  g.TypeText('=MAX(A1:A2*B1:B2)');
  k := VK_RETURN;
  g.Editor.OnKeyDown(g.Editor, k, [ssCtrl, ssShift]);
  Check((not g.Editing) and (g.Model.CellText(5, 0) = '80'), 'Ctrl+Shift+Enter in the cell: ' + g.Model.CellText(5, 0));
  MainForm.Run(cmNew);
end;

procedure RecoveryChecks;
var
  found: TSearchRec;
  dir: string;

  function Copies(const mask: string): Integer;
  var
    f: TSearchRec;
  begin
    Result := 0;
    if FindFirst(dir + mask, faAnyFile, f) = 0 then
      repeat Inc(Result) until FindNext(f) <> 0;
    FindClose(f);
  end;

  { what is there now, as a program that is gone would have left it }
  procedure Orphan(const who: string);
  var
    f: TSearchRec;
    names: TStringList;
    i: Integer;
    a, b: TFileStream;
  begin
    names := TStringList.Create;
    if FindFirst(dir + '*-*.*', faAnyFile, f) = 0 then
      repeat names.Add(f.Name) until FindNext(f) <> 0;
    FindClose(f);
    for i := 0 to names.Count - 1 do
    begin
      a := TFileStream.Create(dir + names[i], fmOpenRead or fmShareDenyNone);
      b := TFileStream.Create(dir + who + Copy(names[i], Pos('-', names[i]), 99), fmCreate);
      b.CopyFrom(a, 0);
      a.Free;
      b.Free;
    end;
    FileClose(FileCreate(dir + who + '.lock'));
    names.Free;
  end;

begin
  dir := SettingsDir + PathDelim + 'recovery' + PathDelim;
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  MainForm.Run(cmNew);
  MainForm.Recover(mrNo);                { whatever an earlier run left }
  MainForm.AutoSave;
  Check(Copies('*.info') = 0, 'no copy of a workbook with nothing unsaved');
  Put(0, 0, '123'); Put(1, 0, '=A1*2');
  MainForm.AutoSave;
  Check(Copies('*.info') = 1, 'a copy of one with changes');
  MainForm.WriteFile(Dir + 'rec.ods');
  Check(Copies('*.info') = 0, 'gone once it is saved');
  Put(2, 0, 'kept');
  MainForm.AutoSave;
  Orphan('dead1');
  MainForm.Run(cmNew);
  MainForm.AutoSave;
  Check(Copies('dead1-*.info') = 1, 'a new workbook removes only its own');
  Check(MainForm.Recover(mrCancel) = 0, 'Cancel opens nothing');
  Check(Copies('dead1-*.info') = 1, 'and keeps it');
  Check(MainForm.Recover(mrYes) = 1, 'recovered');
  Check((MainForm.Grid.Model.CellText(1, 0) = '246') and (MainForm.Grid.Model.CellText(2, 0) = 'kept'), 'with its cells');
  Check(MainForm.Modified, 'as unsaved');
  Check(Pos('rec.ods', MainForm.Caption) > 0, 'under its own name: ' + MainForm.Caption);
  Check((Copies('dead1*') = 0) and (Copies('*.info') = 1), 'the old copy goes, one of our own is there');
  MainForm.Run(cmNew);
  MainForm.AutoSave;
  Check(Copies('*.info') = 0, 'nothing left');
  DeleteFile(Dir + 'rec.ods');

  { a protected workbook: saved, opened again, and its recovery copy is no more readable than the file }
  MainForm.Run(cmNew);
  Put(0, 0, 'private');
  MainForm.PasswordAnswer := 'open sesame';
  MainForm.DoPassword;
  Check(MainForm.Workbook.FilePassword = 'open sesame', 'a password set');
  MainForm.AutoSave;
  Check((Copies('*.xlsx') = 1) and (Copies('*.ods') = 0), 'its recovery copy is an Excel file');
  if FindFirst(dir + '*.xlsx', faAnyFile, found) = 0 then
  begin
    Check(IsEncryptedFile(dir + found.Name), 'and protected');
    FindClose(found);
  end;
  MainForm.WriteFile(Dir + 'locked.xlsx');
  Check(IsEncryptedFile(Dir + 'locked.xlsx'), 'saved protected');
  MainForm.Run(cmNew);
  Check(MainForm.Workbook.FilePassword = '', 'a new workbook has none');
  MainForm.OpenUser(Dir + 'locked.xlsx');
  Check((MainForm.Grid.Model.CellText(0, 0) = 'private') and (MainForm.Workbook.FilePassword = 'open sesame'), 'opened with the password');
  MainForm.PasswordAnswer := #0;
  MainForm.DoPassword;
  Check(MainForm.Workbook.FilePassword = '', 'taken off');
  MainForm.WriteFile(Dir + 'locked.xlsx');
  Check(not IsEncryptedFile(Dir + 'locked.xlsx'), 'and saved without it');
  MainForm.PasswordAnswer := '';
  MainForm.Run(cmNew);
  DeleteFile(Dir + 'locked.xlsx');
end;

{ slicers: made for a table, chosen in, undone, saved, taken away }
procedure SlicerChecks;
var
  sh: TSheet;
  t: TTableDef;
  picked, chosen, items: TStringList;
  list: TSlicerArray;

  function Said: string;
  var
    k: Integer;
  begin
    Said := '';
    SlicerItems(MainForm.Workbook, sh.Layout.SlicerList[0], items);
    for k := 0 to items.Count - 1 do
      if items.Objects[k] <> nil then Said := Said + items[k] + ' ';
  end;

begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'Region'); Put(0, 1, 'Qty'); Put(1, 0, 'North'); Put(1, 1, '5'); Put(2, 0, 'South'); Put(2, 1, '2');
  Put(3, 0, 'East'); Put(3, 1, '4');
  t := Default(TTableDef);
  t.Name := 'T'; t.R1 := 1; t.C1 := 1; t.R2 := 4; t.C2 := 2; t.Header := True; t.Filter := True;
  SetLength(t.Columns, 2); t.Columns[0].Name := 'Region'; t.Columns[1].Name := 'Qty';
  SetLength(sh.Layout.Tables, 1); sh.Layout.Tables[0] := t;
  picked := TStringList.Create; chosen := TStringList.Create; items := TStringList.Create;
  picked.Add('Region');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.AddSlicers(picked);
  Check(Length(sh.Layout.SlicerList) = 1, 'a slicer made for a table');
  Check(Said = 'East North South ', 'everything chosen: ' + Said);
  chosen.Add('North');
  MainForm.ChooseInSlicer(0, chosen);
  Check((Said = 'North ') and FilteredOut(sh, 3) and not FilteredOut(sh, 2), 'one item chosen hides the other rows');
  MainForm.Run(cmUndo);
  Check((Said = 'East North South ') and not FilteredOut(sh, 3), 'undone');
  MainForm.ChooseInSlicer(0, chosen);
  MainForm.Repaint;
  MainForm.WriteFile(Dir + 'slicer.xlsx');
  MainForm.OpenUser(Dir + 'slicer.xlsx');
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Check((Length(sh.Layout.SlicerList) = 1) and (Said = 'North '), 'saved and opened again with its choice');
  MainForm.Grid.SelectedObject := MainForm.Grid.Model.ObjectCount - 1;
  MainForm.DeleteObject(MainForm.Grid.Model.ObjectCount - 1);
  list := sh.Layout.SlicerList;
  Check((Length(list) = 0) and not FilteredOut(sh, 3), 'deleting it shows the rows again');
  picked.Free; chosen.Free; items.Free;
  MainForm.Run(cmNew);
  DeleteFile(Dir + 'slicer.xlsx');
end;

{ form controls: put on a sheet, clicked, their cells written, all undone and saved }
procedure ControlChecks;
var
  sh: TSheet;
  list: TFormButtonArray;
  i: Integer;

  procedure Make(kind: Integer; row: Integer; const link, source: string);
  var
    n: Integer;
  begin
    MainForm.Grid.SelectCell(row, 2);
    MainForm.DoInsertControl(kind);
    n := High(sh.Layout.ButtonList);
    list := sh.Layout.ButtonList;
    list[n].Link := link;
    list[n].Source := source;
    sh.Layout.SetButtonList(list);
  end;

  { a click at a share of the control's size }
  procedure Click(k: Integer; fx, fy: Double);
  var
    model: TSheetModel;
    value: Integer;
    r, c, dx, dy, w, h: Integer;
  begin
    model := MainForm.Grid.Model as TSheetModel;
    model.ObjectPlace(model.ObjectCount - Length(sh.Layout.ButtonList) + k, r, c, dx, dy, w, h);
    model.ClickW := w; model.ClickH := h;
    model.ClickX := Round(w * fx); model.ClickY := Round(h * fy);
    if model.ClickedValue(k, value) then MainForm.UseControl(k, value);
  end;

  function Said(r, c: Integer): string;
  begin
    Said := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  MainForm.QueryNoAsk := True;
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 6, 'Apple'); Put(1, 6, 'Pear'); Put(2, 6, 'Plum'); Put(3, 6, 'Fig'); Put(4, 6, 'Kiwi'); Put(5, 6, 'Lime');
  Make(ctCheck, 0, '$A$1', '');
  Make(ctOption, 2, '$A$2', '');
  Make(ctOption, 4, '', '');
  Make(ctSpin, 6, '$A$3', '');
  Make(ctScroll, 10, '$A$4', '');
  Make(ctList, 12, '$A$5', '$G$1:$G$6');
  Make(ctDrop, 18, '$A$6', '$G$1:$G$6');
  Check(Length(sh.Layout.ButtonList) = 7, 'seven controls');
  Click(0, 0.1, 0.5);
  Check(Said(0, 0) = 'TRUE', 'a check box ticked: ' + Said(0, 0));
  Click(0, 0.1, 0.5);
  Check(Said(0, 0) = 'FALSE', 'and cleared');
  Click(2, 0.1, 0.5);
  Check(Said(1, 0) = '2', 'the second option of the sheet: ' + Said(1, 0));
  Click(3, 0.5, 0.2); Click(3, 0.5, 0.2); Click(3, 0.5, 0.8);
  Check(Said(2, 0) = '1', 'a spinner up twice and down once: ' + Said(2, 0));
  Click(4, 0.97, 0.5); Click(4, 0.8, 0.5);
  Check(Said(3, 0) = '11', 'a scroll bar''s arrow and bar: ' + Said(3, 0));
  Click(5, 0.3, 0.3);
  Check(Said(4, 0) = '2', 'a list''s second entry: ' + Said(4, 0));
  MainForm.UseControl(6, 3);
  Check(Said(5, 0) = '3', 'a drop-down''s entry: ' + Said(5, 0));
  MainForm.Run(cmUndo);
  Check((Said(5, 0) = '') and (sh.Layout.ButtonList[6].Value = 0), 'undone, cell and control');
  Put(5, 0, '6');
  i := MainForm.Grid.Model.ObjectCount - 1;
  Check(ControlValue(sh, nil, sh.Layout.ButtonList, 6) = 6, 'a typed cell moves the control');
  MainForm.Repaint;
  MainForm.WriteFile(Dir + 'controls.xlsx');
  MainForm.OpenUser(Dir + 'controls.xlsx');
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Check((Length(sh.Layout.ButtonList) = 7) and (sh.Layout.ButtonList[5].Source <> ''), 'saved and opened again');
  Check(Said(3, 0) = '11', 'with their cells');
  MainForm.QueryNoAsk := False;
  MainForm.Run(cmNew);
  DeleteFile(Dir + 'controls.xlsx');
end;

{ merged areas, rules and notes go with copied and cut cells }
procedure CarryChecks;
var
  sh, other: TSheet;
  cf: TCondRule;
  va: TValRule;
  single: Boolean;

  procedure Build;
  begin
    MainForm.Run(cmNew);
    sh := MainForm.Workbook[MainForm.CurrentSheet];
    Put(0, 0, '5'); Put(1, 0, '7'); Put(0, 1, 'x');
    cf := Default(TCondRule);
    cf.R1 := 1; cf.C1 := 1; cf.R2 := 2; cf.C2 := 1;
    cf.Op := 13; cf.V1 := '=A1>6';
    cf.BackColor := $FF0000; cf.FontColor := -1;
    sh.Layout.AddCond(cf);
    va := Default(TValRule);
    va.R1 := 1; va.C1 := 1; va.R2 := 1; va.C2 := 1;
    va.Kind := 1; va.Op := 4; va.V1 := '0';
    sh.Layout.AddVal(va);
    sh.Layout.SetNote(1, 1, 'hello');
    sh.Layout.AddMerge(1, 2, 1, 3);
    MainForm.Grid.SelectCell(0, 0);
    MainForm.Grid.SelectCell(1, 2, True);
  end;

  { the four things at row r, column c }
  function There(s: TSheet; r, c: Integer): Boolean;
  var
    i: Integer;
    m: TMerge;
    rule: Boolean;
  begin
    rule := False;
    for i := 0 to s.Layout.CondCount - 1 do
      with s.Layout.Cond(i) do
        if (R1 <= r) and (R2 >= r + 1) and (C1 = c) then rule := True;
    Result := rule and (s.Layout.ValAt(r, c) >= 0) and (s.Layout.NoteAt(r, c) = 'hello') and s.Layout.MergeAt(r, c + 1, m)
      and (m.C2 = c + 2);
  end;

begin
  single := MainForm.SingleDocument;
  Build;
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(4, 4);
  MainForm.Run(cmPaste);
  Check(There(sh, 5, 5) and There(sh, 1, 1), 'a paste brings merged cells, rules and the note');
  Check((sh.Layout.CondCount = 2) and (sh.Layout.Cond(1).V1 = '=E5>6'), 'and the rule''s formula moves with it');
  MainForm.Run(cmUndo);
  Check(not There(sh, 5, 5) and (sh.Layout.CondCount = 1) and (sh.Layout.MergeCount = 1) and There(sh, 1, 1), 'Undo takes them back');
  { pasting just below joins the rule instead of adding one }
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(1, 2, True);
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Run(cmPaste);
  Check((sh.Layout.CondCount = 1) and (sh.Layout.Cond(0).R2 = 4), 'a rule pasted beside itself becomes one range');
  Build;
  MainForm.Run(cmCut);
  MainForm.Grid.SelectCell(4, 4);
  MainForm.Run(cmPaste);
  Check(There(sh, 5, 5) and (sh.Layout.CondCount = 1) and (sh.Layout.ValCount = 1) and (sh.Layout.NoteCount = 1)
    and (sh.Layout.MergeCount = 1), 'a cut takes them along');
  MainForm.Run(cmUndo);
  Check(There(sh, 1, 1) and (sh.Layout.MergeCount = 1) and (sh.Layout.NoteCount = 1), 'and Undo puts them back');
  Build;
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(4, 4);
  MainForm.PasteSpecialWith(pwFormats, False);
  Check((sh.Layout.CondCount = 2) and (sh.Layout.MergeCount = 2) and (sh.Layout.ValCount = 1) and (sh.Layout.NoteCount = 1),
    'Paste Special, formats: merged cells and conditional formats only');
  { into another tab }
  MainForm.SingleDocument := False;
  Build;
  other := sh;
  MainForm.Run(cmCopy);
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  MainForm.Grid.SelectCell(2, 2);
  MainForm.Run(cmPaste);
  Check((sh <> other) and There(sh, 3, 3), 'pasted into another workbook''s tab they come too');
  MainForm.Run(cmUndo);
  Check((sh.Layout.CondCount = 0) and (sh.Layout.MergeCount = 0) and (sh.Layout.NoteCount = 0), 'and Undo there');
  MainForm.SelectDocument(MainForm.DocIndex - 1);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(1, 2, True);
  MainForm.Run(cmCut);
  MainForm.SelectDocument(MainForm.DocIndex + 1);
  MainForm.Grid.SelectCell(2, 2);
  MainForm.Run(cmPaste);
  Check(There(sh, 3, 3) and (other.Layout.CondCount = 0) and (other.Layout.MergeCount = 0) and (other.Layout.NoteCount = 0)
    and (other.Layout.ValCount = 0), 'a cut to another tab takes them off the source');
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.SingleDocument := single;
  MainForm.Run(cmNew);
end;

{ several values under one filter button }
procedure ChooseChecks;
var
  sh: TSheet;
begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'Fruit'); Put(1, 0, 'fig'); Put(2, 0, 'date'); Put(3, 0, 'plum'); Put(5, 0, 'kiwi');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(5, 0, True);
  MainForm.Run(cmAutoFilter);
  MainForm.ChooseAt(0, 0, ['fig', 'plum', '']);
  Check(sh.Layout.RowHidden(3) and sh.Layout.RowHidden(6) and not sh.Layout.RowHidden(2) and not sh.Layout.RowHidden(4)
    and not sh.Layout.RowHidden(5) and (MainForm.Grid.Model.CellButton(0, 0) = 2), 'two values and the blanks show');
  MainForm.Run(cmUndo);
  Check(not sh.Layout.RowHidden(3) and not sh.Layout.RowHidden(6) and (MainForm.Grid.Model.CellButton(0, 0) = 1), 'Undo shows all again');
  MainForm.Run(cmRedo);
  MainForm.ChooseAt(0, 0, ['fig', 'date', 'plum', 'kiwi', '']);
  Check(not sh.Layout.RowHidden(3) and (sh.Layout.AutoCrit(1) < 0), 'ticking everything is no filter');
  MainForm.Run(cmNew);
end;

{ a cut to another sheet or workbook: formulas follow, as with a move on one sheet }
{ a copied block pasted onto a larger selection fills it, as in Excel }
procedure TileChecks;

  procedure Sel(r1, c1, r2, c2: Integer);
  begin
    MainForm.Grid.SelectCell(r1, c1);
    MainForm.Grid.SelectCell(r2, c2, True);
  end;

  function At(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  MainForm.Run(cmNew);
  Put(0, 0, '1');
  Put(0, 1, '=A1*10');
  MainForm.Grid.SelectCell(0, 0);
  Sel(0, 0, 0, 1);
  MainForm.Run(cmCopy);
  Sel(5, 1, 2, 0);              { dragged upwards: the paste still starts at the top left }
  MainForm.Run(cmPaste);
  Check((At(2, 0) = '1') and (At(5, 0) = '1') and (At(3, 1) = '10') and (At(5, 1) = '10'), 'paste fills the selection');
  Check(At(6, 0) = '', 'and no further');
  MainForm.Run(cmUndo);
  Check((At(2, 0) = '') and (At(5, 1) = ''), 'one undo takes it all back');
  Sel(8, 0, 10, 2);             { not a whole number of blocks: once }
  MainForm.Run(cmPaste);
  Check((At(8, 0) = '1') and (At(9, 0) = ''), 'a selection that does not fit gets one copy');
  { onto a selection that holds the source }
  Sel(0, 0, 0, 0);
  MainForm.Run(cmCopy);
  Sel(0, 0, 3, 0);
  MainForm.Run(cmPaste);
  Check((At(0, 0) = '1') and (At(3, 0) = '1'), 'the source may be part of the target');
  Clipboard.AsText := 'pear' + #10;       { one value from another program }
  Sel(12, 0, 13, 1);
  MainForm.Run(cmPaste);
  Check((At(12, 0) = 'pear') and (At(13, 1) = 'pear') and (At(14, 0) = ''), 'one value from elsewhere fills the selection');
end;

{ keys used all the time in Excel }
procedure HabitChecks;

  procedure Press(k: Word; sh: TShiftState);
  begin
    MainForm.Grid.PressKey(k, sh);
  end;

  function Here: string;
  begin
    Result := Format('%d,%d', [MainForm.Grid.Row, MainForm.Grid.Col]);
  end;

begin
  MainForm.Run(cmNew);
  MainForm.Grid.SelectCell(2, 1);
  Press(VK_TAB, []);
  Press(VK_TAB, []);
  Check(Here = '2,3', 'Tab moves along the row');
  Press(VK_RETURN, []);
  Check(Here = '3,1', 'and Enter goes back under where it began');
  Press(VK_RETURN, []);
  Check(Here = '4,1', 'then straight down');
  Press(VK_TAB, []);
  MainForm.Grid.SelectCell(8, 5);
  Press(VK_RETURN, []);
  Check(Here = '9,5', 'moving elsewhere forgets the column');
  Put(0, 0, 'one');
  Put(1, 0, 'two');
  MainForm.Grid.SelectCell(1, 0);
  Press(VK_BACK, []);
  Check(MainForm.Grid.Editing and (MainForm.Grid.Editor.Text = ''), 'Backspace starts the cell afresh');
  MainForm.Grid.CancelEdit;
  Check(MainForm.SheetKeys(VK_OEM_7, [ssCtrl]) and (MainForm.Grid.Editor.Text = 'one'), 'Ctrl+'' repeats the cell above');
  MainForm.Grid.CancelEdit;
  MainForm.Grid.SelectRows(0, 0);
  MainForm.SheetKeys(VK_OEM_PLUS, [ssCtrl, ssShift]);
  Check(MainForm.Grid.Model.CellText(1, 0) = 'one', 'Ctrl+Plus inserts the selected row');
  MainForm.Grid.SelectRows(0, 0);
  MainForm.SheetKeys(VK_OEM_MINUS, [ssCtrl]);
  Check(MainForm.Grid.Model.CellText(0, 0) = 'one', 'Ctrl+Minus deletes it');
  MainForm.Grid.SelectCell(0, 0);
  Check(not MainForm.SheetKeys(VK_OEM_MINUS, [ssCtrl]), 'with only a cell selected Ctrl+Minus still zooms');
end;

{ protected sheets, grouped rows and dragged sheet tabs }
procedure OutlineChecks;
var
  Msg: string;
  Convert: TBGRABitmap;
  pr, pc, pdx, pdy, pw, ph: Integer;
  lay: TSheetLayout;
  st: TCellStyle;
  mark: Integer;

  function At(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '3'); Put(3, 0, '=SUM(A1:A3)');
  lay := MainForm.Workbook[MainForm.CurrentSheet].Layout;
  st := lay.StyleOf(2, 1);
  st.Unlocked := True;
  lay.SetStyle(2, 1, st);
  MainForm.SetProtection(True, 'open');
  Check(lay.IsProtected, 'the sheet is protected');
  Put(0, 0, '9');
  Check(At(0, 0) = '1', 'a locked cell cannot be typed over');
  Put(1, 0, '7');
  Check(At(1, 0) = '7', 'an unlocked one can');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmClear);
  Check(At(0, 0) = '1', 'nor cleared');
  MainForm.Run(cmInsertRow);
  MainForm.Run(cmBold);
  Check((At(0, 0) = '1') and not lay.StyleOf(1, 1).Bold, 'nor the sheet reshaped or formatted');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.Run(cmClear);
  Check(At(1, 0) = '', 'clearing an unlocked cell works');
  MainForm.SetProtection(False, 'open');
  Check(not lay.IsProtected, 'unprotected with the password');
  Put(0, 0, '9');
  Check(At(0, 0) = '9', 'and typing works again');

  MainForm.Grid.SelectRows(0, 2);
  MainForm.GroupLines(True);
  Check((lay.GroupLevel(True, 1) = 1) and (lay.GroupLevel(True, 3) = 1) and (lay.GroupLevel(True, 4) = 0), 'rows are grouped');
  MainForm.Grid.Model.GroupMark(True, 3, mark);
  Check(mark = 1, 'the row below carries the button');
  MainForm.Grid.Model.ToggleGroup(True, 3);
  Check(lay.RowHidden(1) and lay.RowHidden(3) and not lay.RowHidden(4), 'which folds them');
  MainForm.Grid.Model.GroupMark(True, 3, mark);
  Check(mark = 2, 'and then offers to open');
  MainForm.Grid.SelectCell(3, 0);
  MainForm.FoldDetail(False);
  Check(not lay.RowHidden(2), 'Show Detail opens them');
  MainForm.Grid.SelectRows(0, 2);
  MainForm.GroupLines(False);
  Check(lay.GroupLevel(True, 1) = 0, 'and Ungroup ends it');

  MainForm.Grid.SelectCell(3, 0);
  MainForm.Run(cmBold);
  MainForm.Run(cmClearFormats);
  Check(not MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(4, 1).Bold and (At(3, 0) <> ''), 'Clear Formats keeps what is in the cell');
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(3, 2);
  MainForm.Run(cmPasteValues);
  Check((At(3, 2) = At(3, 0)) and (MainForm.Grid.Model.EditText(3, 2)[1] <> '='), 'Paste Values pastes the number, not the formula');

  Put(5, 0, '0');
  MainForm.Grid.SelectCell(5, 0);
  MainForm.Run(cmGridlines);
  MainForm.Run(cmPageBreak);
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
    Check(HideGrid and not MainForm.Grid.Model.ShowLines and HasBreak(True, 6), 'gridlines off and a page break');
  MainForm.Workbook[MainForm.CurrentSheet].Layout.HideZeros := True;
  Check(At(5, 0) = '', 'hidden zeros show nothing');
  MainForm.Run(cmNoPageBreak);
  MainForm.Run(cmGridlines);
  Check(MainForm.Grid.Model.ShowLines and not MainForm.Workbook[MainForm.CurrentSheet].Layout.HasBreak(True, 6), 'and back');
  MainForm.Workbook[MainForm.CurrentSheet].Layout.HideZeros := False;

  { insert copied cells, and insert cut rows }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'one'); Put(1, 0, 'two'); Put(2, 0, 'three'); Put(3, 0, '=A1');
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmInsertCopied);
  Check((At(0, 0) = 'three') and (At(1, 0) = 'one') and (At(3, 0) = 'three') and (At(4, 0) = 'one'), 'copied cells inserted: ' + At(0, 0) + At(1, 0) + At(4, 0));
  MainForm.Run(cmUndo);
  Check((At(0, 0) = 'one') and (At(2, 0) = 'three'), 'and undone in one step');
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Run(cmCut);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmInsertCopied);
  Check((At(0, 0) = 'three') and (At(1, 0) = 'one') and (At(2, 0) = 'two') and (At(3, 0) = 'one'), 'cut cells inserted: ' + At(0, 0) + At(1, 0) + At(2, 0) + At(3, 0));
  MainForm.Run(cmUndo);
  Check((At(0, 0) = 'one') and (At(2, 0) = 'three') and (At(3, 0) = 'one'), 'undone too: ' + At(0, 0) + At(2, 0) + At(3, 0));
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(0, MainForm.Grid.Model.ColCount - 1, True);
  MainForm.Run(cmCut);
  MainForm.Grid.SelectCell(3, 0);
  MainForm.Run(cmInsertCopied);
  Check((At(0, 0) = 'two') and (At(1, 0) = 'three') and (At(2, 0) = 'one') and (At(3, 0) = 'one'), 'a row moved down: ' + At(0, 0) + At(1, 0) + At(2, 0) + At(3, 0));
  MainForm.Run(cmUndo);

  { several areas }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '3'); Put(3, 0, '4'); Put(0, 2, '10');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.AddArea;
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Grid.AddArea;
  MainForm.Grid.SelectCell(0, 2);
  Check(MainForm.Grid.AreaCount = 3, 'three areas');
  MainForm.Run(cmBold);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(1, 1).Bold and MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(3, 1).Bold
    and MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(1, 3).Bold and not MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(2, 1).Bold,
    'bold in every area and only there');
  MainForm.Run(cmClear);
  Check((At(0, 0) = '') and (At(2, 0) = '') and (At(0, 2) = '') and (At(1, 0) = '2'), 'clear empties every area');
  MainForm.Run(cmUndo);
  Check((At(0, 0) = '1') and (At(2, 0) = '3') and (At(0, 2) = '10'), 'one undo brings them all back');
  MainForm.Grid.SelectCell(0, 0);
  Check(MainForm.Grid.AreaCount = 1, 'picking a cell drops the other areas');
  MainForm.Grid.AddArea;
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Run(cmDeleteRow);
  Check((At(0, 0) = '2') and (At(1, 0) = '4'), 'the rows of both areas go: ' + At(0, 0) + ' ' + At(1, 0));
  MainForm.Run(cmUndo);
  Check((At(0, 0) = '1') and (At(3, 0) = '4'), 'and come back in one step');

  { links }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'go');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.SetLink('C5', 'go');
  Check(MainForm.LinkAddress = '#C5', 'a link within the sheet: ' + MainForm.LinkAddress);
  MainForm.FollowLink;
  Check((MainForm.Grid.Row = 4) and (MainForm.Grid.Col = 2), 'followed');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.SetLink('example.com', 'site');
  Check((At(1, 0) = 'site') and (MainForm.LinkAddress = 'http://example.com'), 'a web link: ' + MainForm.LinkAddress);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmInsertRow);
  MainForm.Grid.SelectCell(2, 0);
  Check(MainForm.LinkAddress = 'http://example.com', 'a link moves with its row');
  MainForm.Run(cmRemoveLink);
  Check(MainForm.LinkAddress = '', 'removed');
  MainForm.Run(cmUndo);
  MainForm.Grid.SelectCell(2, 0);
  Check(MainForm.LinkAddress = 'http://example.com', 'and back with Undo');

  { tracing what feeds what }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '=A1+A2'); Put(0, 2, '=A3*2'); Put(1, 2, '=SUM(A1:A2)+A3');
  MainForm.Grid.SelectCell(2, 0);
  MainForm.Run(cmTracePrec);
  Check(MainForm.Grid.ArrowCount = 2, 'precedents of A3: ' + IntToStr(MainForm.Grid.ArrowCount));
  MainForm.Run(cmTraceDeps);
  Check(MainForm.Grid.ArrowCount = 2, 'dependents of A3: ' + IntToStr(MainForm.Grid.ArrowCount));
  MainForm.Grid.SelectCell(0, 2);
  MainForm.Run(cmTracePrec);
  Check(MainForm.Grid.ArrowCount = 1, 'one step: ' + IntToStr(MainForm.Grid.ArrowCount));
  MainForm.Run(cmTracePrec);
  Check(MainForm.Grid.ArrowCount = 3, 'asked again, a step further: ' + IntToStr(MainForm.Grid.ArrowCount));
  MainForm.Run(cmTraceClear);
  Check(MainForm.Grid.ArrowCount = 0, 'arrows removed');

  { pictures: put in, moved, copied, undone, saved and read back }
  MainForm.Run(cmInsertSheet);
  Convert := TBGRABitmap.Create(120, 80, BGRA(155, 61, 61));
  Convert.FillRect(20, 20, 100, 60, BGRA(61, 90, 138), dmSet);
  Convert.SaveToFile(Dir + 'pic.png');
  Convert.Free;
  MainForm.Grid.SelectCell(1, 1);
  Check(MainForm.InsertPictureFile(Dir + 'pic.png') = '', 'a picture inserted');
  Check((MainForm.Grid.Model.ObjectCount = 1) and (MainForm.Grid.SelectedObject = 0), 'it is an object of the sheet');
  MainForm.Grid.Model.ObjectPlace(0, pr, pc, pdx, pdy, pw, ph);
  Check((pr = 1) and (pc = 1) and (pw = 120) and (ph = 80), Format('at its cell and size: %d %d %d %d', [pr, pc, pw, ph]));
  MainForm.Grid.Model.SetObjectPlace(0, 4, 2, 0, 0, 60, 40);
  MainForm.Grid.Model.ObjectPlace(0, pr, pc, pdx, pdy, pw, ph);
  Check((pr = 4) and (pc = 2) and (pw = 60), 'moved and sized');
  MainForm.Grid.SelectedObject := 0;
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectedObject := -1;
  MainForm.Grid.SelectCell(10, 1);
  MainForm.Run(cmPaste);
  Check(MainForm.Grid.Model.ObjectCount = 2, 'a copy of it pasted');
  MainForm.Run(cmUndo);
  Check(MainForm.Grid.Model.ObjectCount = 1, 'and undone');
  Check(MainForm.WriteFile(Dir + 'pic.xlsx'), 'saved');
  MainForm.OpenUser(Dir + 'pic.xlsx');
  MainForm.SelectSheet(MainForm.Workbook.Count - 1);
  Check(MainForm.Grid.Model.ObjectCount = 1, 'and read back: ' + IntToStr(MainForm.Grid.Model.ObjectCount));

  { flash fill, under a heading and undone in one }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'Name'); Put(0, 1, 'First'); Put(1, 0, 'John Smith'); Put(1, 1, 'John'); Put(2, 0, 'Mary Jones'); Put(3, 0, 'Al Green');
  MainForm.Grid.SelectCell(2, 1);
  Check(MainForm.FlashFillColumn = '', 'flash fill runs');
  Check((At(2, 1) = 'Mary') and (At(3, 1) = 'Al') and (At(0, 1) = 'First'), 'flash fill: ' + At(2, 1) + ' ' + At(3, 1));
  MainForm.Run(cmUndo);
  Check(At(2, 1) = '', 'and undone');

  { spelling, when the library is there }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'A recieved paymnt'); Put(1, 0, 'recieved twice, Xqzed'); Put(2, 0, '=1+1'); Put(3, 0, 'ACME a@b.com X12');
  MainForm.Grid.SelectCell(0, 0);
  if Speller = nil then Speller := TTestSpeller.Create;
  MainForm.OnAskSpelling := @Speller.Ask;
  Said := '';
  Msg := MainForm.CheckSpelling;
  MainForm.OnAskSpelling := nil;
  if Pos('needs', Msg) = 0 then
  begin
    Check(Said = 'recieved;paymnt;Xqzed;', 'the words asked about: ' + Said);
    Check((At(0, 0) = 'A received payment') and (At(1, 0) = 'received twice, Xqzed'), 'corrected: ' + At(0, 0) + ' / ' + At(1, 0));
    MainForm.Run(cmUndo);
    Check(At(0, 0) = 'A recieved paymnt', 'and undone: ' + At(0, 0));
  end;

  { consolidate, from another sheet and this one }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'Item'); Put(0, 1, 'Qty'); Put(1, 0, 'Nuts'); Put(1, 1, '4'); Put(3, 0, 'Bolts'); Put(3, 1, '6'); Put(4, 0, 'Nuts'); Put(4, 1, '1');
  MainForm.Grid.SelectCell(8, 0);
  Check(MainForm.Consolidated('A1:B5', coSum, True, True) = '', 'consolidate runs');
  Check((At(9, 0) = 'Nuts') and (At(9, 1) = '5') and (At(10, 0) = 'Bolts') and (At(10, 1) = '6'), 'consolidated: ' + At(9, 0) + ' ' + At(9, 1));
  MainForm.Run(cmUndo);
  Check(At(9, 0) = '', 'and undone');

  { sparklines: a column of them beside a block, removed and undone }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '1'); Put(0, 1, '5'); Put(0, 2, '3'); Put(1, 0, '-2'); Put(1, 1, '4'); Put(1, 2, '1');
  Check(MainForm.AddSparklines('A1:C2', 'D1:D2', 1, True, True) = '', 'sparklines made');
  Check((MainForm.Workbook[MainForm.Workbook.Count - 1].Layout.SparkCount = 2) and (MainForm.Workbook[MainForm.Workbook.Count - 1].Layout.SparkAt(2, 4) >= 0), 'two of them');
  MainForm.Grid.SelectCell(0, 3);
  MainForm.Run(cmRemoveSparklines);
  Check(MainForm.Workbook[MainForm.Workbook.Count - 1].Layout.SparkCount = 1, 'one removed');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[MainForm.Workbook.Count - 1].Layout.SparkCount = 2, 'and back');
  Check(MainForm.AddSparklines('A1:C2', 'D1:D5', 0, False, False) <> '', 'a count that does not fit is refused');

  { goal seek and subtotals }
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '10'); Put(1, 0, '=A1*A1+A1'); Put(2, 0, 'x');
  Check(MainForm.GoalSeek('A2', '30', 'A1') = '', 'goal seek runs');
  Check((At(0, 0) = '5') and (At(1, 0) = '30'), 'goal seek: ' + At(0, 0) + ' ' + At(1, 0));
  MainForm.Run(cmUndo);
  Check(At(0, 0) = '10', 'and undone');
  Check(MainForm.GoalSeek('A2', '-100', 'A1') <> '', 'no such value');
  Check(At(0, 0) = '10', 'leaves the cell alone: ' + At(0, 0));
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'Who'); Put(0, 1, 'Amount');
  Put(1, 0, 'ann'); Put(1, 1, '1'); Put(2, 0, 'ann'); Put(2, 1, '2'); Put(3, 0, 'bob'); Put(3, 1, '4');
  MainForm.Grid.SelectCell(1, 0);
  Check(MainForm.Subtotals(MainForm.SubtotalBlock, 0, 9, [1]) = '', 'subtotals added');
  Check((At(3, 0) = 'ann Total') and (At(3, 1) = '3') and (At(5, 0) = 'bob Total') and (At(5, 1) = '4') and
    (At(6, 0) = 'Grand Total') and (At(6, 1) = '7'), 'subtotals: ' + At(3, 0) + At(3, 1) + At(5, 1) + At(6, 0) + At(6, 1));
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.GroupLevel(True, 2) = 2, 'and grouped');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.Subtotals(MainForm.SubtotalBlock, -1, 9, []);
  Check((At(3, 0) = 'bob') and (At(4, 0) = '') and (MainForm.Workbook[MainForm.CurrentSheet].Layout.GroupLevel(True, 2) = 0), 'removed again');

  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'second');
  MainForm.SheetMoved(nil, MainForm.CurrentSheet, 0);
  Check((MainForm.CurrentSheet = 0) and (At(0, 0) = 'second') and (MainForm.Workbook[1].Find(1, 1) <> nil), 'a dragged tab takes its sheet along');
end;

procedure FormatChecks;
var
  sh: TSheet;
  was, now: TCellStyle;
begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '3');
  MainForm.Grid.SelectCols(0, 0);
  MainForm.Run(cmBold);
  Check(sh.Layout.StyleOf(3, 1).Bold and sh.Layout.StyleOf(500, 1).Bold and (not sh.Layout.StyleOf(3, 2).Bold), 'a whole column can be made bold');
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(0, 2);
  MainForm.Run(cmPaste);
  Check(MainForm.Grid.Model.CellText(2, 2) = '3', 'a whole column can be copied');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(2, 0, True);
  MainForm.Run(cmStrike);
  Check(sh.Layout.StyleOf(2, 1).Strike and sh.Layout.StyleOf(2, 1).Bold, 'strikethrough, keeping the rest');
  MainForm.Run(cmStrike);
  Check(not sh.Layout.StyleOf(2, 1).Strike, 'and off again');
  was := sh.Layout.StyleOf(1, 1);
  now := was;
  now.NumFmt := '$#,##0.00';
  now.FontSize := 18;
  sh.Layout.SetStyle(2, 1, was);
  MainForm.ApplyChanged(was, now);
  Check((sh.Layout.StyleOf(3, 1).NumFmt = '$#,##0.00') and (sh.Layout.StyleOf(3, 1).FontSize = 18), 'what Format Cells changes goes to the whole selection');
  Check(MainForm.Grid.Model.CellText(2, 0) = '$3.00', 'and shows');
  MainForm.Run(cmUndo);
  Check(sh.Layout.StyleOf(3, 1).FontSize = 0, 'and can be undone');
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 1, 'Title'); Put(1, 0, '2.5');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(0, 3, True);
  MainForm.MergeCells(True, False);
  Check((sh.Layout.MergeCount = 1) and (MainForm.Grid.Model.EditText(0, 0) = 'Title') and (sh.Layout.StyleOf(1, 1).HAlign = haCenter), 'Merge and Centre keeps the value');
  MainForm.Run(cmMerge);
  Check(sh.Layout.MergeCount = 0, 'and merging again unmerges');
  MainForm.Run(cmUndo);
  Check(sh.Layout.MergeCount = 1, 'which can be undone');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.Run(cmDecMore);
  Check(MainForm.Grid.Model.CellText(1, 0) = '2.50', 'one decimal more');
  MainForm.Run(cmDecLess);
  MainForm.Run(cmDecLess);
  Check(sh.Layout.StyleOf(2, 1).NumFmt = '0', 'and two fewer');
  Check((ChangeDecimals('$#,##0.00;[Red]-$#,##0.00', -1) = '$#,##0.0;[Red]-$#,##0.0') and (ChangeDecimals('0%', 1) = '0.0%') and
        (ChangeDecimals('0.0E+00', -1) = '0E+00') and (ChangeDecimals('yyyy-mm-dd', 1) = 'yyyy-mm-dd') and
        (ChangeDecimals('"v.0" 0', 1) = '"v.0" 0.0'), 'decimals of format codes');
  MainForm.Run(cmNew);
end;

procedure CompleteChecks;
var
  c: TCompleter;
  caret: Integer;
  s: string;

  procedure Look(const text: string);
  begin
    c.Look(MainForm, Point(300, 300), text, Length(text));
  end;

begin
  c := MainForm.Completer;
  Look('=su');
  Check(c.Listing and (c.Name_(0) = 'SUBSTITUTE') and (c.Count >= 6), 'the functions that start as typed are listed');
  Look('=1+vlo');
  s := c.Accepted('=1+vlo', caret);
  Check((s = '=1+VLOOKUP(') and (caret = Length(s)), 'the chosen one is written in');
  Check(c.HandleKey(VK_ESCAPE) and not c.Visible, 'Escape closes the list');
  Look('=SUM(A1;');
  Check((not c.Listing) and c.Visible and (Pos('SUM(number1', c.HintText) = 1), 'inside a function its arguments show');
  Look('=ROUND(SUM(A1:A2)*(1+2);');
  Check(Pos('ROUND(', c.HintText) = 1, 'the outer function after an inner one is closed');
  Look('=A1');
  Check(not c.Visible, 'an address brings nothing up');
  Look('="su');
  Check(not c.Visible, 'nor does a text');
  Look('su');
  Check(not c.Visible, 'nor anything that is no formula');
  c.Close;
  MainForm.Run(cmNew);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.BeginEdit('', True);
  MainForm.Grid.Editor.Text := '=SU';
  MainForm.Grid.Editor.SelStart := 3;
  Application.ProcessMessages;
  Check(c.Listing, 'the list comes up as a cell is typed');
  MainForm.Grid.CancelEdit;
  MainForm.Grid.SelectCell(1, 0);
  Check(not c.Visible, 'and goes with the editing');
  MainForm.Run(cmNew);
end;

procedure KeyChecks;
var
  sh: TSheet;
  first: Integer;
begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '3'); Put(3, 0, '4');
  Put(0, 1, '=A1*10');
  MainForm.Grid.SelectCell(0, 1);
  MainForm.Grid.FillToNeighbour;
  Check((sh.Find(4, 2) <> nil) and (MainForm.Grid.Model.CellText(3, 1) = '40') and (MainForm.Grid.Selection.Bottom = 3),
        'the fill handle double click fills as far as the column beside');
  first := MainForm.CurrentSheet;
  MainForm.Run(cmInsertSheet);
  MainForm.ShowSheet(first);
  Check(MainForm.SheetKeys(VK_NEXT, [ssCtrl]) and (MainForm.CurrentSheet = first + 1), 'Ctrl+PgDn goes to the next sheet');
  MainForm.SheetKeys(VK_PRIOR, [ssCtrl]);
  Check(MainForm.CurrentSheet = first, 'Ctrl+PgUp goes back');
  MainForm.Grid.SelectCell(2, 1);
  MainForm.SheetKeys(VK_SPACE, [ssCtrl]);
  Check((MainForm.Grid.Selection.Left = 1) and (MainForm.Grid.Selection.Top = 0) and (MainForm.Grid.Selection.Bottom > 1000), 'Ctrl+Space takes the column');
  MainForm.Grid.SelectCell(2, 1);
  MainForm.SheetKeys(VK_SPACE, [ssShift]);
  Check((MainForm.Grid.Selection.Top = 2) and (MainForm.Grid.Selection.Bottom = 2) and (MainForm.Grid.Selection.Left = 0), 'Shift+Space takes the row');
  MainForm.Run(cmNew);
end;

procedure DataToolChecks;
var
  sh: TSheet;

  function T(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'fruit'); Put(0, 1, 'n');
  Put(1, 0, 'fig'); Put(1, 1, '1');
  Put(2, 0, 'date'); Put(2, 1, '2');
  Put(3, 0, 'FIG'); Put(3, 1, '1');
  Put(4, 0, 'fig'); Put(4, 1, '3');
  MainForm.RemoveDuplicatesIn(NormRange(1, 1, 5, 2), [1, 2], True);
  Check((T(1, 0) = 'fig') and (T(2, 0) = 'date') and (T(3, 0) = 'fig') and (T(3, 1) = '3') and (T(4, 0) = ''), 'rows repeated in both columns go');
  MainForm.RemoveDuplicatesIn(NormRange(1, 1, 4, 2), [1], True);
  Check((T(2, 0) = 'date') and (T(3, 0) = ''), 'or in the one chosen');
  MainForm.Run(cmUndo);
  Check(T(3, 1) = '3', 'and can be undone');
  Put(6, 0, 'a,b,"c,d",12,=x');
  Put(7, 0, 'e,,f');
  MainForm.SplitIn(NormRange(7, 1, 8, 1), ',', False);
  Check((T(6, 0) = 'a') and (T(6, 2) = 'c,d') and (T(6, 3) = '12') and (T(6, 4) = '=x') and (T(7, 1) = '') and (T(7, 2) = 'f'), 'text is cut into columns');
  MainForm.Run(cmNew);
end;

procedure SmallChecks;
var
  n: Integer;

  procedure Typed(const s: string);
  var
    k: Integer;
  begin
    for k := 1 to Length(s) do
    begin
      MainForm.Grid.Editor.SelText := s[k];
      Application.ProcessMessages;
    end;
  end;

begin
  MainForm.Run(cmNew);
  Put(0, 0, 'Charlotte'); Put(1, 0, 'Charles'); Put(2, 0, 'Dana');
  MainForm.Grid.SelectCell(3, 0);
  MainForm.Grid.BeginEdit('', True);
  MainForm.Grid.Editor.Text := '';
  Application.ProcessMessages;
  Typed('da');
  Check((MainForm.Grid.Editor.Text = 'dana') and (MainForm.Grid.Editor.SelText = 'na'), 'text is finished from the column');
  MainForm.Grid.CancelEdit;
  MainForm.Grid.SelectCell(3, 0);
  MainForm.Grid.BeginEdit('', True);
  MainForm.Grid.Editor.Text := '';
  Application.ProcessMessages;
  Typed('Char');
  Check(MainForm.Grid.Editor.Text = 'Char', 'nothing is guessed while two entries fit');
  Typed('lo');
  Check(MainForm.Grid.Editor.Text = 'Charlotte', 'until one does');
  MainForm.Grid.CancelEdit;
  Put(0, 2, '=1+2');
  MainForm.Run(cmShowFormulas);
  Check(Pos('1+2', MainForm.Grid.Model.CellText(0, 2)) > 0, 'formulas can be shown');
  MainForm.Run(cmShowFormulas);
  Check(MainForm.Grid.Model.CellText(0, 2) = '3', 'and values again');
  MainForm.Grid.SelectCell(0, 2);
  MainForm.SheetKeys(VK_5, [ssCtrl, ssShift]);
  Check(MainForm.Grid.Model.CellText(0, 2) = '300%', 'Ctrl+Shift+5 is percent');
  MainForm.Run(cmNew);
end;

procedure DragChecks;
var
  sh: TSheet;

  function T(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.EditText(r, c);
  end;

begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, '1'); Put(1, 0, '2'); Put(0, 2, '=A1+A2');
  Clipboard.AsText := 'kept';
  MainForm.GridMove(nil, Rect(0, 0, 0, 1), 4, 1, False);
  Check((T(0, 0) = '') and (T(4, 1) = '1') and (T(5, 1) = '2') and (T(0, 2) = '=B5+B6'), 'dragging cells moves them and formulas follow');
  Check(Clipboard.AsText = 'kept', 'without touching the clipboard');
  MainForm.GridMove(nil, Rect(1, 4, 1, 5), 4, 3, True);
  Check((T(4, 1) = '1') and (T(4, 3) = '1') and (T(5, 3) = '2'), 'with Ctrl they are copied');
  MainForm.Run(cmUndo);
  Check(T(4, 3) = '', 'and can be undone');
  MainForm.Grid.SelectCell(0, 0);
  Put(0, 0, 'x');
  MainForm.Run(cmBold);
  MainForm.Run(cmPainter);
  MainForm.Grid.SelectCell(2, 2);
  MainForm.Grid.SelectCell(3, 3, True);
  MainForm.PaintSelection;
  Check(sh.Layout.StyleOf(3, 3).Bold and sh.Layout.StyleOf(4, 4).Bold and (not sh.Layout.StyleOf(5, 5).Bold), 'the format painter paints');
  MainForm.SetSizes(True, 20);
  MainForm.Grid.SelectCell(0, 2);
  MainForm.Run(cmCopy);
  MainForm.Grid.SelectCell(0, 7);
  MainForm.PasteSpecialWith(pwWidths, False);
  Check(Abs(sh.Layout.ColWidth(8) - sh.Layout.ColWidth(3)) < 0.01, 'column widths can be pasted');
  MainForm.Run(cmNew);
end;

procedure MenuChecks;
var
  sh: TSheet;
  i: Integer;
  all: string;

  procedure Open_(area: TGridArea);
  var
    k: Integer;
  begin
    MainForm.GridContext(MainForm.Grid, area, MainForm.ClientToScreen(Point(200, 200)));
    all := '';
    for k := 0 to MainForm.ContextMenu.Count - 1 do all := all + MainForm.ContextMenu.Caption(k) + '|';
  end;

begin
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'a'); Put(1, 0, 'b'); Put(0, 1, 'a much longer piece of text than the column takes');
  MainForm.Grid.SelectCell(0, 0);
  Open_(gaCell);
  Check(MainForm.ContextMenu.Visible and (Pos('Delete...', all) > 0) and (Pos('Paste Special', all) > 0), 'a cell has a right-click menu');
  Check(FlatPopupOpen, 'the menu is a pop-up');
  CloseFlatPopups;
  Check(not MainForm.ContextMenu.Visible, 'the menu closes');
  Open_(gaColTitle);
  Check((Pos('Column Width', all) > 0) and (Pos('Delete Rows', all) = 0), 'a column heading has its own menu');
  CloseFlatPopups;
  Open_(gaRowTitle);
  Check((Pos('Row Height', all) > 0) and (Pos('Delete Columns', all) = 0), 'a row heading has its own menu');
  CloseFlatPopups;
  MainForm.Grid.SelectCols(1, 2);
  Check((MainForm.Grid.Selection.Left = 1) and (MainForm.Grid.Selection.Right = 2) and (MainForm.Grid.Selection.Top = 0) and
        (MainForm.Grid.Row = 0), 'selecting columns keeps the active cell at the top');
  MainForm.SetSizes(True, 20);
  Check((Abs(sh.Layout.ColWidth(2) - (20 * 7 + 5) * 0.75) < 0.5) and (Abs(sh.Layout.ColWidth(3) - sh.Layout.ColWidth(2)) < 0.01), 'a width goes to every selected column');
  MainForm.Grid.SelectCell(0, 1);
  MainForm.Run(cmFitCols);
  Check(sh.Layout.ColWidth(2) > (20 * 7 + 5) * 0.75, 'Fit Column Width fits the text');
  MainForm.Run(cmUndo);
  Check(Abs(sh.Layout.ColWidth(2) - (20 * 7 + 5) * 0.75) < 0.5, 'and can be undone');
  MainForm.Grid.SelectRows(1, 1);
  MainForm.SetSizes(False, 30);
  Check(Abs(sh.Layout.RowHeight(2) - 30) < 0.5, 'a row height in points');
  MainForm.SetSizes(False, 0);
  Check(sh.Layout.RowHidden(2), 'a height of 0 hides the row');
  MainForm.Run(cmNew);
  FormatChecks;
  TileChecks;
  HabitChecks;
  OutlineChecks;
end;

procedure CutChecks;
var
  one, two: TSheet;
  single: Boolean;
  f, g: string;
  r: TRange;
  t: string;

  function F_(s: TSheet; row, col: Integer): string;
  begin
    if (s.Find(row, col) <> nil) and (s.Find(row, col).Formula <> nil) then Result := s.Find(row, col).Formula.Text
    else Result := '';
  end;

  function V(s: TSheet; row, col: Integer): Double;
  begin
    Result := 0;
    if s.Find(row, col) <> nil then Result := s.Find(row, col).Val.Num;
  end;

begin
  MainForm.Run(cmNew);
  one := MainForm.Workbook[MainForm.CurrentSheet];
  MainForm.Run(cmInsertSheet);
  two := MainForm.Workbook[MainForm.CurrentSheet];
  MainForm.ShowSheet(MainForm.Workbook.IndexOf(one));
  Put(0, 0, '4'); Put(1, 0, '6'); Put(0, 1, '10');
  Put(2, 0, '=A1+A2+B1');             { goes along, and also reads B1 which stays }
  Put(0, 3, '=SUM(A1:A2)'); Put(1, 3, '=A3');
  one.SetName('Pair', NormRange(1, 1, 2, 1));
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(2, 0, True);
  MainForm.Run(cmCut);
  MainForm.ShowSheet(MainForm.Workbook.IndexOf(two));
  MainForm.Grid.SelectCell(4, 2);
  MainForm.Run(cmPaste);
  t := F_(two, 7, 3) + ' | ' + F_(one, 1, 4) + ' | ' + F_(one, 2, 4);
  Check((F_(two, 7, 3) = '=C5+C6+' + MainForm.Workbook.Names[0] + '.B1') and (V(two, 7, 3) = 20),
    'a cut formula reads its cut cells there and the others where they were: ' + t);
  Check((Pos('.C5:C6', F_(one, 1, 4)) > 0) and (V(one, 1, 4) = 10) and (Pos('.C7', F_(one, 2, 4)) > 0) and (V(one, 2, 4) = 20),
    'formulas left behind follow the cells: ' + t);
  Check(two.FindName('Pair', r) and (r.R1 = 5) and (r.C1 = 3) and not one.FindName('Pair', r), 'and so does a name');
  MainForm.Run(cmUndo);
  Check((F_(one, 1, 4) = '=SUM(A1:A2)') and (F_(one, 3, 1) = '=A1+A2+B1') and (two.Find(7, 3) = nil) and one.FindName('Pair', r),
    'one Undo puts it all back');

  { to another workbook }
  single := MainForm.SingleDocument;
  MainForm.SingleDocument := False;
  f := Dir + 'cutfrom.xlsx';
  g := Dir + 'cutto.xlsx';
  MainForm.Run(cmNew);
  one := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, '4'); Put(1, 0, '6'); Put(0, 1, '10'); Put(2, 0, '=A1+B1'); Put(0, 3, '=SUM(A1:A2)');
  MainForm.WriteFile(f);
  MainForm.Run(cmNew);
  two := MainForm.Workbook[MainForm.CurrentSheet];
  MainForm.WriteFile(g);
  MainForm.SelectDocument(MainForm.DocIndex - 1);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Grid.SelectCell(2, 0, True);
  MainForm.Run(cmCut);
  MainForm.SelectDocument(MainForm.DocIndex + 1);
  MainForm.Grid.SelectCell(4, 2);
  MainForm.Run(cmPaste);
  t := F_(two, 7, 3) + ' | ' + F_(one, 1, 4);
  Check((Pos('C5+', F_(two, 7, 3)) = 2) and (Pos('cutfrom.xlsx', F_(two, 7, 3)) > 0) and (V(two, 7, 3) = 14),
    'cut to another workbook, the formula links back for what stayed: ' + t);
  Check((Pos('cutto.xlsx', F_(one, 1, 4)) > 0) and (V(one, 1, 4) = 10), 'and what was left links to the cells: ' + t);
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.SingleDocument := single;
  MainForm.Run(cmNew);
  DeleteFile(f);
  DeleteFile(g);
end;

procedure TableChecks;
var
  ts: TTableSettings;
  look: TGridCellStyle;
  area: TFilterArea;
  d: TTableDef;
  sh: TSheet;
  f: string;
begin
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  MainForm.Run(cmNew);
  Put(0, 0, 'Item'); Put(0, 1, 'Qty'); Put(1, 0, 'a'); Put(1, 1, '2'); Put(2, 0, 'b'); Put(2, 1, '3');
  sh := MainForm.Workbook[0];
  d := Default(TTableDef);
  d.Name := 'Stock'; d.R1 := 1; d.C1 := 1; d.R2 := 3; d.C2 := 2; d.Header := True;
  SetLength(d.Columns, 2);
  d.Columns[0].Name := 'Item'; d.Columns[1].Name := 'Qty';
  SetLength(sh.Layout.Tables, 1);
  sh.Layout.Tables[0] := d;
  Inc(sh.Layout.TablesVersion);
  Put(0, 3, '=SUM(Stock[Qty])');
  Check(sh.Find(1, 4).Val.Num = 5, 'a table column is summed by name');
  Put(0, 1, 'Count');
  Check(sh.Find(1, 4).Raw = '=SUM(Stock[Count])', 'a new header renames the column in the formula: ' + sh.Find(1, 4).Raw);
  MainForm.Run(cmUndo);
  Check(sh.Find(1, 4).Raw = '=SUM(Stock[Qty])', 'and Undo puts it back: ' + sh.Find(1, 4).Raw);
  f := Dir + 'tbl.xlsx';
  MainForm.WriteFile(f);
  MainForm.Run(cmNew);
  MainForm.OpenUser(f);
  sh := MainForm.Workbook[0];
  Check((Length(sh.Layout.Tables) = 1) and (sh.Find(1, 4).Val.Num = 5), 'saved and read again');
  sh.Layout.Tables[0].Style := 'TableStyleMedium2';
  sh.Layout.Tables[0].RowStripes := True;
  look := DefaultGridStyle;
  MainForm.Grid.Model.CellStyle(0, 0, look);
  Check((look.BackColor = $4472C4) and look.Bold, 'the table is shaded');
  Check(MainForm.Grid.Model.CellButton(0, 1) = 0, 'no filter buttons yet');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.Run(cmAutoFilter);
  Check((MainForm.Grid.Model.CellButton(0, 1) = 1) and not sh.Layout.AutoOn, 'AutoFilter in a table gives the table its buttons');
  area := TableFilterArea(sh, 0);
  SetAreaCriterion(sh, area, 2, '3', True);
  ApplyFilters(sh, area);
  Check(sh.Layout.RowHidden(2) and (MainForm.Grid.Model.CellButton(0, 1) = 2), 'a choice hides the others');
  if Shot2 <> '' then Snap(Shot2 + '.table.png');
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmAutoFilter);
  Check(not sh.Layout.RowHidden(2) and (MainForm.Grid.Model.CellButton(0, 1) = 0), 'and taking the buttons away shows them');
  MainForm.Run(cmUndo);
  Check(sh.Layout.RowHidden(2) and (MainForm.Grid.Model.CellButton(0, 1) = 2), 'which Undo takes back');
  { typing under a table }
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'Item'); Put(0, 1, 'Qty'); Put(0, 2, 'Double');
  Put(1, 0, 'a'); Put(1, 1, '2'); Put(1, 2, '=B2*2');
  d := Default(TTableDef);
  d.Name := 'Stock';
  d.R1 := 1; d.C1 := 1; d.R2 := 2; d.C2 := 3;
  d.Header := True;
  SetLength(d.Columns, 3);
  d.Columns[0].Name := 'Item'; d.Columns[1].Name := 'Qty'; d.Columns[2].Name := 'Double';
  SetLength(sh.Layout.Tables, 1);
  sh.Layout.Tables[0] := d;
  Inc(sh.Layout.TablesVersion);
  Put(0, 4, '=SUM(Stock[Double])');
  MainForm.Grid.SelectCell(2, 0);
  Put(2, 0, 'b');
  Check((sh.Layout.Tables[0].R2 = 3) and (sh.Find(3, 3) <> nil) and (sh.Find(3, 3).Formula <> nil),
    'typing under a table adds the row, with the column''s formula');
  MainForm.Grid.SelectCell(2, 1);
  Put(2, 1, '5');
  Check((sh.Layout.Tables[0].R2 = 3) and (sh.Find(1, 5).Val.Num = 14), 'and what totals the column follows');
  MainForm.Run(cmUndo);
  MainForm.Run(cmUndo);
  Check((sh.Layout.Tables[0].R2 = 2) and ((sh.Find(3, 3) = nil) or (sh.Find(3, 3).Formula = nil))
    and ((sh.Find(3, 1) = nil) or (sh.Find(3, 1).Raw = '')), 'Undo takes the row back out');
  MainForm.Run(cmRedo);
  Check((sh.Layout.Tables[0].R2 = 3) and (sh.Find(3, 3) <> nil) and (sh.Find(3, 3).Formula <> nil), 'and Redo puts it back');
  { making one }
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'Fruit'); Put(0, 1, 'Sold'); Put(1, 0, 'fig'); Put(1, 1, '4'); Put(2, 0, 'date'); Put(2, 1, '6');
  Put(0, 4, '=SUM(Table1[Sold])');
  MainForm.Grid.SelectCell(1, 0);
  Check(MainForm.MakeTableHere(True) = '', 'a table is made of the data around the cursor');
  Check((Length(sh.Layout.Tables) = 1) and (sh.Layout.Tables[0].Name = 'Table1') and (sh.Layout.Tables[0].R2 = 3)
    and (sh.Layout.Tables[0].C2 = 2) and (sh.Layout.Tables[0].Columns[1].Name = 'Sold'), 'its columns named by the first row');
  Check((sh.Find(1, 5).Val.Num = 10) and (MainForm.Grid.Model.CellButton(0, 0) = 1), 'formulas find it, and it has buttons');
  Check(MainForm.MakeTableHere(True) <> '', 'not twice');
  MainForm.Run(cmUndo);
  Check(Length(sh.Layout.Tables) = 0, 'Undo takes it away');
  Check(MainForm.MakeTableHere(False) = '', 'and one without column names');
  Check((Length(sh.Layout.Tables) = 1) and (sh.Layout.Tables[0].R2 = 4) and (sh.Find(1, 1).Raw = '''Column1')
    and (sh.Find(2, 1).Raw <> '') and (sh.Layout.Tables[0].Columns[0].Name = 'Column1'), 'gets a row of names above its data');
  MainForm.WriteFile(f);
  MainForm.OpenUser(f);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Check((Length(sh.Layout.Tables) = 1) and (sh.Layout.Tables[0].Style = 'TableStyleMedium2'), 'saved and read again');
  { its settings }
  MainForm.Run(cmNew);
  sh := MainForm.Workbook[MainForm.CurrentSheet];
  Put(0, 0, 'Fruit'); Put(0, 1, 'Sold'); Put(1, 0, 'fig'); Put(1, 1, '4'); Put(2, 0, 'date'); Put(2, 1, '6');
  Put(0, 4, '=SUM(Table1[Sold])');
  MainForm.Grid.SelectCell(1, 0);
  Check(MainForm.MakeTableHere(True) = '', 'a table again');
  MainForm.Grid.SelectCell(1, 0);
  Check(MainForm.TableHere(ts) = 0, 'the cursor finds it');
  ts.Name := 'A1';
  Check((MainForm.ApplyTableSettings(ts) <> '') and (sh.Layout.Tables[0].Name = 'Table1'), 'a cell address is no name');
  ts.Name := 'Stock';
  ts.Totals := True;
  ts.Style := 'TableStyleDark3';
  Check(MainForm.ApplyTableSettings(ts) = '', 'renamed, with a totals row');
  Check((sh.Find(1, 5).Formula.Text = '=SUM(Stock[Sold])') and (sh.Layout.Tables[0].R2 = 4)
    and (sh.Find(4, 2).Val.Num = 10) and (sh.Find(1, 5).Val.Num = 10), 'formulas follow the name, and the column is added up');
  MainForm.Run(cmUndo);
  Check((sh.Layout.Tables[0].Name = 'Table1') and (sh.Layout.Tables[0].R2 = 3) and (sh.Find(1, 5).Formula.Text = '=SUM(Table1[Sold])')
    and ((sh.Find(4, 2) = nil) or (sh.Find(4, 2).Raw = '')), 'one Undo takes it all back');
  { a column beside it }
  MainForm.Grid.SelectCell(0, 2);
  Put(0, 2, 'Price');
  Check((sh.Layout.Tables[0].C2 = 3) and (sh.Layout.Tables[0].Columns[2].Name = 'Price'), 'typing beside it adds a column');
  MainForm.Run(cmUndo);
  Check((sh.Layout.Tables[0].C2 = 2) and ((sh.Find(1, 3) = nil) or (sh.Find(1, 3).Raw = '')), 'which Undo takes back');
  { plain cells again }
  MainForm.Grid.SelectCell(1, 0);
  MainForm.ConvertTableHere;
  Check((Length(sh.Layout.Tables) = 0) and (sh.Find(1, 5).Formula.Text = '=SUM($B$2:$B$3)') and (sh.Find(1, 5).Val.Num = 10)
    and (sh.Layout.StyleOf(1, 1).BackColor = $4472C4), 'converted: formulas name the cells, the colours stay');
  MainForm.Run(cmUndo);
  Check((Length(sh.Layout.Tables) = 1) and (sh.Find(1, 5).Formula.Text = '=SUM(Table1[Sold])'), 'and Undo brings the table back');
  MainForm.Run(cmNew);
  DeleteFile(f);
end;

procedure PageSetupChecks;
var
  ps: TSheetPageSetup;
  n1, n2, i: Integer;
  f: string;
begin
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  MainForm.Run(cmNew);
  for i := 0 to 120 do Put(i, 0, 'row ' + IntToStr(i));
  ps := MainForm.PageNow;
  n1 := MainForm.PrintToPdf(Dir + 'pg1.pdf', ps, False);
  Check(n1 > 1, 'a long sheet takes pages: ' + IntToStr(n1));
  MainForm.KeepPage(ps);
  Check(MainForm.Workbook[0].Layout.Page.Present, 'what was chosen is the sheet''s');
  ps.ScalePct := 0; ps.FitWide := 1; ps.FitTall := 1;
  ps.Landscape := True;
  ps.LeftMm := 5; ps.RightMm := 5;
  ps.Header := '&L&A&C&"Arial,Bold"&14Report&R&D';
  ps.Footer := '&CPage &P of &N';
  Check(MainForm.PrintToPdf(Dir + 'pg2.pdf', ps, False) = 1, 'fitted on one page');
  MainForm.KeepPage(ps);
  f := Dir + 'pg.xlsx';
  MainForm.WriteFile(f);
  MainForm.Run(cmNew);
  Check(not MainForm.Workbook[0].Layout.Page.Present, 'a new workbook has none');
  MainForm.OpenUser(f);
  ps := MainForm.PageNow;
  Check(ps.Landscape and (ps.ScalePct = 0) and (ps.FitTall = 1) and (Abs(ps.LeftMm - 5) < 0.01) and (ps.Footer = '&CPage &P of &N'),
    'saved and read again');
  ps.Landscape := False;
  MainForm.KeepPage(ps);
  Check(MainForm.Modified, 'a change counts as one');
  MainForm.Run(cmUndo);
  Check(MainForm.PageNow.Landscape, 'and is undone');
  MainForm.Run(cmNew);
  DeleteFile(f);
end;

procedure MoveChecks;
var
  fa, fb, s: string;

  function Raw(sheet, r, c: Integer): string;
  var
    x: TCell;
  begin
    if sheet >= MainForm.Workbook.Count then Exit('no sheet');
    x := MainForm.Workbook[sheet].Find(r, c);
    if x = nil then Result := '' else Result := x.Raw;
  end;

  function Sheets: string;
  var
    i: Integer;
  begin
    Result := '';
    for i := 0 to MainForm.Workbook.Count - 1 do Result := Result + MainForm.Workbook.Names[i] + ';';
  end;

  function Value(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  fa := Dir + 'move1.ods';
  fb := Dir + 'move2.ods';
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.Run(cmNew);
  Put(0, 0, '100');
  Check(MainForm.WriteFile(fb), 'the destination is saved');
  MainForm.Run(cmNew);
  Put(0, 0, '5');
  MainForm.Run(cmInsertSheet);
  MainForm.RenameSheetTo('Data');
  Put(0, 0, '=Sheet1.A1*2');
  Put(1, 0, '=A1+1');
  MainForm.Grid.SelectCell(1, 0);
  MainForm.Run(cmBold);
  MainForm.SelectSheet(0);
  Put(0, 1, '=Data.A2');
  Check(MainForm.WriteFile(fa), 'the source is saved');
  MainForm.SingleDocument := False;
  MainForm.OpenUser(fb);
  MainForm.SelectDocument(0);
  Check((MainForm.DocCount = 2) and (Sheets = 'Sheet1;Data;'), 'two workbooks: ' + Sheets);

  MainForm.SelectSheet(1);
  s := MainForm.MoveSheetTo(1, 1, False);
  Check((MainForm.DocIndex = 1) and (Sheets = 'Sheet1;Data;'), 'moved to the other workbook: ' + Sheets);
  Check(Raw(1, 1, 1) = '=''[move1.ods]Sheet1''.A1*2', 'what it read there is a link: ' + Raw(1, 1, 1));
  Check((Raw(1, 2, 1) = '=A1+1') and MainForm.Workbook[1].Layout.StyleOf(2, 1).Bold and (Value(1, 0) = '11'), 'its own cells came with their looks: ' + Value(1, 0));
  MainForm.SelectDocument(0);
  Check((Sheets = 'Sheet1;') and (Raw(0, 1, 2) = '=''[move2.ods]Data''.A2') and (Value(0, 1) = '11'), 'and what stayed links to it: ' + Raw(0, 1, 2) + ' ' + Value(0, 1));
  MainForm.Run(cmUndo);
  Check((Sheets = 'Sheet1;Data;') and (Raw(0, 1, 2) = '=Data.A2'), 'Undo there brings the sheet back: ' + Sheets + Raw(0, 1, 2));
  MainForm.Run(cmRedo);
  Check((Sheets = 'Sheet1;') and (Raw(0, 1, 2) = '=''[move2.ods]Data''.A2'), 'Redo moves it again: ' + Raw(0, 1, 2));
  MainForm.Run(cmUndo);
  MainForm.SelectDocument(1);
  MainForm.Run(cmUndo);
  Check(Sheets = 'Sheet1;', 'and Undo over there removes the copy: ' + Sheets);

  MainForm.SelectDocument(0);
  MainForm.SelectSheet(1);
  s := MainForm.MoveSheetTo(0, 2, True);
  Check((s = '') and (Sheets = 'Sheet1;Data;Data (2);'), 'a copy in the same workbook: ' + Sheets);
  Check((Raw(2, 1, 1) = '=Sheet1.A1*2') and (Raw(2, 2, 1) = '=A1+1'), 'reads what the first reads: ' + Raw(2, 1, 1));
  s := MainForm.MoveSheetTo(0, 0, False);
  Check(Sheets = 'Data (2);Sheet1;Data;', 'moved to the front: ' + Sheets);
  MainForm.Run(cmUndo);
  Check(Sheets = 'Sheet1;Data;Data (2);', 'and back: ' + Sheets);

  MainForm.SelectSheet(1);
  s := MainForm.MoveSheetTo(-1, 0, True);
  Check((MainForm.DocCount = 3) and (Sheets = 'Data;') and (Raw(0, 1, 1) = '=''[move1.ods]Sheet1''.A1*2'), 'a copy in a new workbook: ' + Sheets + Raw(0, 1, 1));
  Check(Value(0, 0) = '10', 'with its values: ' + Value(0, 0));
  s := MainForm.MoveSheetTo(-1, 0, True);
  MainForm.SelectDocument(0);
  MainForm.SelectSheet(0);
  s := MainForm.MoveSheetTo(-1, 0, True);
  Check(Sheets = 'Sheet1;', 'a sheet keeps its name in a new workbook: ' + Sheets);
  MainForm.CloseDocument(MainForm.DocIndex);
  MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.SelectDocument(2);
  { a workbook never saved cannot be linked to }
  s := MainForm.MoveSheetTo(1, 1, True);
  Check(MainForm.DocIndex = 1, 'copied from the new one');
  MainForm.CloseDocument(2);
  MainForm.SelectDocument(0);
  MainForm.SelectSheet(0);
  MainForm.Workbook.Activate;
  s := MainForm.MoveSheetTo(1, 0, False);
  Check(Pos('never saved', s) = 0, 'a move into a saved workbook loses nothing: ' + s);

  { a third open workbook that reads the sheet follows it too }
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.SingleDocument := True;
  MainForm.Run(cmNew);
  Put(0, 0, '3');
  MainForm.Run(cmInsertSheet);
  MainForm.RenameSheetTo('Rates');
  Put(0, 0, '7');
  Check(MainForm.WriteFile(Dir + 'from.ods'), 'the source saved');
  MainForm.Run(cmNew);
  Put(0, 0, '1');
  Check(MainForm.WriteFile(Dir + 'to.ods'), 'the destination saved');
  MainForm.Run(cmNew);
  Put(0, 0, '=''[from.ods]Rates''.A1*10');
  Check(MainForm.WriteFile(Dir + 'reader.ods'), 'the reader saved');
  MainForm.SingleDocument := False;
  MainForm.OpenUser(Dir + 'from.ods');
  MainForm.OpenUser(Dir + 'to.ods');
  Check(MainForm.DocCount = 3, 'three workbooks: ' + IntToStr(MainForm.DocCount));
  MainForm.SelectDocument(1);
  MainForm.SelectSheet(1);
  s := MainForm.MoveSheetTo(2, 1, False);
  MainForm.SelectDocument(0);
  Check((Raw(0, 1, 1) = '=''[to.ods]Rates''.A1*10') and (Value(0, 0) = '70'), 'the third follows: ' + Raw(0, 1, 1) + ' ' + Value(0, 0));
  MainForm.SelectDocument(1);
  MainForm.Run(cmUndo);
  MainForm.SelectDocument(0);
  Check(Raw(0, 1, 1) = '=''[from.ods]Rates''.A1*10', 'and back with Undo: ' + Raw(0, 1, 1));
end;

procedure BookChecks;
var
  fa, fb: string;
  n: Integer;
  k: Word;

  function Value(r, c: Integer): string;
  begin
    Result := MainForm.Grid.Model.CellText(r, c);
  end;

begin
  fa := Dir + 'first.ods';
  fb := Dir + 'second.ods';
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNo;
  MainForm.Run(cmNew);
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  Put(0, 0, '5'); Put(1, 0, '=Sheet1.A1*2');
  Check(MainForm.WriteFile(fa), 'the first workbook is saved');
  MainForm.Run(cmNew);
  Put(0, 0, '100'); Put(1, 0, '=Sheet1.A1*3');
  Check(MainForm.WriteFile(fb), 'and the second');
  MainForm.SingleDocument := False;
  MainForm.Run(cmNew);
  Check((MainForm.DocCount = 2) and (MainForm.DocIndex = 1) and (Value(0, 0) = ''), 'New adds a tab');
  MainForm.OpenUser(fa);
  Check((MainForm.DocCount = 2) and (Value(1, 0) = '10'), 'a file takes the place of an untouched new workbook');
  MainForm.SelectDocument(0);
  Check((Value(1, 0) = '300') and (MainForm.FileName = fb), 'the other tab holds the other file');
  MainForm.Grid.SelectCell(4, 2);
  MainForm.SelectDocument(1);
  Put(0, 0, '7');
  Check((Value(1, 0) = '14') and MainForm.Modified, 'a formula reads the sheet of its own workbook');
  MainForm.SelectDocument(0);
  Check(not MainForm.Modified and (MainForm.Grid.Row = 4) and (MainForm.Grid.Col = 2), 'each keeps its cursor and its unsaved mark');
  Put(0, 0, '200');
  Check(Value(1, 0) = '600', 'the second calculates too');
  Check(MainForm.Workbook[0].Find(2, 1).Raw = '=Sheet1.A1*3', 'its formula is its own');
  MainForm.SelectDocument(1);
  MainForm.Run(cmUndo);
  Check(Value(1, 0) = '10', 'Undo is per workbook');
  MainForm.SelectDocument(0);
  Check(Value(1, 0) = '600', 'and leaves the other alone');
  MainForm.OpenUser(fa);
  Check((MainForm.DocCount = 2) and (MainForm.DocIndex = 1), 'a file that is open is gone to');
  n := MainForm.DocCount;
  MainForm.Run(cmNew);
  Put(0, 0, '1');
  MainForm.CloseAnswer := mrCancel;
  MainForm.CloseDocument(MainForm.DocIndex);
  Check(MainForm.DocCount = n + 1, 'Cancel keeps the workbook open');
  MainForm.CloseAnswer := mrNo;
  MainForm.CloseDocument(MainForm.DocIndex);
  Check(MainForm.DocCount = n, 'No closes it');
  { a formula that reads the other workbook: first.ods is shown second, second.ods first }
  MainForm.SelectDocument(0);
  Put(0, 3, '=''[first.ods]Sheet1''.A1+1');
  Check(Value(0, 3) = '6', 'a cell of the other workbook: ' + Value(0, 3));
  MainForm.SelectDocument(1);
  Put(0, 0, '40');
  MainForm.SelectDocument(0);
  Check(Value(0, 3) = '41', 'and follows it: ' + Value(0, 3));
  { pointing: the formula is begun here and the address clicked over there }
  MainForm.Grid.SelectCell(1, 3);
  MainForm.Grid.BeginEdit('=', True);
  MainForm.SelectDocument(1);
  Check((MainForm.DocIndex = 1) and (MainForm.FormulaText = '='), 'typing goes on in the other workbook');
  MainForm.Grid.OnPoint(MainForm.Grid, 1, 0, 1, 0, True);
  Check(MainForm.FormulaText = '=''[first.ods]Sheet1''.A2', 'the address names the file: ' + MainForm.FormulaText);
  k := 13;
  MainForm.FormulaKey(k);
  Check((MainForm.DocIndex = 0) and (Value(1, 3) = '80'), 'Enter comes back with the value: ' + Value(1, 3));
  MainForm.Workbook.Activate;
  MainForm.Grid.SelectCell(0, 4);
  Put(0, 4, '=''[nowhere.ods]Sheet1''.A1');
  Check(Value(0, 4) = '#REF!', 'a file that is not open: ' + Value(0, 4));
  Put(0, 4, '');
  Check(MainForm.WriteFile(fb), 'saved with its links');
  MainForm.CloseDocument(1);
  MainForm.CloseDocument(0);
  MainForm.OpenUser(fb);
  Check((MainForm.DocCount = 1) and (Value(0, 3) = '41') and (Value(1, 3) = '80'), 'read again without the other file');
  MainForm.OpenUser(fa);
  MainForm.SelectDocument(1);
  Put(0, 0, '50');
  MainForm.SelectDocument(0);
  Check(Value(0, 3) = '51', 'and live again once it is open: ' + Value(0, 3));
  { rows put in and a sheet renamed in the source are followed, and Undo takes that back }
  MainForm.SelectDocument(1);
  MainForm.Grid.SelectCell(0, 0);
  MainForm.Run(cmInsertRow);
  MainForm.SelectDocument(0);
  Check((MainForm.Workbook[0].Find(2, 4).Raw = '=''[first.ods]Sheet1''.A3') and (Value(1, 3) = '100'), 'an inserted row is followed: ' + MainForm.Workbook[0].Find(2, 4).Raw);
  MainForm.SelectDocument(1);
  MainForm.Run(cmUndo);
  MainForm.SelectDocument(0);
  Check((MainForm.Workbook[0].Find(2, 4).Raw = '=''[first.ods]Sheet1''.A2') and (Value(1, 3) = '100'), 'and Undo there puts it back: ' + MainForm.Workbook[0].Find(2, 4).Raw);
  MainForm.SelectDocument(1);
  MainForm.RenameSheetTo('Data');
  MainForm.SelectDocument(0);
  Check((MainForm.Workbook[0].Find(2, 4).Raw = '=''[first.ods]Data''.A2') and (Value(1, 3) = '100'), 'a renamed sheet is followed: ' + MainForm.Workbook[0].Find(2, 4).Raw);
  MainForm.SelectDocument(1);
  MainForm.Run(cmUndo);
  MainForm.SelectDocument(0);
  Check(Value(1, 3) = '100', 'and back: ' + Value(1, 3));
  { files that are not open: read when a formula naming them is typed, or with Update Links }
  MainForm.CloseDocument(1);
  Put(0, 6, '=''[first.ods]Nothing''.A1');
  Check(Value(0, 6) = '#REF!', 'a sheet the file does not have: ' + Value(0, 6));
  Put(0, 6, '=''[first.ods]Sheet1''.A1*10');
  Check((MainForm.DocCount = 1) and (Value(0, 6) = '50'), 'a closed file is read for a typed formula: ' + Value(0, 6));
  MainForm.OpenUser(fa);
  Put(0, 0, '8');
  Check(MainForm.WriteFile(fa), 'the source is changed and saved');
  MainForm.CloseDocument(MainForm.DocIndex);
  Check(Value(0, 6) = '80', 'the open tab passed it on: ' + Value(0, 6));
  MainForm.SingleDocument := True;
  MainForm.Run(cmNew);
  Put(0, 0, '9');
  Check(MainForm.WriteFile(fa), 'the source changes while this is closed');
  MainForm.OpenUser(fb);
  MainForm.SingleDocument := False;
  Check(Value(0, 3) = '41', 'opening reads no other file: ' + Value(0, 3));
  MainForm.Run(cmUpdateLinks);
  Check((Value(0, 3) = '10') and MainForm.Modified, 'Update Links reads it again: ' + Value(0, 3));
  { copy in one tab, paste in another: second.ods is shown, first.ods is opened beside it }
  MainForm.OpenUser(fa);
  MainForm.SelectDocument(1);
  Put(8, 0, '3');
  Put(8, 1, '=Sheet1.A9*2+A9');
  MainForm.Grid.SelectCell(8, 0);
  MainForm.Run(cmBold);
  MainForm.Grid.SelectCell(8, 0);
  MainForm.Grid.SelectCell(8, 1, True);
  MainForm.Run(cmCopy);
  MainForm.SelectDocument(0);
  MainForm.Grid.SelectCell(10, 1);
  MainForm.Run(cmPaste);
  Check(MainForm.Workbook[0].Find(11, 3).Raw = '=''[first.ods]Sheet1''.B11*2+B11', 'pasted across: ' + MainForm.Workbook[0].Find(11, 3).Raw);
  Check(MainForm.Workbook[0].Layout.StyleOf(11, 2).Bold and (Value(10, 1) = '3'), 'with its looks: ' + Value(10, 1));
  MainForm.Run(cmUndo);
  Check((MainForm.Workbook[0].Find(11, 2) = nil) and not MainForm.Workbook[0].Layout.StyleOf(11, 2).Bold, 'and undone');
  MainForm.SelectDocument(1);
  MainForm.Grid.SelectCell(8, 0);
  MainForm.Run(cmCut);
  MainForm.SelectDocument(0);
  MainForm.Grid.SelectCell(12, 0);
  MainForm.Run(cmPaste);
  Check((Value(12, 0) = '3') and (MainForm.Workbook[0].Find(13, 1).Raw = '3'), 'a cut moves it: ' + Value(12, 0));
  MainForm.SelectDocument(1);
  Check((Value(8, 0) = '') and MainForm.Modified, 'out of the other workbook');
  MainForm.Run(cmUndo);
  Check(Value(8, 0) = '3', 'and Undo there brings it back: ' + Value(8, 0));
  MainForm.SelectDocument(0);
  MoveChecks;
  Application.ProcessMessages;
  if Shot <> '' then Snap(Shot + '.books.png');
  while MainForm.DocCount > 1 do MainForm.CloseDocument(MainForm.DocCount - 1);
  MainForm.Run(cmClose);
  Check((MainForm.DocCount = 1) and (MainForm.FileName = '') and (Value(0, 0) = ''), 'closing the last leaves a new one');
  MainForm.SingleDocument := True;
  MainForm.CloseAnswer := mrNone;
end;

{ the list of connections is mkdb's, one with mkdata: what the other writes stays as it is }
procedure SharedList;
var
  dir, file_: string;
  c: TDbSaved;
  was, now: TDbConnArray;
  l: TDbSavedList;
  i: Integer;
begin
  dir := IncludeTrailingPathDelimiter(SettingsDir) + 'shared';
  file_ := ConnectionsFileFor(dir);
  DeleteFile(file_);
  c := Default(TDbSaved);
  c.Name := 'far';
  c.Conn.Kind := skMysql;
  c.Conn.Host := 'far.invalid';
  c.Conn.Database := 'd';
  c.Conn.SslMode := 'verify-ca';
  PutConnection(file_, '', c);
  was := LoadConnections(dir);
  Check((Length(was) = 1) and (was[0].Kind = 'mysql') and (was[0].SslMode = 'verify-ca'), 'a connection mkdata wrote is here');
  { a dialog is open: one is changed in it while the other program adds one and changes the first }
  now := Copy(was);
  SetLength(now, 2);
  now[1] := Default(TDbConn);
  now[1].Name := 'file';
  now[1].Kind := 'sqlite';
  now[1].Path := '/x.db';
  c.Name := 'meanwhile';
  PutConnection(file_, '', c);
  c.Name := 'far';
  c.Conn.Database := 'changed';
  PutConnection(file_, 'far', c);
  SaveChanged(dir, was, now);
  l := uDbConnList.LoadConnections(file_);
  i := ConnectionIndex(l, 'far');
  Check((Length(l) = 3) and (i >= 0) and (l[i].Conn.Database = 'changed') and (l[i].Conn.SslMode = 'verify-ca'),
    'saving keeps what the other program added or changed');
  i := ConnectionIndex(l, 'file');
  Check((i >= 0) and (l[i].Conn.Database = '/x.db'), 'an SQLite file is written as the other reads it');
  now := Copy(was);
  SetLength(now, 0);
  SaveChanged(dir, was, now);
  Check(ConnectionIndex(uDbConnList.LoadConnections(file_), 'far') < 0, 'and a removed one goes');
  DeleteFile(file_);
  RemoveDir(dir);
end;

procedure SelfTest;
var
  rc: TRect;
  g: TFlatGrid;
  f: string;
  i: Integer;
  ps: TSheetPageSetup;
  cq: TCondRule;
  cs: TGridCellStyle;
  dq: TQueryDef;
  conns: TDbConnArray;
  once: Boolean;
  dbOut: string;
  pg: TStringArray;
begin
  g := MainForm.Grid;
  MainForm.SingleDocument := True;     { opening a saved file again reads it again }
  Dir := GetTempDir + 'mkcalc-test' + IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(Dir);
  Application.ProcessMessages;
  Put(0, 0, '5');
  Put(1, 0, '7');
  Put(2, 0, '=A1*A2');
  Put(0, 1, 'hello');
  Put(1, 1, '12%');
  Put(3, 0, '=SUM(A1:A3)');
  Check(Shown(2, 0) = '35', 'a formula is calculated: ' + Shown(2, 0));
  Check(Shown(3, 0) = '47', 'a sum: ' + Shown(3, 0));
  Check(Shown(1, 1) = '12%', 'a percent');
  Put(0, 0, '6');
  Check(Shown(2, 0) = '42', 'the formula follows: ' + Shown(2, 0));
  Check(MainForm.Modified, 'the document is modified');

  { format }
  g.SelectCell(0, 0);
  MainForm.Run(cmBold);
  Check(MainForm.Workbook[0].Layout.StyleOf(1, 1).Bold, 'bold');
  g.SelectCell(0, 0); g.SelectCell(2, 0, True);
  MainForm.Run(cmFmtNumber);
  Check(Shown(2, 0) = '42.00', 'number format on a range: ' + Shown(2, 0));

  { copy and paste: the formula moves with its cell }
  g.SelectCell(0, 0); g.SelectCell(2, 0, True);
  MainForm.Run(cmCopy);
  g.SelectCell(0, 3);
  MainForm.Run(cmPaste);
  Check(MainForm.Workbook[0].Find(3, 4).Raw = '=D1*D2', 'a pasted formula is shifted: ' + MainForm.Workbook[0].Find(3, 4).Raw);
  Check(Shown(2, 3) = '42.00', 'and gives the same: ' + Shown(2, 3));

  { insert and delete }
  g.SelectCell(1, 0);
  MainForm.Run(cmInsertRow);
  Check(MainForm.Workbook[0].Find(4, 1).Raw = '=A1*A3', 'a formula follows an inserted row: ' + MainForm.Workbook[0].Find(4, 1).Raw);
  MainForm.Run(cmDeleteRow);
  Check(Shown(2, 0) = '42.00', 'deleting it puts things back');

  { undo and redo }
  Put(5, 5, '99');
  Put(5, 5, '100');
  MainForm.Run(cmUndo);
  Check(Shown(5, 5) = '99', 'undo of a typed value: ' + Shown(5, 5));
  MainForm.Run(cmRedo);
  Check(Shown(5, 5) = '100', 'redo');
  MainForm.Run(cmUndo);
  MainForm.Run(cmUndo);
  Check(Shown(5, 5) = '', 'undo twice: the cell is empty again');
  g.SelectCell(0, 0); g.SelectCell(2, 0, True);
  MainForm.Run(cmCopy);
  g.SelectCell(0, 6);
  MainForm.Run(cmPaste);
  Check(Shown(2, 6) = '42.00', 'pasted');
  MainForm.Run(cmUndo);
  Check(Shown(2, 6) = '', 'undo of a paste');
  g.SelectCell(1, 0);
  MainForm.Run(cmInsertRow);
  Check(Shown(3, 0) = '42.00', 'row inserted');
  MainForm.Run(cmUndo);
  Check((Shown(2, 0) = '42.00') and (MainForm.Workbook[0].Find(3, 1).Raw = '=A1*A2'), 'undo of an insert: ' + Shown(2, 0));
  g.SelectCell(0, 0);
  MainForm.Run(cmBold);
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[0].Layout.StyleOf(1, 1).Bold, 'undo of a second bold toggle leaves the first');
  g.SelectCell(0, 0); g.SelectCell(2, 0, True);
  MainForm.Run(cmCut);
  g.SelectCell(0, 8);
  MainForm.Run(cmPaste);
  Check((Shown(2, 0) = '') and (Shown(2, 8) = '42.00'), 'cut and paste moves');
  MainForm.Run(cmUndo);
  Check((Shown(2, 0) = '42.00') and (Shown(2, 8) = ''), 'and undoes');

  { clear }
  g.SelectCell(0, 1);
  g.PressKey(VK_DELETE);
  Check(Shown(0, 1) = '', 'Delete clears');

  { sheets and formulas across them }
  MainForm.Run(cmInsertSheet);
  Check(MainForm.Workbook.Count = 2, 'a sheet is added');
  Put(0, 0, '=Sheet1.A1+100');
  Check(Shown(0, 0) = '106', 'a formula across sheets: ' + Shown(0, 0));

  { files }
  f := Dir + 'one.ods';
  Check(MainForm.WriteFile(f), 'saved as ods');
  Check(not MainForm.Modified, 'saving clears the modified mark');
  MainForm.OpenUser(Dir + 'one.ods');
  Check(MainForm.Workbook.Count = 2, 'reopened with two sheets');
  MainForm.SelectSheet(1);
  Check(Shown(0, 0) = '106', 'the formula across sheets after reopening: ' + Shown(0, 0));
  MainForm.SelectSheet(0);
  Check(MainForm.Workbook[0].Layout.StyleOf(1, 1).Bold, 'bold survives');
  MainForm.OpenUser(Dir + 'one.ods');
  f := Dir + 'two.xlsx';
  Check(MainForm.WriteFile(f), 'saved as xlsx');
  MainForm.OpenUser(f);
  Check(MainForm.Workbook.Count = 2, 'xlsx reopened with two sheets');
  f := Dir + 'three.csv';
  g.SelectCell(0, 0);
  MainForm.QueryNoAsk := True;      { no warning of what is lost; and read with the import window's suggestions }
  Check(MainForm.WriteFile(f), 'saved as csv');
  MainForm.OpenUser(f);
  MainForm.QueryNoAsk := False;
  Check(MainForm.Workbook.Count = 1, 'a csv has one sheet');
  Check(MainForm.FileName = f, 'file name');
  { pointing: a formula typed with the arrow keys and the mouse }
  MainForm.Run(cmNew);
  Put(0, 0, '3'); Put(1, 0, '4'); Put(2, 0, '5');
  g.SelectCell(4, 0);
  g.TypeText('=SUM(');
  Key(g, VK_UP, []);
  Check(g.Editor.Text = '=SUM(A4', 'an arrow points at the cell above: ' + g.Editor.Text);
  Key(g, VK_UP, [ssShift]);
  Key(g, VK_UP, [ssShift]);
  Check(g.Editor.Text = '=SUM(A2:A4', 'shift and arrows make a range: ' + g.Editor.Text);
  Key(g, VK_UP, []);
  Check(g.Editor.Text = '=SUM(A1', 'an arrow without shift points at one cell again: ' + g.Editor.Text);
  g.PointTo(0, 0, False);
  g.PointTo(2, 0, True);
  Check(g.Editor.Text = '=SUM(A1:A3', 'a drag over cells makes the range: ' + g.Editor.Text);
  if Shot2 <> '' then Snap(Shot2);
  Key(g, VK_F4, []);
  Check(g.Editor.Text = '=SUM($A$1:$A$3', 'F4 makes it absolute: ' + g.Editor.Text);
  g.Editor.SelStart := Length(g.Editor.Text);
  g.Editor.Text := g.Editor.Text + ')';
  g.Editor.SelStart := Length(g.Editor.Text);
  g.CommitEdit;
  Check(Shown(4, 0) = '12', 'the formula is calculated: ' + Shown(4, 0));
  g.SelectCell(5, 0);
  g.TypeText('=A1+');
  Key(g, VK_UP, []);
  Key(g, VK_UP, []);
  Check(g.Editor.Text = '=A1+A4', 'the second arrow moves the pointer on: ' + g.Editor.Text);
  g.CancelEdit;
  g.SelectCell(6, 0);
  g.TypeText('5');
  Key(g, VK_UP, []);
  Check(g.Row = 5, 'after a number the arrow leaves the cell: ' + IntToStr(g.Row));
  g.CancelEdit;

  if Shot2 <> '' then
  begin
    AboutShot := TAboutShot.Create;
    AboutShot.FileName := Shot2 + '.about.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmAbout);
    MainForm.ShowMenuGroup(1);
    g.SetFocus;
  end;

  { + and - start formulas, and pointing works after them; AutoSum }
  MainForm.WriteFile(Dir + 'p.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '4'); Put(1, 0, '6'); Put(2, 0, '+5');
  Check(Shown(2, 0) = '5', '+5 is the number 5: ' + Shown(2, 0));
  Put(3, 0, '+A1+A2');
  Check(Shown(3, 0) = '10', '+A1+A2 is a formula: ' + Shown(3, 0));
  Check(MainForm.Workbook[0].Find(4, 1).Raw = '=+A1+A2', 'stored with an equals sign: ' + MainForm.Workbook[0].Find(4, 1).Raw);
  Put(4, 0, '-A1*2');
  Check(Shown(4, 0) = '-8', 'minus starts a formula too: ' + Shown(4, 0));
  Put(5, 0, '+44 20 7946');
  Check(Shown(5, 0) = '+44 20 7946', 'a phone number stays text');
  g.SelectCell(6, 0);
  g.TypeText('+');
  Key(g, VK_UP, []);
  Check(g.Editor.Text = '+A6', 'an arrow points after a plus: ' + g.Editor.Text);
  Key(g, VK_UP, [ssShift]);
  Key(g, VK_UP, [ssShift]);
  Check(g.Editor.Text = '+A4:A6', 'and shift makes a range: ' + g.Editor.Text);
  g.CancelEdit;
  g.SelectCell(2, 1);
  Put(0, 1, '1'); Put(1, 1, '2');
  g.SelectCell(2, 1);
  MainForm.Run(cmAutoSum);
  Check(g.Editing and (g.Editor.Text = '=SUM(B1:B2)'), 'AutoSum on a cell offers the sum above: ' + g.Editor.Text);
  g.CommitEdit;
  Check(Shown(2, 1) = '3', 'and it is entered: ' + Shown(2, 1));
  g.SelectCell(0, 0); g.SelectCell(1, 1, True);
  MainForm.Run(cmAutoSum);
  Check((Shown(2, 0) = '10') and (Shown(2, 1) = '3'), 'a block gets a sum under each column: ' + Shown(2, 0) + ' ' + Shown(2, 1));
  MainForm.Run(cmUndo);
  Check(Shown(2, 0) = '5', 'and it is undone: ' + Shown(2, 0));

  { fill, date and time, Ctrl+Enter, Alt+Enter }
  MainForm.WriteFile(Dir + 'q.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(0, 1, '=A1*10'); Put(2, 0, 'Jan');
  g.SelectCell(0, 0); g.SelectCell(3, 1, True);
  MainForm.Run(cmFillDown);
  Check((Shown(3, 0) = '1') and (Shown(3, 1) = '10'), 'fill down copies the first row: ' + Shown(3, 1));
  MainForm.Run(cmUndo);
  Check(Shown(3, 0) = '', 'and is undone');
  g.SelectCell(0, 3); Put(0, 3, '1');
  g.SelectCell(0, 3); g.SelectCell(4, 3, True);
  MainForm.Run(cmFillSeries);
  Check(Shown(4, 3) = '5', 'a series: ' + Shown(4, 3));
  Put(6, 0, 'Mon');
  g.SelectCell(6, 0); g.SelectCell(6, 3, True);
  MainForm.Run(cmFillSeries);
  Check(Shown(6, 2) = 'Wed', 'days to the right: ' + Shown(6, 2));
  g.SelectCell(8, 0);
  MainForm.Run(cmInsertDate);
  Check(Length(Shown(8, 0)) = 10, 'the date is entered: ' + Shown(8, 0));
  Check(MainForm.Workbook[0].Layout.StyleOf(9, 1).NumFmt <> '', 'as a date');
  g.SelectCell(9, 0);
  MainForm.Run(cmInsertTime);
  Check(Pos(':', Shown(9, 0)) > 0, 'the time is entered: ' + Shown(9, 0));
  g.SelectCell(11, 0); g.SelectCell(12, 1, True);
  g.TypeText('7');
  Key(g, VK_RETURN, [ssCtrl]);
  Check((Shown(11, 0) = '7') and (Shown(12, 1) = '7') and (Shown(11, 1) = '7'), 'Ctrl+Enter fills the selection');
  MainForm.Run(cmUndo);
  Check(Shown(12, 1) = '', 'in one step');
  g.SelectCell(14, 0);
  g.TypeText('two');
  Key(g, VK_RETURN, [ssAlt]);
  g.Editor.SelText := 'lines';
  g.CommitEdit;
  Check(Pos(#10, MainForm.Workbook[0].Find(15, 1).Raw) > 0, 'Alt+Enter puts a line break in the text');
  Check(MainForm.Workbook[0].Layout.StyleOf(15, 1).Wrap, 'and wrap is on');

  { dragging the fill handle }
  MainForm.WriteFile(Dir + 'h.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(1, 0, '2'); Put(0, 1, 'Mon');
  g.SelectCell(0, 0); g.SelectCell(1, 0, True);
  g.OnFill(g, Rect(0, 0, 0, 1), Rect(0, 0, 0, 5));
  Check(Shown(5, 0) = '6', 'dragging the handle continues the numbers: ' + Shown(5, 0));
  MainForm.Run(cmUndo);
  Check(Shown(3, 0) = '', 'in one undo step');
  g.OnFill(g, Rect(1, 0, 1, 0), Rect(1, 0, 4, 0));
  Check(Shown(0, 4) = 'Thu', 'to the right: ' + Shown(0, 4));

  { sort }
  MainForm.WriteFile(Dir + 's.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Name'); Put(0, 1, 'Qty');
  Put(1, 0, 'pear'); Put(1, 1, '5'); Put(2, 0, 'Apple'); Put(2, 1, '12'); Put(3, 0, 'fig'); Put(3, 1, '3');
  g.SelectCell(2, 0);
  MainForm.Run(cmSortAsc);
  Check((Shown(1, 0) = 'Apple') and (Shown(2, 0) = 'fig') and (Shown(3, 0) = 'pear') and (Shown(0, 0) = 'Name'), 'A to Z by the column of the cell, the titles stay: ' + Shown(1, 0) + Shown(2, 0) + Shown(3, 0));
  Check(Shown(1, 1) = '12', 'the rows move whole');
  g.SelectCell(2, 1);
  MainForm.Run(cmSortDesc);
  Check((Shown(1, 1) = '12') and (Shown(3, 1) = '3'), 'Z to A by the quantity: ' + Shown(1, 1) + Shown(3, 1));
  MainForm.Run(cmUndo);
  Check(Shown(1, 1) = '12', 'undone: back to A to Z');
  MainForm.Run(cmUndo);
  Check(Shown(1, 0) = 'pear', 'and back to the start');
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.sort.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmSort);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { the Filter window opens (it once failed to take the focus) }
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.filter.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    Put(0, 0, 'Name'); Put(0, 1, 'Qty'); Put(1, 0, 'a'); Put(1, 1, '5'); Put(2, 0, 'b'); Put(2, 1, '9');
    g.SelectCell(1, 0);
    MainForm.Run(cmFilter);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { AutoFilter }
  MainForm.WriteFile(Dir + 'af.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Name'); Put(0, 1, 'Qty'); Put(1, 0, 'a'); Put(1, 1, '5'); Put(2, 0, 'b'); Put(2, 1, '9'); Put(3, 0, 'c'); Put(3, 1, '5');
  g.SelectCell(1, 0);
  MainForm.Run(cmAutoFilter);
  Check(MainForm.Grid.Model.CellButton(0, 1) = 1, 'AutoFilter puts a button on each title cell');
  Check(MainForm.Grid.Model.CellButton(1, 1) = 0, 'and on no other');
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
  begin
    SetAutoCrit(2, '5', True);
    Check(ApplyAutoFilter(MainForm.Workbook[MainForm.CurrentSheet]) = 2, 'choosing 5 leaves two rows');
    Check(RowHidden(3), 'the row with 9 is hidden');
  end;
  Check(MainForm.Grid.Model.CellButton(0, 1) = 2, 'a filtered column shows it');
  MainForm.Grid.Model.Changed;
  if Shot2 <> '' then Snap(Shot2 + '.auto.png');
  MainForm.WriteFile(Dir + 'af.ods');
  MainForm.OpenUser(Dir + 'af.ods');
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.AutoOn, 'the AutoFilter is still there after saving and opening');
  MainForm.Run(cmAutoFilter);
  Check(not MainForm.Workbook[MainForm.CurrentSheet].Layout.RowHidden(3), 'switching it off shows the rows again');
  MainForm.WriteFile(Dir + 'af.ods');

  { helper programs }
  MainForm.WriteFile(Dir + 'hp.ods');
  MainForm.Run(cmNew);
  ForceDirectories(SettingsDir);
  with TStringList.Create do
  try
    Add('command = python3 "' + ExpandFileName(ExtractFilePath(ParamStr(0)) + '../tools/helpers/example.py') + '"');
    SaveToFile(IncludeTrailingPathDelimiter(SettingsDir) + 'helpers.txt');
  finally
    Free;
  end;
  MainForm.LoadHelpers;
  MainForm.HelperNoAsk := True;
  Put(0, 0, '4'); Put(1, 0, '10');
  g.SelectCell(0, 0);
  MainForm.RunHelperAction(0, 0);
  Check(Length(g.Model.CellText(0, 0)) = 19, 'a helper''s single value goes into the cell: ' + g.Model.CellText(0, 0));
  Check(g.Model.CellText(1, 0) = '10', 'and only there');
  g.SelectCell(0, 2);
  g.SelectCell(2, 5, True);
  MainForm.RunHelperAction(0, 1);
  Check((g.Model.CellText(0, 2) = '1') and (g.Model.CellText(2, 5) = '12'), 'a block fills the selection: ' + g.Model.CellText(2, 5));
  Put(0, 0, '4');
  g.SelectCell(0, 0);
  g.SelectCell(1, 0, True);
  g.SelectCell(0, 0);
  g.SelectCell(1, 0, True);
  MainForm.RunHelperAction(0, 2);
  Check((g.Model.CellText(1, 0) = 'Total') and (g.Model.CellText(1, 1) = '14') and (g.Model.CellText(4, 1) = '10'), 'a summary of the selection is a block of labels and numbers');
  MainForm.Run(cmUndo);
  Check((g.Model.CellText(1, 0) = '10') and (g.Model.CellText(4, 1) = ''), 'one Undo takes the whole result back');

  { run again }
  Put(0, 0, '4'); Put(1, 0, '10');
  g.SelectCell(0, 0);
  g.SelectCell(1, 0, True);
  MainForm.RunHelperAction(0, 2);
  Check(MainForm.RunHelperAgain(0, MainForm.HelperBlockOf(0, 0)) and (g.Model.CellText(1, 1) = '14'),
    'run again sends what was sent: ' + g.Model.CellText(1, 1));
  Put(0, 7, '5'); Put(1, 7, '6');
  Check(MainForm.SetHelperInput(0, MainForm.HelperBlockOf(0, 0), 'A2') <> '', 'input inside the block is refused');
  Check(MainForm.SetHelperInput(0, MainForm.HelperBlockOf(0, 0), 'H1:H2') = '', 'input cells elsewhere');
  Check(MainForm.RunHelperAgain(0, MainForm.HelperBlockOf(0, 0)) and (g.Model.CellText(1, 1) = '11'),
    'run again reads the input cells: ' + g.Model.CellText(1, 1));
  Put(0, 7, '50');
  MainForm.WriteFile(Dir + 'hr.ods');
  MainForm.OpenUser(Dir + 'hr.ods');
  Check(MainForm.RunHelperAgain(0, MainForm.HelperBlockOf(0, 0)) and (g.Model.CellText(1, 1) = '56'),
    'and after the file is opened again: ' + g.Model.CellText(1, 1));
  MainForm.Run(cmUndo);
  Check(g.Model.CellText(1, 1) = '11', 'one Undo brings the old result back: ' + g.Model.CellText(1, 1));
  MainForm.WriteFile(Dir + 'hr.ods');
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.helpers.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmHelpers);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;
  DeleteFile(IncludeTrailingPathDelimiter(SettingsDir) + 'helpers.txt');
  MainForm.LoadHelpers;
  MainForm.WriteFile(Dir + 'hp.ods');

  { database queries }
  MainForm.WriteFile(Dir + 'db.ods');
  MainForm.Run(cmNew);
  ForceDirectories(SettingsDir);
  DeleteFile(Dir + 'q.db');
  DeleteFile(IncludeTrailingPathDelimiter(SettingsDir) + 'connections.ini');
  DeleteFile(IncludeTrailingPathDelimiter(SettingsDir) + 'trusted-queries.txt');
  if RunCommand('sqlite3', [Dir + 'q.db', 'create table o(id integer, region text, amount real);' +
    'insert into o values(1,''north'',10),(2,''south'',20),(3,''north'',30);'], dbOut) then
  begin
    SetLength(conns, 1);
    conns[0].Name := 'shop'; conns[0].Kind := 'sqlite'; conns[0].Path := Dir + 'q.db';
    SaveConnections(SettingsDir, conns);
    MainForm.QueryNoAsk := True;
    Put(0, 1, 'north');
    dq := Default(TQueryDef);
    dq.Name := 'orders'; dq.Conn := 'shop'; dq.Kind := 'sqlite';
    dq.Sql := 'select id, amount from o where region = :region order by id';
    dq.R := 3; dq.C := 1;
    SetLength(dq.Params, 1);
    dq.Params[0].Name := 'region'; dq.Params[0].Source := 'B1';
    once := True;
    Check(MainForm.ApplyQuery(0, -1, dq, 'Database Query', once), 'a query fills cells: ' + MainForm.LastQueryError);
    Check((g.Model.CellText(2, 0) = 'id') and (g.Model.CellText(3, 1) = '10') and (g.Model.CellText(4, 0) = '3'), 'header and rows');
    Check(Pos('orders', g.Model.CellNote(2, 0)) > 0, 'the first cell is marked');
    Put(5, 5, '=SUM(orders_amount)');
    Check(g.Model.CellText(5, 5) = '40', 'a formula names a column of the result: ' + g.Model.CellText(5, 5));
    Check(Pos('ORDERS_AMOUNT', g.Model.CellNote(2, 0)) > 0, 'the names are shown on the first cell');
    Put(0, 1, 'south');
    once := True;
    Check(MainForm.RefreshQuery(0, 0, once), 'refresh: ' + MainForm.LastQueryError);
    Check(g.Model.CellText(5, 5) = '20', 'the formula follows the result: ' + g.Model.CellText(5, 5));
    Check((g.Model.CellText(3, 0) = '2') and (g.Model.CellText(4, 0) = ''), 'a shorter result leaves no old rows');
    MainForm.Run(cmUndo);
    Check((g.Model.CellText(3, 0) = '1') and (g.Model.CellText(4, 0) = '3'), 'one Undo brings the old result back');
    Check(g.Model.CellText(5, 5) = '40', 'and the range the name stands for');
    Put(0, 1, '');
    once := True;
    Check(not MainForm.RefreshQuery(0, 0, once) and (Pos('empty', MainForm.LastQueryError) > 0), 'an empty parameter stops: ' + MainForm.LastQueryError);
    Check(g.Model.CellText(3, 0) = '1', 'and leaves the result alone');
    Put(0, 1, 'north');
    g.SelectCell(3, 0);
    Put(0, 4, 'beside');
    MainForm.WriteFile(Dir + 'db2.ods');
    MainForm.OpenUser(Dir + 'db2.ods');
    once := True;
    Check(MainForm.RefreshQuery(0, 0, once), 'the query is kept in the file: ' + MainForm.LastQueryError);
    if Shot2 <> '' then
    begin
      g.SelectCell(3, 0);
      QueryPreviewOnOpen := True;
      AboutShot.FileName := Shot2 + '.query.png';
      Application.QueueAsyncCall(@AboutShot.Take, 0);
      MainForm.Run(cmQueryEdit);
      QueryPreviewOnOpen := False;
      AboutShot.FileName := Shot2 + '.conn.png';
      Application.QueueAsyncCall(@AboutShot.Take, 0);
      MainForm.Run(cmDbConnections);
      MainForm.ActiveControl := g;
      g.SetFocus;
      SnapForm(MainForm, Shot2 + '.result.png');
    end;
    MainForm.WriteFile(Dir + 'db3.ods');
    MainForm.Run(cmNew);
    MainForm.QueryNoAsk := False;
  end;

  SharedList;

  { database queries on PostgreSQL: MKSHEET_PGTEST=host|database|user|password, with tools/sample-db.sql loaded }
  if GetEnvironmentVariable('MKSHEET_PGTEST') <> '' then
  begin
    pg := GetEnvironmentVariable('MKSHEET_PGTEST').Split('|');
    MainForm.Run(cmNew);
    SetLength(conns, 1);
    conns[0] := Default(TDbConn);
    conns[0].Name := 'sample'; conns[0].Kind := 'postgresql'; conns[0].Host := pg[0]; conns[0].Database := pg[1]; conns[0].User := pg[2];
    conns[0].AskPassword := True;            { never the keyring of whoever runs the test }
    SaveConnections(SettingsDir, conns);
    KeepForSession(AccountOf(conns[0]), pg[3]);
    MainForm.QueryNoAsk := True;
    Put(0, 1, 'north');
    dq := Default(TQueryDef);
    dq.Name := 'orders'; dq.Conn := 'sample'; dq.Kind := 'postgresql';
    dq.Sql := 'select o.id, c.name as customer, o.ordered, sum(i.quantity * p.price) as total, o.paid' + #10 +
      'from sample.orders o' + #10 + 'join sample.customers c on c.id = o.customer_id' + #10 +
      'join sample.order_items i on i.order_id = o.id' + #10 + 'join sample.products p on p.id = i.product_id' + #10 +
      'where c.region = :region' + #10 + 'group by o.id, c.name order by o.id';
    dq.R := 3; dq.C := 1;
    SetLength(dq.Params, 1);
    dq.Params[0].Name := 'region'; dq.Params[0].Source := 'B1';
    once := True;
    Check(MainForm.ApplyQuery(0, -1, dq, 'Database Query', once), 'a PostgreSQL query with joins: ' + MainForm.LastQueryError);
    Check((g.Model.CellText(2, 1) = 'customer') and (Length(g.Model.CellText(3, 2)) = 10) and (Pos('-', g.Model.CellText(3, 2)) = 5),
      'a date shows as a date: ' + g.Model.CellText(3, 2));
    MainForm.WriteFile(Dir + 'pg.ods');
    MainForm.OpenUser(Dir + 'pg.ods');
    once := True;
    Check(MainForm.RefreshQuery(0, 0, once), 'refresh after reopening: ' + MainForm.LastQueryError);
    Check(Length(g.Model.CellText(3, 2)) = 10, 'the date format is saved: ' + g.Model.CellText(3, 2));
    if Shot2 <> '' then
    begin
      SnapForm(MainForm, Shot2 + '.pg.png');
      AboutShot.FileName := Shot2 + '.pgconn.png';
      Application.QueueAsyncCall(@AboutShot.Take, 0);
      MainForm.Run(cmDbConnections);
      MainForm.ActiveControl := g;
      g.SetFocus;
    end;
    MainForm.WriteFile(Dir + 'pg2.ods');
    MainForm.Run(cmNew);
    MainForm.QueryNoAsk := False;
  end;

  { the same on MariaDB: MKSHEET_MYTEST=host|database|user|password, with tools/sample-db-mysql.sql loaded }
  if GetEnvironmentVariable('MKSHEET_MYTEST') <> '' then
  begin
    pg := GetEnvironmentVariable('MKSHEET_MYTEST').Split('|');
    MainForm.Run(cmNew);
    SetLength(conns, 1);
    conns[0] := Default(TDbConn);
    conns[0].Name := 'samplemy'; conns[0].Kind := 'mysql'; conns[0].Host := pg[0]; conns[0].Database := pg[1]; conns[0].User := pg[2];
    conns[0].AskPassword := True;
    SaveConnections(SettingsDir, conns);
    KeepForSession(AccountOf(conns[0]), pg[3]);
    MainForm.QueryNoAsk := True;
    Put(0, 1, 'north');
    dq := Default(TQueryDef);
    dq.Name := 'orders'; dq.Conn := 'samplemy'; dq.Kind := 'mysql';
    dq.Sql := 'select o.id, c.name as customer, o.ordered, sum(i.quantity * p.price) as total, o.paid' + #10 +
      'from sample_orders o' + #10 + 'join sample_customers c on c.id = o.customer_id' + #10 +
      'join sample_order_items i on i.order_id = o.id' + #10 + 'join sample_products p on p.id = i.product_id' + #10 +
      'where c.region = :region' + #10 + 'group by o.id, c.name, o.ordered, o.paid order by o.id';
    dq.R := 3; dq.C := 1;
    SetLength(dq.Params, 1);
    dq.Params[0].Name := 'region'; dq.Params[0].Source := 'B1';
    once := True;
    Check(MainForm.ApplyQuery(0, -1, dq, 'Database Query', once), 'a MariaDB query with joins: ' + MainForm.LastQueryError);
    Check((g.Model.CellText(2, 1) = 'customer') and (Length(g.Model.CellText(3, 2)) = 10) and (g.Model.CellText(3, 4) <> ''),
      'MariaDB date and boolean: ' + g.Model.CellText(3, 2) + ' ' + g.Model.CellText(3, 4));
    MainForm.WriteFile(Dir + 'my.ods');
    MainForm.OpenUser(Dir + 'my.ods');
    once := True;
    Check(MainForm.RefreshQuery(0, 0, once), 'MariaDB refresh after reopening: ' + MainForm.LastQueryError);
    if Shot2 <> '' then
    begin
      AboutShot.FileName := Shot2 + '.myconn.png';
      Application.QueueAsyncCall(@AboutShot.Take, 0);
      MainForm.Run(cmDbConnections);
      MainForm.ActiveControl := g;
      g.SetFocus;
    end;
    MainForm.WriteFile(Dir + 'my2.ods');
    MainForm.Run(cmNew);
    MainForm.QueryNoAsk := False;
  end;

  { validation and notes }
  ValStub := TValStub.Create;
  MainForm.WriteFile(Dir + 'vn.ods');
  MainForm.Run(cmNew);
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
  begin
    AddVal(NewValRule(NormRange(1, 1, 5, 1), 0, 0, '1', '10'));
    AddVal(NewValRule(NormRange(1, 2, 5, 2), 2, 0, 'red,green', ''));
    SetNote(2, 3, 'check this');
  end;
  vm := MainForm.Grid.Model as TSheetModel;
  vm.OnValidate := @ValStub.Refuse;
  vm.Changed;
  Check(vm.SetCellText(0, 0, '5') and (vm.CellText(0, 0) = '5'), 'an entry that fits the rule is taken');
  ValStub.Msg := '';
  Check(not vm.SetCellText(1, 0, '50') and (ValStub.Msg <> ''), 'one that does not is refused with a message: ' + ValStub.Msg);
  Check(vm.CellText(1, 0) = '', 'and not put into the cell');
  ValStub.Allow := True;
  Check(vm.SetCellText(1, 0, '60') and (vm.CellText(1, 0) = '60'), 'a warning the user goes on from lets it in');
  vm.ActiveR := 0; vm.ActiveC := 1;
  Check(vm.CellButton(0, 1) = 1, 'the cell of a list rule has its button when the cursor is on it');
  vm.ActiveR := 0; vm.ActiveC := 0;
  Check(vm.CellButton(0, 1) = 0, 'and not otherwise');
  Check((vm.CellNote(1, 2) = 'check this') and (vm.CellNote(0, 0) = ''), 'a note is known to the grid');
  MainForm.WriteFile(Dir + 'vn.ods');
  MainForm.OpenUser(Dir + 'vn.ods');
  Check((MainForm.Workbook[MainForm.CurrentSheet].Layout.ValCount = 2) and (MainForm.Workbook[MainForm.CurrentSheet].Layout.NoteAt(2, 3) = 'check this'), 'rules and notes stay after saving and opening');
  vm := MainForm.Grid.Model as TSheetModel;          { the file was opened again }
  Check(not vm.CellPrompt(0, 0, ph, pt), 'no message without one in the rule');
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
  begin
    vr := NewValRule(NormRange(1, 4, 5, 4), 4, 4, '2026-01-01', '');
    vr.InTitle := 'Due date'; vr.InMsg := 'A date in 2026';
    AddVal(vr);
  end;
  vm := MainForm.Grid.Model as TSheetModel;
  vm.OnValidate := @ValStub.Refuse;
  Check(vm.CellPrompt(0, 3, ph, pt) and (ph = 'Due date') and (pt = 'A date in 2026'), 'the message of a rule is known to the grid');
  ValStub.Allow := False;
  Check(vm.SetCellText(0, 3, '2026-05-01') and not vm.SetCellText(1, 3, '2025-05-01'), 'a date rule in the grid');
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.valid.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    g.SelectCell(0, 0);
    MainForm.Run(cmValidation);
    AboutShot.FileName := Shot2 + '.note.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    g.SelectCell(1, 2);
    MainForm.Run(cmNote);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { hiding rows and columns, show all }
  MainForm.WriteFile(Dir + 'hide.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Name'); Put(0, 1, 'Qty');
  Put(1, 0, 'pear'); Put(1, 1, '5'); Put(2, 0, 'Apple'); Put(2, 1, '12'); Put(3, 0, 'fig'); Put(3, 1, '30');
  g.SelectCell(2, 0); g.SelectCell(2, 1, True);
  MainForm.Run(cmHideRows);
  Check(MainForm.Grid.Model.RowHeight(2) = 0, 'a hidden row has no height');
  g.SelectCell(1, 0);
  g.PressKey(VK_DOWN);
  Check(g.Row = 3, 'the arrow key skips it: ' + IntToStr(g.Row));
  g.SelectCell(2, 0);
  MainForm.Run(cmUnhide);
  Check(MainForm.Grid.Model.RowHeight(2) > 0, 'unhide');
  g.SelectCell(0, 1);
  MainForm.Run(cmHideCols);
  Check(MainForm.Grid.Model.ColWidth(1) = 0, 'a hidden column');
  MainForm.Run(cmUnhide);
  Check(MainForm.Grid.Model.ColWidth(1) > 0, 'and shown again');
  g.SelectCell(2, 0);
  MainForm.Run(cmShowAllRows);

  { Undo of hiding, AutoFilter and the sheet commands }
  MainForm.WriteFile(Dir + 'un.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Name'); Put(0, 1, 'Qty'); Put(1, 0, 'a'); Put(1, 1, '5'); Put(2, 0, 'b'); Put(2, 1, '9');
  g.SelectCell(2, 0);
  MainForm.Run(cmHideRows);
  MainForm.Run(cmUndo);
  Check(MainForm.Grid.Model.RowHeight(2) > 0, 'Undo shows a hidden row again');
  MainForm.Run(cmRedo);
  Check(MainForm.Grid.Model.RowHeight(2) = 0, 'and Redo hides it');
  MainForm.Run(cmUndo);
  g.SelectCell(0, 1);
  MainForm.Run(cmHideCols);
  MainForm.Run(cmUndo);
  Check(MainForm.Grid.Model.ColWidth(1) > 0, 'a hidden column too');
  g.SelectCell(0, 0);
  MainForm.Run(cmUnhide);        { nothing is hidden: no step of its own }
  MainForm.Run(cmUndo);
  Check(Shown(2, 1) = '', 'a command that changes nothing adds no step: ' + Shown(2, 1));
  MainForm.Run(cmRedo);
  g.SelectCell(1, 0);
  MainForm.Run(cmAutoFilter);
  MainForm.Run(cmUndo);
  Check(not MainForm.Workbook[0].Layout.AutoOn, 'Undo takes the AutoFilter off');
  MainForm.Run(cmRedo);
  Check(MainForm.Workbook[0].Layout.AutoOn, 'and Redo puts it on');
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '=Sheet1.B2*2');
  MainForm.Run(cmUndo);                       { the typing }
  MainForm.Run(cmUndo);                       { the new sheet }
  Check(MainForm.Workbook.Count = 1, 'Undo takes a new sheet away: ' + IntToStr(MainForm.Workbook.Count));
  MainForm.Run(cmRedo); MainForm.Run(cmRedo);
  Check((MainForm.Workbook.Count = 2) and (Shown(0, 0) = '10'), 'and Redo brings it back with what it held');
  MainForm.SelectSheet(0);
  MainForm.RenameSheetTo('Stock');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook.Names[0] = 'Sheet1', 'Undo of a rename');
  MainForm.DeleteSheetAt(0, False);
  Check(MainForm.Workbook.Count = 1, 'a sheet is deleted');
  MainForm.Run(cmUndo);
  Check((MainForm.Workbook.Count = 2) and (MainForm.Workbook.Names[0] = 'Sheet1') and (MainForm.CurrentSheet = 0) and (Shown(1, 1) = '5'),
    'Undo brings the deleted sheet back');
  MainForm.SelectSheet(1);
  Check(Shown(0, 0) = '10', 'and the formula that used it works: ' + Shown(0, 0));
  MainForm.SelectSheet(0);
  MainForm.Run(cmUndo); MainForm.Run(cmUndo); MainForm.Run(cmUndo);        { the typing, the new sheet, the AutoFilter }
  Check((MainForm.Workbook.Count = 1) and not MainForm.Workbook[0].Layout.AutoOn, 'the steps from before the deletion are still there');

  { print preview and a zoom typed by hand }
  MainForm.WriteFile(Dir + 'pv.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Preview'); Put(0, 1, '12'); Put(80, 0, 'on the second page');
  PreviewProbe := @ProbePreview;
  PreviewSeen := 0;
  MainForm.Run(cmPreview);
  PreviewProbe := nil;
  Check(PreviewSeen = 2, 'the preview has the pages: ' + IntToStr(PreviewSeen));
  MainForm.SetZoomText('137%');
  Check(MainForm.Grid.Zoom = 137, 'a zoom of its own: ' + IntToStr(MainForm.Grid.Zoom));
  MainForm.SetZoomText('9999');
  Check(MainForm.Grid.Zoom = 400, 'kept within bounds');
  MainForm.SetZoomText('big');
  Check(MainForm.Grid.Zoom = 400, 'words change nothing');
  MainForm.Run(cmZoom100);

  { sizing to the content }
  MainForm.WriteFile(Dir + 'fit.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'a fairly long piece of text in one cell');
  g.AutoFitColumn(0);
  Check(MainForm.Grid.Model.ColWidth(0) > 200, 'fit the column to the text: ' + IntToStr(MainForm.Grid.Model.ColWidth(0)));
  MainForm.WriteFile(Dir + 'fit.ods');

  { a double click on a border, with all selected }
  MainForm.Run(cmNew);
  Put(0, 0, 'a fairly long piece of text in one cell');
  Put(0, 2, 'another fairly long piece of text here');
  g.SelectAll;
  g.AutoFitSelected(True, 0);
  Check((g.Model.ColWidth(0) > 200) and (g.Model.ColWidth(2) > 200), 'every selected column is fitted');
  MainForm.WriteFile(Dir + 'fit.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'a fairly long piece of text in one cell');
  Put(0, 2, 'another fairly long piece of text here');
  g.SelectCell(0, 0);
  g.AutoFitSelected(True, 2);
  Check((g.Model.ColWidth(0) < 200) and (g.Model.ColWidth(2) > 200), 'with none selected only that column');
  MainForm.WriteFile(Dir + 'fit.ods');

  { back to the default width and height }
  MainForm.Run(cmNew);
  g.SelectCell(1, 1);
  MainForm.SetSizes(True, 30);
  MainForm.SetSizes(False, 40);
  MainForm.SetSizes(True, UsualSize);
  MainForm.SetSizes(False, UsualSize);
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
    Check(not ColWidthIsSet(2) and not RowHeightIsSet(2), 'default width and height: no size of their own');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.RowHeight(2) = 40, 'undo brings the height back');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.ColWidthIsSet(2), 'and the width');
  MainForm.WriteFile(Dir + 'fit.ods');

  { text files: read without asking here; one that is no .csv or .tsv is not saved over }
  with TStringList.Create do
  try
    Text := 'Code,When' + LineEnding + '007,2026-12-31';
    SaveToFile(Dir + 'imp.txt');
  finally
    Free;
  end;
  MainForm.QueryNoAsk := True;
  MainForm.OpenUser(Dir + 'imp.txt');
  MainForm.QueryNoAsk := False;
  Check((g.Model.ColWidth(1) > 70) and not MainForm.Modified, 'a date column is widened, with nothing to save');
  Check(Pos('Untitled', MainForm.Caption) = 1, 'a .txt is opened as a new workbook: ' + MainForm.Caption);

  { a text file saved again is the file it was, with what was changed }
  with TFileStream.Create(Dir + 'keep.csv', fmCreate) do
  try
    f := 'Code;Name;When;Ok' + #13#10 + '007;caf'#$E9';2026-12-31;TRUE' + #13#10;
    WriteBuffer(f[1], Length(f));
  finally
    Free;
  end;
  MainForm.Run(cmNew);
  MainForm.QueryNoAsk := True;
  MainForm.OpenUser(Dir + 'keep.csv');
  Put(1, 1, 'tea');
  MainForm.WriteFile(Dir + 'keep.csv');
  MainForm.QueryNoAsk := False;
  with TStringStream.Create('') do
  try
    LoadFromFile(Dir + 'keep.csv');
    Check(DataString = 'Code;Name;When;Ok' + #13#10 + '007;tea;2026-12-31;TRUE' + #13#10,
      'saved with its separator, line ends, zeros and dates: ' + DataString);
  finally
    Free;
  end;

  { what a text file would drop }
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(0, 1, 'TRUE');
  Check(MainForm.SaveSurvivesRecentMenu, 'Save and Ctrl+S stay after the File menu lists recent files');
  Check(MainForm.TextFileDrops = '', 'values lose nothing in a text file: ' + MainForm.TextFileDrops);
  Put(1, 0, '=A1+1');
  Check(Pos('Formulas', MainForm.TextFileDrops) = 1, 'formulas do: ' + MainForm.TextFileDrops);
  MainForm.WriteFile(Dir + 'fit.ods');

  { the border list }
  MainForm.WriteFile(Dir + 'bd.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(1, 1, '2');
  g.SelectCell(0, 0); g.SelectCell(1, 1, True);
  MainForm.ApplyBorders(5);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(1, 1).Borders[1].Kind = bkThin, 'all borders: the inner edge too');
  MainForm.ApplyBorders(7);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(2, 2).Borders[3].Kind = bkThick, 'thick outside');
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(1, 1).Borders[1].Kind = bkThin, 'which leaves the inner ones');
  MainForm.ApplyBorders(4);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(2, 2).Borders[3].Kind = bkNone, 'no border');
  MainForm.ApplyBorders(9);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleOf(2, 1).Borders[3].Kind = bkDouble, 'double bottom');
  MainForm.WriteFile(Dir + 'bd.ods');

  { range names }
  MainForm.WriteFile(Dir + 'nm.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(1, 0, '2'); Put(2, 0, '3');
  g.SelectCell(0, 0); g.SelectCell(2, 0, True);
  MainForm.NameEnter('Sales');
  g.SelectCell(5, 2);
  Put(5, 2, '=SUM(Sales)');
  Check(Shown(5, 2) = '6', 'a name typed in the name box is used in a formula: ' + Shown(5, 2));
  g.SelectCell(8, 8);
  MainForm.NameEnter('sales');
  Check((g.Row = 2) and (g.Col = 0), 'and typing it goes there: ' + IntToStr(g.Row));
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.names.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmNames);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;
  MainForm.WriteFile(Dir + 'nm.ods');

  { the function wizard }
  Put(0, 0, '4'); Put(1, 0, '5');
  g.SelectCell(3, 0);
  MainForm.InsertText('SUM(A1:A2)');
  Check(g.Editing and (g.Editor.Text = '=SUM(A1:A2)'), 'a function from the wizard starts a formula: ' + g.Editor.Text);
  g.CommitEdit;
  Check(Shown(3, 0) = '9', 'and works: ' + Shown(3, 0));
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.func.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmFunction2);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { conditional formats }
  MainForm.WriteFile(Dir + 'cf.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '3'); Put(1, 0, '30');
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
  begin
    cq := NewCondRule(NormRange(1, 1, 5, 1), 4, '10', '');
    cq.BackColor := $FFC7CE;
    AddCond(cq);
  end;
  MainForm.Grid.Model.Changed;
  cs := DefaultGridStyle;
  MainForm.Grid.Model.CellStyle(1, 0, cs);
  Check(cs.BackColor = $FFC7CE, 'a cell that meets a rule shows its look');
  cs := DefaultGridStyle;
  MainForm.Grid.Model.CellStyle(0, 0, cs);
  Check(cs.BackColor = -1, 'one that does not keeps its own');
  MainForm.WriteFile(Dir + 'cf.ods');
  MainForm.OpenUser(Dir + 'cf.ods');
  cs := DefaultGridStyle;
  MainForm.Grid.Model.CellStyle(1, 0, cs);
  Check(cs.BackColor = $FFC7CE, 'and after saving and opening again');
  Put(2, 0, '12'); Put(3, 0, '50'); Put(4, 0, '21');
  for ci := 0 to 4 do begin Put(ci, 1, IntToStr(10 * (ci + 1))); Put(ci, 2, IntToStr(10 * (ci + 1))); Put(ci, 3, IntToStr(10 * (ci + 1))); end;
  with MainForm.Workbook[MainForm.CurrentSheet].Layout do
  begin
    cq := NewCondRule(NormRange(1, 2, 5, 2), coScale, '', ''); AddCond(cq);
    cq := NewCondRule(NormRange(1, 3, 5, 3), coBar, '', ''); cq.Low := $638EC6; AddCond(cq);
    cq := NewCondRule(NormRange(1, 4, 5, 4), coIcons, '', ''); cq.IconSet := 0; AddCond(cq);
    cq := NewCondRule(NormRange(1, 5, 5, 5), coFormula, '=$B1>25', ''); cq.BackColor := $C6EFCE; AddCond(cq);
  end;
  for ci := 0 to 4 do Put(ci, 4, 'row ' + IntToStr(ci + 1));
  MainForm.Grid.Model.Changed;
  MainForm.Grid.Model.BeginPaint;
  cs := DefaultGridStyle; MainForm.Grid.Model.CellStyle(0, 1, cs);
  Check(cs.BackColor = $F8696B, 'colour scale: the lowest number');
  cs := DefaultGridStyle; MainForm.Grid.Model.CellStyle(4, 2, cs);
  Check(Abs(cs.BarPart - 1) < 0.001, 'data bar: the highest fills the cell');
  cs := DefaultGridStyle; MainForm.Grid.Model.CellStyle(4, 3, cs);
  Check(cs.Icon = 2, 'icons: the highest');
  cs := DefaultGridStyle; MainForm.Grid.Model.CellStyle(2, 4, cs);
  Check(cs.BackColor = $C6EFCE, 'formula rule in the grid');
  cs := DefaultGridStyle; MainForm.Grid.Model.CellStyle(1, 4, cs);
  Check(cs.BackColor = -1, 'and not where it is false');
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.visual.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    Application.ProcessMessages;
  end;
  MainForm.WriteFile(Dir + 'cf.xlsx');
  MainForm.OpenUser(Dir + 'cf.xlsx');
  Check((MainForm.Workbook[MainForm.CurrentSheet].Layout.CondCount = 5) and (MainForm.LeftOutNote = ''),
    'an Excel file of our own keeps the rules and has nothing to warn of: ' + MainForm.LeftOutNote);
  MainForm.WriteFile(Dir + 'cf.ods');
  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.cond.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmCondFormat);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { printing to PDF }
  MainForm.WriteFile(Dir + 'pr.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Item'); Put(0, 1, 'Qty'); Put(1, 0, 'Apples'); Put(1, 1, '12'); Put(2, 0, 'Pears'); Put(2, 1, '7');
  g.SelectCell(0, 0); g.SelectCell(0, 1, True);
  MainForm.Run(cmBold);
  g.SelectCell(2, 1);
  MainForm.ApplyBorders(5);
  ps := DefaultSheetPageSetup;
  Check(MainForm.PrintToPdf(Dir + 'p1.pdf', ps, False) = 1, 'a small sheet is one page');
  f := '';
  with TFileStream.Create(Dir + 'p1.pdf', fmOpenRead) do
  try
    SetLength(f, 5); Read(f[1], 5);
  finally
    Free;
  end;
  Check(f = '%PDF-', 'it is a PDF file: ' + f);
  for i := 0 to 14 do Put(i, 12, 'wide column ' + IntToStr(i));
  for i := 0 to 12 do g.Model.SetColWidth(i, 200);
  ps.ScalePct := 100;
  Check(MainForm.PrintToPdf(Dir + 'p2.pdf', ps, False) > 1, 'a wide sheet at 100% takes several pages');
  ps.ScalePct := 0;
  Check(MainForm.PrintToPdf(Dir + 'p3.pdf', ps, False) = 1, 'fitted to the width it is one page');
  ps.ScalePct := 100;
  for i := 0 to 12 do g.Model.SetColWidth(i, 90);
  MainForm.WriteFile(Dir + 'pr.ods');

  if Shot2 <> '' then
  begin
    AboutShot.FileName := Shot2 + '.print.png';
    Application.QueueAsyncCall(@AboutShot.Take, 0);
    MainForm.Run(cmPrint);
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { recent files }
  MainForm.WriteFile(Dir + 'rec1.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'first'); MainForm.WriteFile(Dir + 'rec1.ods');
  MainForm.OpenUser(Dir + 'rec1.ods');
  Check(Pos('rec1.ods', GetSetting('recent', '')) > 0, 'an opened file is remembered');
  MainForm.OpenUser(Dir + 'one.ods');
  Check(Pos('one.ods', GetSetting('recent', '')) < Pos('rec1.ods', GetSetting('recent', '')), 'newest first');
  MainForm.RecentOpen(1);
  Check(Shown(0, 0) = 'first', 'opening the second one: ' + Shown(0, 0));
  Check(Pos('rec1.ods', GetSetting('recent', '')) < Pos('one.ods', GetSetting('recent', '')), 'and it comes to the top');
  for i := 1 to 10 do MainForm.RecentAdd(Dir + 'x' + IntToStr(i) + '.ods');
  Check(Length(GetSetting('recent', '')) - Length(StringReplace(GetSetting('recent', ''), '|', '', [rfReplaceAll])) = 7, 'at most eight');
  Check(MainForm.RecentShown = 8, 'Open Recent has them: ' + IntToStr(MainForm.RecentShown));

  { zoom }
  MainForm.Run(cmZoomIn);
  Check(g.Zoom = 125, 'zoom in: ' + IntToStr(g.Zoom));
  MainForm.Run(cmZoomOut); MainForm.Run(cmZoomOut);
  Check(g.Zoom = 75, 'zoom out twice: ' + IntToStr(g.Zoom));
  MainForm.Run(cmZoom200);
  Check(g.Zoom = 200, '200%');
  Check(Pos('200%', MainForm.StatusLeft) > 0, 'shown in the status bar: ' + MainForm.StatusLeft);
  MainForm.Run(cmZoom100);
  Check(g.Zoom = 100, 'back to 100%');

  { paste special }
  MainForm.WriteFile(Dir + 'ps.ods');
  MainForm.Run(cmNew);
  Put(0, 0, '1'); Put(0, 1, '2'); Put(1, 0, '3'); Put(1, 1, '=A1+B1');
  g.SelectCell(0, 0); g.SelectCell(1, 1, True);
  MainForm.Run(cmBold);
  MainForm.Run(cmCopy);
  g.SelectCell(4, 0);
  MainForm.PasteSpecialWith(pwValues, False);
  Check((Shown(5, 1) = '3') and (MainForm.Workbook[MainForm.CurrentSheet].Find(6, 2).Raw = '3'), 'values only: the formula comes as its result: ' + MainForm.Workbook[MainForm.CurrentSheet].Find(6, 2).Raw);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleIndex(5, 1) = 0, 'and without the looks');
  g.SelectCell(8, 0);
  MainForm.PasteSpecialWith(pwAll, True);
  Check((Shown(8, 0) = '1') and (Shown(8, 1) = '3') and (Shown(9, 0) = '2'), 'transposed: ' + Shown(8, 0) + Shown(8, 1) + Shown(9, 0) + Shown(9, 1));
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleIndex(9, 1) <> 0, 'with the looks');
  g.SelectCell(12, 0);
  MainForm.PasteSpecialWith(pwFormats, False);
  Check((Shown(12, 0) = '') and (MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleIndex(13, 1) <> 0), 'looks only');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[MainForm.CurrentSheet].Layout.StyleIndex(13, 1) = 0, 'undone');

  { find and replace }
  MainForm.WriteFile(Dir + 'f.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'red apple'); Put(1, 0, 'green apple'); Put(2, 0, 'pear'); Put(3, 0, '12'); Put(4, 0, '=A1&" apple"');
  MainForm.Run(cmInsertSheet);
  Put(0, 0, 'apple tree');
  MainForm.SelectSheet(0);
  g.SelectCell(0, 0);
  MainForm.Run(cmFind);
  MainForm.FindDialog.SetFind('apple');
  MainForm.Run(cmFindNext);
  Check((g.Row = 1) and (g.Col = 0), 'find next goes to the next cell: ' + IntToStr(g.Row));
  MainForm.Run(cmFindNext);
  Check((g.Row = 4) and (g.Col = 0), 'a formula is found by its text: ' + IntToStr(g.Row));
  MainForm.Run(cmFindNext);
  Check((g.Row = 0) and (g.Col = 0), 'and it wraps round');
  MainForm.Run(cmFindPrev);
  Check(g.Row = 4, 'find previous');
  MainForm.TestReplace('apple', 'plum', False, False);
  Check(MainForm.Workbook[0].Find(1, 1).Raw = '''red apple', 'replace only replaces where the pointer is a match');
  g.SelectCell(1, 0);
  MainForm.TestReplace('apple', 'plum', False, False);
  Check(MainForm.Workbook[0].Find(2, 1).Raw = '''green plum', 'replace changes the cell: ' + MainForm.Workbook[0].Find(2, 1).Raw);
  MainForm.TestReplace('apple', 'plum', True, False);
  Check(MainForm.Workbook[0].Find(1, 1).Raw = '''red plum', 'replace all');
  Check(MainForm.Workbook[0].Find(5, 1).Raw = '=A1&" plum"', 'a formula is changed as text: ' + MainForm.Workbook[0].Find(5, 1).Raw);
  Check(MainForm.Workbook[1].Find(1, 1).Raw = '''apple tree', 'the other sheet is not touched');
  Check(Shown(4, 0) = 'red plum plum', 'and the formula follows: ' + Shown(4, 0));
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[0].Find(1, 1).Raw = '''red apple', 'one undo puts back replace all');
  MainForm.TestReplace('apple', 'plum', True, False);
    MainForm.TestReplace('tree', 'bush', True, True);
  Check(MainForm.Workbook[1].Find(1, 1).Raw = '''apple bush', 'replace all on all sheets');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[1].Find(1, 1).Raw = '''apple tree', 'undone');
  if Shot2 <> '' then
  begin
    MainForm.FindDialog.Open(True, 'apple');
    Application.ProcessMessages;
    SnapForm(MainForm.FindDialog, Shot2 + '.find.png');
    MainForm.FindDialog.Hide;
    MainForm.ActiveControl := g;
    g.SetFocus;
  end;

  { a cut to another sheet clears the source; it is undone in one step }
  MainForm.WriteFile(Dir + 'z.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'moved');
  g.SelectCell(0, 0);
  MainForm.Run(cmBold);
  MainForm.Run(cmInsertSheet);
  MainForm.SelectSheet(0);
  g.SelectCell(0, 0);
  MainForm.Run(cmCut);
  MainForm.SelectSheet(1);
  g.SelectCell(1, 1);
  MainForm.Run(cmPaste);
  Check(Shown(1, 1) = 'moved', 'pasted on the other sheet');
  Check(MainForm.Workbook[1].Layout.StyleOf(2, 2).Bold, 'with its look');
  Check((MainForm.Workbook[0].Find(1, 1) = nil) or (MainForm.Workbook[0].Find(1, 1).Raw = ''), 'the source is cleared');
  Check(not MainForm.Workbook[0].Layout.StyleOf(1, 1).Bold, 'and its look');
  MainForm.Run(cmUndo);
  Check(MainForm.Workbook[0].Find(1, 1).Raw = '''moved', 'one undo puts the source back');
  Check(MainForm.Workbook[1].Find(2, 2) = nil, 'and removes the copy');
  MainForm.Run(cmRedo);
  Check(MainForm.Workbook[1].Find(2, 2).Raw = '''moved', 'redo does both again');

  { sizes are undone }
  MainForm.SelectSheet(0);
  g.OnSizeBegin(g);
  g.Model.SetColWidth(1, 200);
  Check(MainForm.Workbook[0].Layout.ColWidthIsSet(2), 'a column was sized');
  MainForm.Run(cmUndo);
  Check(not MainForm.Workbook[0].Layout.ColWidthIsSet(2), 'undo gives the old width');

  { pointing across sheets }
  MainForm.WriteFile(Dir + 'y.ods');
  MainForm.Run(cmNew);
  Put(0, 1, '10');
  MainForm.Run(cmInsertSheet);
  Put(0, 0, '5'); Put(1, 0, '7');
  MainForm.SelectSheet(0);
  g.SelectCell(0, 2);
  g.TypeText('=B1+');
  MainForm.ClickTab(1);
  Check(MainForm.Grid.Model <> nil, 'the other sheet is shown');
  g.PointTo(0, 0, False);
  Check(MainForm.FormulaText = '=B1+Sheet2.A1', 'a cell of the other sheet is pointed at: ' + MainForm.FormulaText);
  g.PointTo(0, 0, False);
  g.PointTo(1, 0, True);
  Check(MainForm.FormulaText = '=B1+Sheet2.A1:A2', 'a block of it: ' + MainForm.FormulaText);
  MainForm.ClickTab(0);
  g.PointTo(0, 1, False);
  Check(MainForm.FormulaText = '=B1+B1', 'back on the own sheet there is no prefix: ' + MainForm.FormulaText);
  MainForm.ClickTab(1);
  g.PointTo(1, 0, False);
  MainForm.FormulaKey(VK_RETURN);
  Check(MainForm.Workbook[0].Find(1, 3).Raw = '=B1+Sheet2.A2', 'the formula is in the cell of the first sheet: ' + MainForm.Workbook[0].Find(1, 3).Raw);
  Check(MainForm.CurrentSheet = 0, 'the first sheet is shown again');
  g.SelectCell(0, 2);
  Check(Shown(0, 2) = '17', 'and calculated: ' + Shown(0, 2));
  g.SelectCell(1, 2);
  g.TypeText('5');
  MainForm.ClickTab(1);
  Check(MainForm.CurrentSheet = 1, 'a number: the tab is simply selected');
  g.CancelEdit;
  MainForm.SelectSheet(0);

  { a hidden sheet: its tab goes, it stays hidden in the file, and Unhide brings it back }
  MainForm.SelectSheet(1);
  MainForm.Run(cmHideSheet);
  Check((MainForm.CurrentSheet = 0) and (MainForm.Workbook[1].Layout.Visibility = svHidden), 'the hidden sheet is left');
  MainForm.WriteFile(Dir + 'hidden.xlsx');
  MainForm.OpenUser(Dir + 'hidden.xlsx');
  Check((MainForm.Workbook.Count = 2) and (MainForm.Workbook[1].Layout.Visibility = svHidden) and (MainForm.CurrentSheet = 0), 'and is hidden after opening again');
  MainForm.DeleteSheetAt(0, False);
  Check(MainForm.Workbook.Count = 2, 'the only sheet that shows is not deleted');
  MainForm.ShowSheet(1);
  Check((MainForm.CurrentSheet = 1) and (MainForm.Workbook[1].Layout.Visibility = svShown), 'going to it shows it');

  { the strip above the formatting row follows the menu and the mode }
  MainForm.WriteFile(Dir + 'x.ods');      { not modified: a new document asks nothing }
  MainForm.Run(cmNew);
  Check(MainForm.ContextGroup = 1, 'starts with the Edit tools: ' + IntToStr(MainForm.ContextGroup));
  MainForm.ShowMenuGroup(4);
  Check(MainForm.ContextGroup = 4, 'a menu shows its tools');
  g.SelectCell(0, 0);
  g.TypeText('=');
  Check(MainForm.ContextGroup = 6, 'typing a formula shows the functions');
  g.CancelEdit;
  Check(MainForm.ContextGroup = 4, 'and leaving it brings the menu tools back');
  { split panes: each half scrolls on its own, the divider drags and goes, and files keep it }
  MainForm.WriteFile(Dir + 'x.ods');
  MainForm.Run(cmNew);
  for i := 0 to 99 do Put(i, 0, IntToStr(i + 1));
  g.SelectCell(0, 0);
  g.SelectCell(5, 2);
  MainForm.Run(cmSplit);
  Check((MainForm.Workbook[0].Layout.SplitRows = 5) and (MainForm.Workbook[0].Layout.SplitCols = 2), 'split above and left of the cell');
  Check((g.View.PaneV = 1) and (g.View.PaneH = 1) and (g.View.TopRow = 5) and (g.View.OtherTop = 0), 'the cell is in the lower right pane');
  g.SelectCell(60, 2);
  Check((g.View.TopRow > 30) and (g.View.OtherTop = 0), 'the lower pane scrolls, the upper stays: ' + IntToStr(g.View.TopRow));
  Check(g.CellRect(60, 2, rc), 'the cell is in view');
  if Shot2 <> '' then Snap(Shot2 + '.split.png');
  MainForm.WriteFile(Dir + 'split.xlsx');
  MainForm.OpenUser(Dir + 'split.xlsx');
  Check((MainForm.Workbook[0].Layout.SplitRows = 5) and (MainForm.Workbook[0].Layout.SplitCols = 2), 'kept in .xlsx');
  Check(g.View.OtherTop = 5, 'the second pane carries on from the first');
  MainForm.WriteFile(Dir + 'split.ods');
  MainForm.OpenUser(Dir + 'split.ods');
  Check((MainForm.Workbook[0].Layout.SplitRows = 5) and (MainForm.Workbook[0].Layout.SplitCols = 2), 'kept in .ods');
  g.SelectCell(8, 3);
  MainForm.Run(cmFreeze);
  Check((MainForm.Workbook[0].Layout.SplitRows = 0) and (MainForm.Workbook[0].Layout.FreezeRows = 8), 'freezing takes the split away');
  MainForm.Run(cmSplit);
  Check((MainForm.Workbook[0].Layout.FreezeRows = 0) and (MainForm.Workbook[0].Layout.SplitRows > 0), 'and splitting unfreezes');
  MainForm.Run(cmSplit);
  Check((MainForm.Workbook[0].Layout.SplitRows = 0) and (MainForm.Workbook[0].Layout.SplitCols = 0), 'the command again removes it');

  { a bigger picture to look at }
  MainForm.WriteFile(Dir + 'x.ods');
  MainForm.Run(cmNew);
  Put(0, 0, 'Item'); Put(0, 1, 'Qty'); Put(0, 2, 'Price'); Put(0, 3, 'Total');
  g.SelectCell(0, 0); g.SelectCell(0, 3, True);
  MainForm.Run(cmBold);
  Put(1, 0, 'Apples'); Put(1, 1, '12'); Put(1, 2, '0.5'); Put(1, 3, '=B2*C2');
  Put(2, 0, 'Pears'); Put(2, 1, '7'); Put(2, 2, '0.8'); Put(2, 3, '=B3*C3');
  Put(3, 0, 'Plums'); Put(3, 1, '30'); Put(3, 2, '0.25'); Put(3, 3, '=B4*C4');
  Put(4, 0, 'Total'); Put(4, 3, '=SUM(D2:D4)');
  g.SelectCell(1, 2); g.SelectCell(4, 3, True);
  MainForm.Run(cmFmtNumber);
  g.SelectCell(4, 0); g.SelectCell(4, 3, True);
  MainForm.Run(cmBold);
  g.SelectCell(1, 3);
  g.SelectCell(3, 3, True);
end;

begin
  if (ParamCount >= 1) and (ParamStr(1) = '--version') then
  begin
    WriteLn('mkcalc ', VERSION);
    Halt(0);
  end;
  Shot := '';
  Shot2 := '';
  RequireDerivedFormResource := False;
  FormulaDialect := fdOpen;
  MaxCol := HardMaxCol;
  MaxRow := HardMaxRow;
  { the self-test keeps its settings (folder, zoom, recent files) away from the user's }
  if (ParamCount >= 1) and (ParamStr(1) = '--selftest') then
    SettingsDir := GetTempDir(False) + 'mkcalc-test-config';
  Application.Title := 'mkcalc';
  Application.Initialize;
  Application.CreateForm(TMainForm, MainForm);
  if (ParamCount >= 1) and (ParamStr(1) = '--selftest') then
  begin
    if (ParamCount >= 3) and (ParamStr(2) = '--shot') then Shot := ParamStr(3);
    if (ParamCount >= 5) and (ParamStr(4) = '--shot2') then Shot2 := ParamStr(5);
    MainForm.Show;
    Application.ProcessMessages;
    SelfTest;
    ChartChecks;
    ChartKinds;
    MacroChecks;
    OtherSheetChecks;
    PageChecks;
    BookChecks;
    ArrayChecks;
    RecoveryChecks;
    PageSetupChecks;
    TableChecks;
    ControlChecks;
    SlicerChecks;
    CarryChecks;
    ChooseChecks;
    CutChecks;
    MenuChecks;
    DragChecks;
    SmallChecks;
    DataToolChecks;
    KeyChecks;
    CompleteChecks;
    if Shot <> '' then Snap(Shot);
    WriteLn(Total - Fails, '/', Total, ' checks passed');
    MainForm.Free;
    if Fails > 0 then Halt(1);
    Exit;
  end;
  Application.Run;
end.

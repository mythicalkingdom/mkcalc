unit uChartDlg;
{$mode objfpc}{$H+}
{ The chart window: the kind, the cells, the titles and the legend, with the chart shown as it will be. }

interface

uses
  Classes, SysUtils, Types, Forms, Controls, StdCtrls, ExtCtrls, Graphics, LCLType, BGRABitmap, BGRABitmapTypes, BGRAVirtualScreen,
  uTheme, uFlat, uSheet, uWorkbook, uStyles, uChart, uChartPaint;

{ d is the chart to start from; True when OK was pressed, d is then the answer.  host is the sheet the chart is on.
  block, inRows, firstRow, firstCol: the data of a new chart (dataSheet nil: d keeps its series until the data is changed) }
function ChartDialog(Owner: TComponent; book: TWorkbook; host: TSheet; var d: TChartDef; isNew: Boolean): Boolean;

{ 'A1:C5' or 'Sheet2.A1:C5' (also with ! and quotes) as a block of a sheet; host is used when no sheet is named }
function ParseChartRange(book: TWorkbook; host: TSheet; s: string; out sh: TSheet; out g: TRange): Boolean;
function ChartRangeText(book: TWorkbook; host: TSheet; sheetId: Integer; const g: TRange): string;

implementation

uses Math, Dialogs, uValidate, uLimits, uFormula, uCsv;

type
  TChartForm = class(TForm)
  public
    Book: TWorkbook;
    Host: TSheet;
    Def: TChartDef;
    Regular: Boolean;              { the series are a block the window can describe }
    Filling: Boolean;
    Kind, SeriesIn, Legend: TFlatCombo;
    ERange, ETitle, EX, EY, EY2: TEdit;
    FirstRow, FirstCol, Stacked, Percent, Depth, Labels, Volume: TCheckBox;
    Equation: TCheckBox;
    LX, LY, Msg, LSeries, LColour, LTrend: TLabel;
    Series, Trend: TFlatCombo;
    Right: TCheckBox;
    Swatch: TBGRAVirtualScreen;
    Palette: TFlatPalette;
    Preview: TBGRAVirtualScreen;
    procedure Draw(Sender: TObject; B: TBGRABitmap);
    procedure DataChanged(Sender: TObject);
    procedure RangeChanged(Sender: TObject);
    procedure LookChanged(Sender: TObject);
    procedure Check(Sender: TObject);
    function Rebuild: Boolean;
    procedure ShowOptions;
    function Chosen: Integer;
    procedure FillSeries;
    procedure ShowSeries;
    procedure SeriesPicked(Sender: TObject);
    procedure SeriesChanged(Sender: TObject);
    procedure DrawSwatch(Sender: TObject; B: TBGRABitmap);
    procedure SwatchClick(Sender: TObject);
    procedure ColourPicked(Sender: TObject);
  end;

function ParseChartRange(book: TWorkbook; host: TSheet; s: string; out sh: TSheet; out g: TRange): Boolean;
var
  i, p: Integer;
  name: string;
begin
  Result := False;
  sh := host;
  s := Trim(s);
  p := 0;
  for i := Length(s) downto 1 do
    if s[i] = '!' then begin p := i; break; end;
  if p = 0 then
  begin
    { a dot names a sheet too, but two dots are a range }
    p := Pos('.', s);
    if (p > 0) and ((p = Length(s)) or (s[p + 1] = '.') or (s[p - 1] = '.')) then p := 0;
  end;
  if p > 0 then
  begin
    name := Copy(s, 1, p - 1);
    Delete(s, 1, p);
    if (Length(name) > 1) and (name[1] = '$') then Delete(name, 1, 1);
    if (Length(name) > 1) and (name[1] = '''') and (name[Length(name)] = '''') then
      name := StringReplace(Copy(name, 2, Length(name) - 2), '''''', '''', [rfReplaceAll]);
    sh := book.Find(name);
    if sh = nil then exit;
  end;
  Result := ParseRangeText(sh, StringReplace(s, ':', '..', []), g);
end;

function ChartRangeText(book: TWorkbook; host: TSheet; sheetId: Integer; const g: TRange): string;
var
  sh: TSheet;
  name: string;
begin
  Result := ColName(g.C1) + IntToStr(g.R1) + ':' + ColName(g.C2) + IntToStr(g.R2);
  if sheetId = host.SheetId then exit;
  sh := book.ById(sheetId);
  if sh = nil then exit;
  name := book.Names[book.IndexOf(sh)];
  if (Pos(' ', name) > 0) or (Pos('.', name) > 0) or (Pos('''', name) > 0) then
    name := '''' + StringReplace(name, '''', '''''', [rfReplaceAll]) + '''';
  Result := name + '.' + Result;
end;

{ ---- the options of one series: its colour, its trend line and its axis ---- }

function TChartForm.Chosen: Integer;
begin
  Result := Series.ItemIndex;
  if (Result < 0) or (Result > High(Def.Series)) then Result := -1;
end;

procedure TChartForm.FillSeries;
var
  data: TChartData;
  i, keep: Integer;
begin
  keep := Max(0, Series.ItemIndex);
  data := ReadChartData(Book, Host, Def);
  Series.Items.Clear;
  for i := 0 to High(data.Series) do Series.Items.Add(data.Series[i].Name);
  Series.ItemIndex := Min(keep, Series.Items.Count - 1);
  Series.Invalidate;
  ShowSeries;
end;

procedure TChartForm.ShowSeries;
var
  i: Integer;
  any: Boolean;
  was: Boolean;
begin
  i := Chosen;
  { slices are coloured one by one, and a stock chart has colours of its own }
  any := (i >= 0) and not (Def.Kind in [ckPie, ckDoughnut, ckStock]);
  LSeries.Visible := any;
  Series.Visible := any;
  LColour.Visible := any;
  Swatch.Visible := any;
  LTrend.Visible := any and ChartHasTrend(Def);
  Trend.Visible := LTrend.Visible;
  Right.Visible := any and ChartHasSecondary(Def) and (Length(Def.Series) > 1);
  Equation.Visible := Trend.Visible and (Def.Series[Max(0, i)].Trend in [trLinear, trExponential, trLogarithmic, trPower]);
  EY2.Visible := Right.Visible;
  if not any then
  begin
    Equation.Visible := False;
    EY2.Visible := False;
    exit;
  end;
  was := Filling;
  Filling := True;
  Trend.ItemIndex := Ord(Def.Series[i].Trend);
  Trend.Invalidate;
  Right.Checked := Def.Series[i].Secondary;
  Equation.Checked := Def.Series[i].Equation;
  Filling := was;
  Swatch.DiscardBitmap;
end;

procedure TChartForm.SeriesPicked(Sender: TObject);
begin
  ShowSeries;
end;

procedure TChartForm.SeriesChanged(Sender: TObject);
var
  i: Integer;
begin
  i := Chosen;
  if Filling or (i < 0) then exit;
  Def.Series[i].Trend := TChartTrend(Max(0, Trend.ItemIndex));
  Def.Series[i].Secondary := Right.Checked;
  Def.Series[i].Equation := Equation.Checked;
  Equation.Visible := Trend.Visible and (Def.Series[i].Trend in [trLinear, trExponential, trLogarithmic, trPower]);
  Preview.DiscardBitmap;
end;

procedure TChartForm.DrawSwatch(Sender: TObject; B: TBGRABitmap);
var
  i, c: Integer;
begin
  B.Fill(Pix(Theme.Bg));
  i := Chosen;
  if i < 0 then exit;
  c := Def.Series[i].Color;
  if c < 0 then c := ChartColor(i);
  B.FillRoundRectAntialias(1, 1, B.Width - 2, B.Height - 2, S_(5), S_(5), BGRA((c shr 16) and $FF, (c shr 8) and $FF, c and $FF));
  B.RoundRectAntialias(1, 1, B.Width - 2, B.Height - 2, S_(5), S_(5), Pix(Theme.Line), 1);
end;

procedure TChartForm.SwatchClick(Sender: TObject);
begin
  if Chosen >= 0 then Palette.Popup(Self, Swatch.ClientToScreen(Point(0, Swatch.Height)), 'Automatic');
end;

procedure TChartForm.ColourPicked(Sender: TObject);
var
  i, c: Integer;
  dlg: TColorDialog;
begin
  i := Chosen;
  if i < 0 then exit;
  case Palette.Kind of
    pkNone: c := -1;
    pkColor, pkTheme: c := Palette.Color and $FFFFFF;
    pkMore:
      begin
        dlg := TColorDialog.Create(Self);
        try
          if not dlg.Execute then exit;
          c := ColorToRGB(dlg.Color);
          c := ((c and $FF) shl 16) or (c and $FF00) or ((c shr 16) and $FF);
        finally
          dlg.Free;
        end;
      end;
  else
    exit;
  end;
  Def.Series[i].Color := c;
  Swatch.DiscardBitmap;
  Preview.DiscardBitmap;
end;

procedure TChartForm.Draw(Sender: TObject; B: TBGRABitmap);
var
  w, h: Integer;
  scale: Double;
begin
  B.Fill(Pix(Theme.Panel));
  { the chart at its own shape, made to fit }
  w := Max(1, Round(ChartPx(Def.W)));
  h := Max(1, Round(ChartPx(Def.H)));
  scale := Min((B.Width - 8) / w, (B.Height - 8) / h);
  if scale <= 0 then exit;
  scale := Min(scale, S_(100) / 100);
  w := Round(w * scale);
  h := Round(h * scale);
  PaintChart(B, Rect((B.Width - w) div 2, (B.Height - h) div 2, (B.Width + w) div 2, (B.Height + h) div 2), scale, Book, Host, Def);
end;

{ the series from the cells and the choices; False with Msg filled in when the cells can not be read }
function TChartForm.Rebuild: Boolean;
var
  sh: TSheet;
  g: TRange;
  old: TChartSeriesArray;
  i: Integer;
begin
  Result := False;
  if not ParseChartRange(Book, Host, ERange.Text, sh, g) then
  begin
    Msg.Caption := 'The cells must be written like A1:C5 or Sheet2.A1:C5';
    exit;
  end;
  if (Int64(g.R2 - g.R1 + 1) > MaxChartPoints + 1) and (Int64(g.C2 - g.C1 + 1) > MaxChartPoints + 1) then
  begin
    Msg.Caption := 'That is more data than a chart shows';
    exit;
  end;
  old := Def.Series;
  ChartFromBlock(sh, g, SeriesIn.ItemIndex = 1, FirstRow.Checked, FirstCol.Checked, Def);
  { chosen colours stay with their series }
  for i := 0 to Min(High(old), High(Def.Series)) do
  begin
    Def.Series[i].Color := old[i].Color;
    Def.Series[i].Trend := old[i].Trend;
    Def.Series[i].Secondary := old[i].Secondary;
    Def.Series[i].Equation := old[i].Equation;
  end;
  Regular := True;
  Msg.Caption := '';
  Result := True;
end;

procedure TChartForm.ShowOptions;
var
  round_: Boolean;
begin
  round_ := Def.Kind in [ckPie, ckDoughnut, ckRadar];       { no axes to put a title by }
  Stacked.Enabled := Def.Kind in [ckColumn, ckBar, ckArea, ckColumnLine];
  Percent.Enabled := ChartHasPercent(Def.Kind) and Stacked.Checked;
  Depth.Enabled := ChartHasDepth(Def.Kind);
  Volume.Visible := Def.Kind = ckStock;
  EX.Enabled := not round_;
  EY.Enabled := not round_;
  if Def.Kind = ckBar then
  begin
    LX.Caption := 'Side axis title';
    LY.Caption := 'Bottom axis title';
  end
  else
  begin
    LX.Caption := 'Bottom axis title';
    LY.Caption := 'Side axis title';
  end;
  { what the cells have to hold, for the kinds that are particular }
  case Def.Kind of
    ckPie: if Length(Def.Series) > 1 then Msg.Caption := 'A pie shows the first series only';
    ckBubble: Msg.Caption := 'Cells: x, then y and size for each series';
    ckStock:
      if Def.Volume then Msg.Caption := 'Cells: date, volume, then high, low, close (or open, high, low, close)'
      else Msg.Caption := 'Cells: date, then high, low, close (or open, high, low, close)';
    ckColumnLine: Msg.Caption := 'The last series is drawn as the line';
    ckRadar: if (Length(Def.Series) > 0) and (Def.Series[0].Values.R2 - Def.Series[0].Values.R1 + Def.Series[0].Values.C2 -
      Def.Series[0].Values.C1 < 2) then Msg.Caption := 'A radar chart needs three points or more';
  end;
end;

{ the kind, or how the cells are read }
procedure TChartForm.DataChanged(Sender: TObject);
var
  k: TChartKind;

  { how a kind reads its cells: categories and series, x and y, or x, y and size }
  function Reading(kind: TChartKind): Integer;
  begin
    case kind of
      ckScatter: Result := 1;
      ckBubble: Result := 2;
    else Result := 0;
    end;
  end;
begin
  if Filling then exit;
  k := TChartKind(Max(0, Kind.ItemIndex));
  { a scatter and a bubble chart read their cells differently (x values, not categories) }
  if (Sender = Kind) and (Reading(k) = Reading(Def.Kind)) then
  begin
    Def.Kind := k;
    Msg.Caption := '';
  end
  else
  begin
    Def.Kind := k;
    if (Sender <> Kind) or Regular then Rebuild;
  end;
  { five columns of numbers can only be volume and four prices }
  if (Sender = Kind) and (k = ckStock) and (Length(Def.Series) = 5) then Volume.Checked := True;
  ShowOptions;
  FillSeries;
  Preview.DiscardBitmap;
end;

procedure TChartForm.RangeChanged(Sender: TObject);
var
  sh: TSheet;
  g: TRange;
  inRows, fr, fc: Boolean;
begin
  if Filling or not ParseChartRange(Book, Host, ERange.Text, sh, g) then exit;
  GuessChartBlock(sh, g, inRows, fr, fc);
  Filling := True;
  SeriesIn.ItemIndex := Ord(inRows);
  FirstRow.Checked := fr;
  FirstCol.Checked := fc;
  Filling := False;
  Rebuild;
  ShowOptions;
  FillSeries;
  Preview.DiscardBitmap;
end;

procedure TChartForm.LookChanged(Sender: TObject);
begin
  if Filling then exit;
  Def.Title := Trim(ETitle.Text);
  Def.XTitle := Trim(EX.Text);
  Def.YTitle := Trim(EY.Text);
  Def.Y2Title := Trim(EY2.Text);
  Def.Legend := TChartLegend(Max(0, Legend.ItemIndex));
  Def.Stacked := Stacked.Checked;
  Def.Percent := Percent.Checked and Stacked.Checked;
  Def.Depth := Depth.Checked;
  Def.Volume := Volume.Checked;
  Def.Labels := Labels.Checked;
  Msg.Caption := '';
  ShowOptions;
  ShowSeries;
  Preview.DiscardBitmap;
end;

procedure TChartForm.Check(Sender: TObject);
var
  sh: TSheet;
  g: TRange;
begin
  if Regular and not ParseChartRange(Book, Host, ERange.Text, sh, g) then
  begin
    Msg.Caption := 'The cells must be written like A1:C5 or Sheet2.A1:C5';
    exit;
  end;
  if Length(Def.Series) = 0 then begin Msg.Caption := 'There is nothing to show in those cells'; exit; end;
  ModalResult := mrOk;
end;

function ChartDialog(Owner: TComponent; book: TWorkbook; host: TSheet; var d: TChartDef; isNew: Boolean): Boolean;
var
  f: TChartForm;
  k: TChartKind;
  id: Integer;
  g: TRange;
  inRows, fr, fc: Boolean;
  lbl: TLabel;

  function Combo(x, y, w: Integer; on_: TNotifyEvent): TFlatCombo;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(x, y, w, S_(32));
    Result.OnSelect := on_;
  end;

  function Box(const cap: string; x, y, w: Integer; on_: TNotifyEvent): TCheckBox;
  begin
    Result := TCheckBox.Create(f);
    Result.Parent := f;
    Result.Caption := cap;
    Result.Font.Height := -S_(15);
    Result.SetBounds(x, y, w, S_(24));
    Result.OnChange := on_;
  end;

begin
  Result := False;
  f := TChartForm.CreateNew(Owner);
  try
    f.Book := book;
    f.Host := host;
    f.Def := CopyChart(d);
    f.Filling := True;
    f.Scaled := False;
    if isNew then f.Caption := 'Insert Chart' else f.Caption := 'Chart';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(880);
    f.ClientHeight := S_(610);
    ThemeDialog(f);

    FlatLabel(f, 'Chart type', S_(20), S_(22));
    f.Kind := Combo(S_(150), S_(16), S_(200), @f.DataChanged);
    for k := Low(TChartKind) to High(TChartKind) do f.Kind.Items.Add(ChartKindNames[k]);
    f.Kind.ItemIndex := Ord(d.Kind);
    FlatLabel(f, 'Data cells', S_(20), S_(68));
    f.ERange := FlatField(f, S_(150), S_(62), S_(200));
    FlatLabel(f, 'Series are in', S_(20), S_(114));
    f.SeriesIn := Combo(S_(150), S_(108), S_(200), @f.DataChanged);
    f.SeriesIn.Items.Add('Columns');
    f.SeriesIn.Items.Add('Rows');
    f.FirstRow := Box('First row holds names or labels', S_(150), S_(148), S_(260), @f.DataChanged);
    f.FirstCol := Box('First column holds names or labels', S_(150), S_(174), S_(260), @f.DataChanged);

    FlatLabel(f, 'Title', S_(20), S_(220));
    f.ETitle := FlatField(f, S_(150), S_(214), S_(200));
    f.LX := FlatLabel(f, 'Bottom axis title', S_(20), S_(266));
    f.EX := FlatField(f, S_(150), S_(260), S_(200));
    f.LY := FlatLabel(f, 'Side axis title', S_(20), S_(312));
    f.EY := FlatField(f, S_(150), S_(306), S_(200));
    FlatLabel(f, 'Legend', S_(20), S_(358));
    f.Legend := Combo(S_(150), S_(352), S_(200), @f.LookChanged);
    f.Legend.Items.Add('None');
    f.Legend.Items.Add('Right');
    f.Legend.Items.Add('Bottom');
    f.Legend.Items.Add('Top');
    f.Legend.ItemIndex := Ord(d.Legend);
    f.Stacked := Box('Stacked', S_(150), S_(394), S_(200), @f.LookChanged);
    f.Percent := Box('As percentages', S_(150), S_(420), S_(200), @f.LookChanged);
    f.Depth := Box('3D look', S_(150), S_(446), S_(200), @f.LookChanged);
    f.Labels := Box('Show the values', S_(150), S_(472), S_(200), @f.LookChanged);
    f.Volume := Box('The first series is the volume', S_(150), S_(498), S_(260), @f.LookChanged);

    f.ETitle.Text := d.Title;
    f.EX.Text := d.XTitle;
    f.EY.Text := d.YTitle;
    f.Stacked.Checked := d.Stacked;
    f.Labels.Checked := d.Labels;
    f.Percent.Checked := d.Percent;
    f.Depth.Checked := d.Depth;
    f.Volume.Checked := d.Volume;

    f.Regular := ChartToBlock(d, id, g, inRows, fr, fc);
    if f.Regular then
    begin
      f.ERange.Text := ChartRangeText(book, host, id, g);
      f.SeriesIn.ItemIndex := Ord(inRows);
      f.FirstRow.Checked := fr;
      f.FirstCol.Checked := fc;
    end
    else f.SeriesIn.ItemIndex := 0;

    f.Preview := TBGRAVirtualScreen.Create(f);
    f.Preview.Parent := f;
    f.Preview.SetBounds(S_(430), S_(16), S_(430), S_(430));
    f.Preview.OnRedraw := @f.Draw;
    f.LSeries := FlatLabel(f, 'Series', S_(430), S_(464));
    f.Series := Combo(S_(530), S_(458), S_(200), @f.SeriesPicked);
    f.LColour := FlatLabel(f, 'Colour', S_(750), S_(464));
    f.Swatch := TBGRAVirtualScreen.Create(f);
    f.Swatch.Parent := f;
    f.Swatch.SetBounds(S_(814), S_(460), S_(46), S_(28));
    f.Swatch.OnRedraw := @f.DrawSwatch;
    f.Swatch.OnClick := @f.SwatchClick;
    f.Swatch.Cursor := crHandPoint;
    f.LTrend := FlatLabel(f, 'Trend line', S_(430), S_(506));
    f.Trend := Combo(S_(530), S_(500), S_(200), @f.SeriesChanged);
    f.Trend.Items.Add('None');
    f.Trend.Items.Add('Linear');
    f.Trend.Items.Add('Exponential');
    f.Trend.Items.Add('Logarithmic');
    f.Trend.Items.Add('Power');
    f.Trend.Items.Add('Moving average');
    f.Right := Box('Right-hand axis', S_(530), S_(540), S_(150), @f.SeriesChanged);
    f.Equation := Box('Equation', S_(750), S_(505), S_(110), @f.SeriesChanged);
    f.EY2 := FlatField(f, S_(690), S_(531), S_(170));
    f.EY2.TextHint := 'Its title';
    f.EY2.Text := d.Y2Title;
    f.EY2.OnChange := @f.LookChanged;
    f.Palette := TFlatPalette.Create(f);
    f.Palette.OnPick := @f.ColourPicked;
    f.Msg := FlatLabel(f, '', S_(20), S_(578));
    FlatButton(f, 'OK', S_(670), S_(565), S_(90), True).OnClick := @f.Check;
    FlatButton(f, 'Cancel', S_(770), S_(565), S_(90), False, mrCancel);
    f.ERange.OnChange := @f.RangeChanged;
    f.ETitle.OnChange := @f.LookChanged;
    f.EX.OnChange := @f.LookChanged;
    f.EY.OnChange := @f.LookChanged;
    f.Filling := False;
    f.ShowOptions;
    f.FillSeries;
    if not f.Regular and not isNew then f.Msg.Caption := 'This chart''s series are not one block; they stay unless you give new cells';
    f.ActiveControl := f.ETitle;
    if f.ShowModal = mrOk then
    begin
      f.LookChanged(nil);
      d := f.Def;
      Result := True;
    end;
    CloseFlatPopups;
  finally
    f.Free;
  end;
end;

end.

unit uSheetPdf;
{$mode objfpc}{$H+}
{$modeswitch nestedprocvars}
{ A sheet (or a block of it) on paper: pages made with fcl-pdf from any grid model, so the same code serves a spreadsheet or a
  database table.  The sizes are the ones on screen, scaled; cells keep their fonts, colours, borders and alignment.  Pages
  go down first and then across; a header and a footer can carry the page number.  On Linux a PDF is handed to CUPS (lp). }

interface

uses
  Classes, SysUtils, uGrid, BGRABitmap;

type
  TSheetPageSetup = record
    Paper: Integer;            { 0 A4, 1 Letter, 2 Legal, 3 A3 }
    Landscape: Boolean;
    { to the cells, and from the edge to the header and footer, in mm }
    LeftMm, RightMm, TopMm, BottomMm, HeadMm, FootMm: Double;
    ScalePct: Integer;         { 10..400; 0 = as large as fits FitWide by FitTall pages }
    FitWide, FitTall: Integer; { 0: as many as it takes }
    Gridlines, CentreH, CentreV: Boolean;
    RowBreaks, ColBreaks: array of Integer;   { a page starts with these (from 0) }
    Header, Footer: string;    { Excel's codes: &L &C &R parts, &P page, &N pages, &D date, &T time, &F file, &A sheet }
    SheetName: string;
    { of the sheet rather than of the paper: blocks printed in place of the whole (each starts a page), and the rows and
      columns repeated on the pages after them (-1 none); zero-based like Rng }
    Areas: array of TRect;
    RepeatTop, RepeatBottom, RepeatLeft, RepeatRight: Integer;
  end;

const
  PaperNames: array[0..3] of string = ('A4', 'Letter', 'Legal', 'A3');

function DefaultSheetPageSetup: TSheetPageSetup;

{ the pages of Rng (zero-based rows and columns, Right and Bottom included) written to FileName; returns the number of pages;
  raises an exception when it can not be done }
function ExportSheetPdf(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title, FileName: string): Integer;

{ how many pages it comes to }
function SheetPageCount(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup): Integer;

{ the size of the paper in points, as it is turned }
procedure SheetPaperSize(const Ps: TSheetPageSetup; out W, H: Integer);

{ page Index (from 0) as it will print, drawn over the whole of B, which has the shape of the paper }
procedure PaintSheetPage(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title: string; Index: Integer; B: TBGRABitmap);

function ListPrinters(Names: TStrings; out Default: Integer): Boolean;
{ prints a PDF file with CUPS; False with Err filled in when it could not be done }
function PrintPdfFile(const FileName, Printer, Title: string; Copies: Integer; out Err: string): Boolean;

implementation

uses
uPageSetup,   Math, Process, Graphics, fppdf, fpttf, BGRABitmapTypes, uStyles, uChart, uChartPaint, uSheetModel;

function DefaultSheetPageSetup: TSheetPageSetup;
begin
  Result.Paper := 0;
  Result.Landscape := False;
  Result.LeftMm := 15; Result.RightMm := 15; Result.TopMm := 15; Result.BottomMm := 15;
  Result.HeadMm := 7; Result.FootMm := 7;
  Result.ScalePct := 100;
  Result.FitWide := 1; Result.FitTall := 0;
  Result.Gridlines := True;
  Result.CentreH := False;
  Result.CentreV := False;
  Result.SheetName := '';
  Result.Header := '';
  Result.Footer := 'Page &P of &N';
  Result.Areas := nil;
  Result.RepeatTop := -1;
  Result.RepeatBottom := -1;
  Result.RepeatLeft := -1;
  Result.RepeatRight := -1;
end;

type
  TLineList = array of Integer;

  TPageInfo = record
    C1, C2, R1, R2: Integer;     { what the page holds }
    Rows, Cols: TLineList;           { the lines drawn: the repeated ones, then R1..R2 and C1..C2 }
  end;

  TXY = record X, Y: Double; end;

  { what a page is drawn with: points from the top left corner of the paper, colours as $RRGGBB }
  TSheetOut = class
    procedure FillRect(x, y, w, h: Double; color: Integer); virtual; abstract;
    procedure Line(x1, y1, x2, y2, width: Double; color: Integer); virtual; abstract;
    procedure Stroke(const pts: array of TXY; closed: Boolean; width: Double; color: Integer); virtual; abstract;
    procedure Poly(const pts: array of TXY; color: Integer); virtual; abstract;
    { from the left end of the base line; upright: reading upwards }
    procedure Text(x, y: Double; const s: string; it: TFPFontCacheItem; size, color: Integer; under, strike, upright: Boolean); virtual; abstract;
    procedure ClipBegin(x, y, w, h: Double); virtual; abstract;
    procedure ClipEnd; virtual; abstract;
  end;

  TPdfOut = class(TSheetOut)
    Pdf: TPDFDocument;
    Page: TPDFPage;
    procedure FillRect(x, y, w, h: Double; color: Integer); override;
    procedure Line(x1, y1, x2, y2, width: Double; color: Integer); override;
    procedure Stroke(const pts: array of TXY; closed: Boolean; width: Double; color: Integer); override;
    procedure Poly(const pts: array of TXY; color: Integer); override;
    procedure Text(x, y: Double; const s: string; it: TFPFontCacheItem; size, color: Integer; under, strike, upright: Boolean); override;
    procedure ClipBegin(x, y, w, h: Double); override;
    procedure ClipEnd; override;
  private
    procedure Raw(const s: string);
    function At(x, y: Double): string;
    function Path(const pts: array of TXY): string;
  end;

  TScreenOut = class(TSheetOut)
    B: TBGRABitmap;
    K: Double;                   { pixels for a point }
    procedure FillRect(x, y, w, h: Double; color: Integer); override;
    procedure Line(x1, y1, x2, y2, width: Double; color: Integer); override;
    procedure Stroke(const pts: array of TXY; closed: Boolean; width: Double; color: Integer); override;
    procedure Poly(const pts: array of TXY; color: Integer); override;
    procedure Text(x, y: Double; const s: string; it: TFPFontCacheItem; size, color: Integer; under, strike, upright: Boolean); override;
    procedure ClipBegin(x, y, w, h: Double); override;
    procedure ClipEnd; override;
  end;

  TSheetPrinter = class
  private
    FM: TGridModel;
    FRng: TRect;
    FPs: TSheetPageSetup;
    FScale: Double;              { 96 dpi pixels -> points on paper }
    FPageW, FPageH: Double;
    FLeft, FTop, FAvailW, FAvailH: Double;    { where the cells go, in points }
    FPages: array of TPageInfo;
    FOut: TSheetOut;
    FFontIdx: array[0..3] of Integer;
    function ColPt(c: Integer): Double;
    function RowPt(r: Integer): Double;
    function Font(const name: string; bold, italic: Boolean): TFPFontCacheItem;
    function Measure(const s: string; size: Integer; bold: Boolean): Double;
    procedure DrawChart(const d: TChartDef; x, y: Double);
    procedure DrawCharts(const pg: TPageInfo; x0, y0, w, h: Double);
    procedure Paginate;
    procedure DrawPage(const pg: TPageInfo; no: Integer; const title: string);
    procedure DrawCell(const pg: TPageInfo; r, c: Integer; x, y: Double; pass: Integer);
    procedure Edge(kind: Integer; col: Integer; x1, y1, x2, y2: Double);
    function Expand(const s, title: string; no: Integer): string;
    function Fit(it: TFPFontCacheItem; const s: string; size: Integer; w: Double): string;
  public
    constructor Create(AM: TGridModel; const ARng: TRect; const APs: TSheetPageSetup);
    destructor Destroy; override;
    function Count: Integer;
    procedure Paint(index: Integer; const title: string; B: TBGRABitmap);
    procedure Save(const title, fileName: string);
  end;

var
  CacheReady: Boolean = False;
  Dots: TFormatSettings;          { numbers as a PDF writes them }

const
  PaperPt: array[0..3, 0..1] of Integer = ((595, 842), (612, 792), (612, 1008), (842, 1191));
  Fallbacks: array[0..5] of string = ('DejaVu Sans', 'Liberation Sans', 'Noto Sans', 'Arial', 'Helvetica', 'FreeSans');

procedure EnsureFontCache;
begin
  if CacheReady then Exit;
  gTTFontCache.DPI := 96;                 { widths come out in pixels of 96 dpi }
  gTTFontCache.ReadStandardFonts;
  gTTFontCache.BuildFontCache;
  CacheReady := True;
end;

function XY(x, y: Double): TXY;
begin
  Result.X := x;
  Result.Y := y;
end;

{ ---- to a PDF ---- }

procedure TPdfOut.Raw(const s: string);
begin
  Page.AddObject(TPDFFreeFormString.Create(Pdf, s + #13#10));
end;

{ a place on the page as the file writes it }
function TPdfOut.At(x, y: Double): string;
var
  p: TPDFCoord;
begin
  p := Page.Matrix.Transform(x, y);
  Result := FormatFloat('0.###', p.X, Dots) + ' ' + FormatFloat('0.###', p.Y, Dots);
end;

function TPdfOut.Path(const pts: array of TXY): string;
var
  i: Integer;
begin
  Result := At(pts[0].X, pts[0].Y) + ' m';
  for i := 1 to High(pts) do Result := Result + ' ' + At(pts[i].X, pts[i].Y) + ' l';
end;

procedure TPdfOut.FillRect(x, y, w, h: Double; color: Integer);
begin
  Page.SetColor(color, False);
  Page.DrawRect(x, y + h, w, h, 0, True, False);
end;

procedure TPdfOut.Line(x1, y1, x2, y2, width: Double; color: Integer);
begin
  Page.SetColor(color, True);
  Page.DrawLine(x1, y1, x2, y2, width);
end;

procedure TPdfOut.Stroke(const pts: array of TXY; closed: Boolean; width: Double; color: Integer);
var
  s: string;
begin
  Page.SetColor(color, True);
  Raw(FormatFloat('0.###', width, Dots) + ' w');
  s := Path(pts);
  if closed then s := s + ' h';
  Raw(s + ' S');
end;

procedure TPdfOut.Poly(const pts: array of TXY; color: Integer);
begin
  Page.SetColor(color, False);
  Raw(Path(pts) + ' h f');
end;

procedure TPdfOut.Text(x, y: Double; const s: string; it: TFPFontCacheItem; size, color: Integer; under, strike, upright: Boolean);
begin
  Page.SetFont(Pdf.AddFont(it.FileName, it.PostScriptName), size);
  Page.SetColor(color, False);
  if upright then Page.WriteText(x, y, s, 90) else Page.WriteText(x, y, s, 0, under, strike);
end;

procedure TPdfOut.ClipBegin(x, y, w, h: Double);
begin
  Raw('q ' + At(x, y) + ' m ' + At(x + w, y) + ' l ' + At(x + w, y + h) + ' l ' + At(x, y + h) + ' l h W n');
end;

procedure TPdfOut.ClipEnd;
begin
  Raw('Q');
end;

{ ---- to the screen ---- }

function Pixel(color: Integer): TBGRAPixel;
begin
  Result := BGRA((color shr 16) and $FF, (color shr 8) and $FF, color and $FF);
end;

procedure TScreenOut.FillRect(x, y, w, h: Double; color: Integer);
begin
  B.FillRect(Round(x * K), Round(y * K), Round((x + w) * K), Round((y + h) * K), Pixel(color), dmSet);
end;

procedure TScreenOut.Line(x1, y1, x2, y2, width: Double; color: Integer);
begin
  B.DrawLineAntialias(x1 * K, y1 * K, x2 * K, y2 * K, Pixel(color), Max(0.7, width * K), True);
end;

procedure TScreenOut.Stroke(const pts: array of TXY; closed: Boolean; width: Double; color: Integer);
var
  i, n: Integer;
begin
  n := Length(pts);
  for i := 0 to n - 2 + Ord(closed) do Line(pts[i].X, pts[i].Y, pts[(i + 1) mod n].X, pts[(i + 1) mod n].Y, width, color);
end;

procedure TScreenOut.Poly(const pts: array of TXY; color: Integer);
var
  p: array of TPointF;
  i: Integer;
begin
  SetLength(p, Length(pts));
  for i := 0 to High(pts) do p[i] := PointF(pts[i].X * K - 0.5, pts[i].Y * K - 0.5);
  B.FillPolyAntialias(p, Pixel(color));
end;

procedure TScreenOut.Text(x, y: Double; const s: string; it: TFPFontCacheItem; size, color: Integer; under, strike, upright: Boolean);
const
  Sample = 'The quick brown fox 0123456789';
var
  st: Graphics.TFontStyles;
  w, base: Integer;
begin
  B.FontName := it.FamilyName;
  st := [];
  if it.IsBold then Include(st, Graphics.fsBold);
  if it.IsItalic then Include(st, Graphics.fsItalic);
  if under then Include(st, Graphics.fsUnderline);
  if strike then Include(st, Graphics.fsStrikeOut);
  B.FontStyle := st;
  B.FontQuality := fqFineAntialiasing;
  { the size that makes the text as wide on the screen as it is on paper }
  B.FontHeight := 100;
  w := B.TextSize(Sample).cx;
  if w > 0 then B.FontHeight := Max(1, Round(100 * (it.TextWidth(Sample, size) * 0.75 * K) / w))
  else B.FontHeight := Max(1, Round(size * K * 1.2));
  base := B.FontPixelMetric.Baseline;
  if base <= 0 then base := Round(B.FontHeight * 0.8);
  if upright then B.TextOutAngle(x * K - base, y * K, 900, s, Pixel(color), taLeftJustify)
  else B.TextOut(x * K, y * K - base, s, Pixel(color));
end;

procedure TScreenOut.ClipBegin(x, y, w, h: Double);
begin
  B.ClipRect := Rect(Round(x * K), Round(y * K), Round((x + w) * K), Round((y + h) * K));
end;

procedure TScreenOut.ClipEnd;
begin
  B.NoClip;
end;

{ mm on paper as points, kept within reason }
function Pt(mm: Double): Double;
begin
  Result := Max(0, Min(100, mm)) * 72 / 25.4;
end;

constructor TSheetPrinter.Create(AM: TGridModel; const ARng: TRect; const APs: TSheetPageSetup);
begin
  inherited Create;
  FM := AM;
  FM.BeginPaint;
  FRng := ARng;
  FPs := APs;
  if FPs.Paper < 0 then FPs.Paper := 0;
  if FPs.Paper > 3 then FPs.Paper := 0;
  FPageW := PaperPt[FPs.Paper, 0];
  FPageH := PaperPt[FPs.Paper, 1];
  if FPs.Landscape then begin FLeft := FPageW; FPageW := FPageH; FPageH := FLeft; end;
  FLeft := Pt(FPs.LeftMm);
  FTop := Pt(FPs.TopMm);
  { a header or footer is not written over }
  if FPs.Header <> '' then FTop := Max(FTop, Pt(FPs.HeadMm) + 14);
  FAvailW := Max(36, FPageW - FLeft - Pt(FPs.RightMm));
  FAvailH := Pt(FPs.BottomMm);
  if FPs.Footer <> '' then FAvailH := Max(FAvailH, Pt(FPs.FootMm) + 14);
  FAvailH := Max(36, FPageH - FTop - FAvailH);
  Paginate;
end;

destructor TSheetPrinter.Destroy;
begin
  inherited Destroy;
end;

function TSheetPrinter.ColPt(c: Integer): Double;
begin
  Result := Max(0, FM.ColWidth(c)) * 0.75 * FScale;
end;

function TSheetPrinter.RowPt(r: Integer): Double;
begin
  Result := Max(0, FM.RowHeight(r)) * 0.75 * FScale;
end;

function TSheetPrinter.Font(const name: string; bold, italic: Boolean): TFPFontCacheItem;
var
  i: Integer;
begin
  EnsureFontCache;
  Result := nil;
  if name <> '' then
  begin
    Result := gTTFontCache.Find(name, bold, italic);
    if Result = nil then Result := gTTFontCache.Find(name, False, False);
  end;
  i := 0;
  while (Result = nil) and (i <= High(Fallbacks)) do
  begin
    Result := gTTFontCache.Find(Fallbacks[i], bold, italic);
    if Result = nil then Result := gTTFontCache.Find(Fallbacks[i], False, False);
    Inc(i);
  end;
  if (Result = nil) and (gTTFontCache.Count > 0) then Result := gTTFontCache.Items[0];
  if Result = nil then raise Exception.Create('No TrueType fonts were found on this system');
end;

{ the pages: the scale first (a fixed percentage, or as large as the width allows), then rows and columns as they fit }
procedure TSheetPrinter.Paginate;
var
  totalW, availW, availH: Double;
  areas: array of TRect;
  a, ci, i, j, k: Integer;
  rowStarts, colStarts: array of Integer;

  function LineSize(isRow: Boolean; i: Integer): Double;
  begin
    if isRow then Result := RowPt(i) else Result := ColPt(i);
  end;

  function BreakAt(isRow: Boolean; at: Integer): Boolean;
  var
    k: Integer;
  begin
    if isRow then
    begin
      for k := 0 to High(FPs.RowBreaks) do if FPs.RowBreaks[k] = at then Exit(True);
    end
    else
      for k := 0 to High(FPs.ColBreaks) do if FPs.ColBreaks[k] = at then Exit(True);
    Result := False;
  end;

  { where the pages of one direction begin: a page after the first has the repeated lines before it }
  procedure Cut(isRow: Boolean; first, last, rep1, rep2: Integer; room: Double; var starts: array of Integer; out n: Integer);
  var
    i, k: Integer;
    used, head: Double;
  begin
    n := 1;
    starts[0] := first;
    used := 0;
    head := 0;
    if rep1 >= 0 then
      for k := rep1 to Min(rep2, first - 1) do head := head + LineSize(isRow, k);
    used := head;
    for i := first to last do
    begin
      if ((used + LineSize(isRow, i) > room + 0.01) or BreakAt(isRow, i)) and (i > starts[n - 1]) then
      begin
        starts[n] := i;
        Inc(n);
        used := 0;
        if rep1 >= 0 then
          for k := rep1 to Min(rep2, i - 1) do used := used + LineSize(isRow, k);
        { titles that would leave no room are left off }
        if used > room / 2 then used := 0;
      end;
      used := used + LineSize(isRow, i);
    end;
  end;

  procedure Lines(rep1, rep2, first, last: Integer; room: Double; isRow: Boolean; var list: array of Integer; out n: Integer);
  var
    k: Integer;
    head: Double;
  begin
    n := 0;
    head := 0;
    if rep1 >= 0 then
      for k := rep1 to Min(rep2, first - 1) do head := head + LineSize(isRow, k);
    if (rep1 >= 0) and (head <= room / 2) then
      for k := rep1 to Min(rep2, first - 1) do begin list[n] := k; Inc(n); end;
    for k := first to last do begin list[n] := k; Inc(n); end;
  end;

  function LineList(rep1, rep2, first, last: Integer; room: Double; isRow: Boolean): TLineList;
  var
    buf: array of Integer;
    n: Integer;
  begin
    SetLength(buf, last - first + 1 + Max(0, rep2 - rep1 + 1));
    Lines(rep1, rep2, first, last, room, isRow, buf, n);
    SetLength(buf, n);
    Result := buf;
  end;

var
  nr, nc: Integer;
  area: TRect;
  wide, tall: Double;
  over: Boolean;
  tries: Integer;
begin
  availW := FAvailW;
  availH := FAvailH;
  areas := nil;
  if Length(FPs.Areas) > 0 then areas := FPs.Areas
  else
  begin
    SetLength(areas, 1);
    areas[0] := FRng;
  end;
  { the scale: a fixed percentage, or as large as the width of the widest block allows }
  totalW := 0;
  for a := 0 to High(areas) do
  begin
    wide := 0;
    for ci := areas[a].Left to areas[a].Right do wide := wide + Max(0, FM.ColWidth(ci));
    if (FPs.RepeatLeft >= 0) then
      for ci := FPs.RepeatLeft to Min(FPs.RepeatRight, areas[a].Left - 1) do wide := wide + Max(0, FM.ColWidth(ci));
    totalW := Max(totalW, wide * 0.75);
  end;
  if FPs.ScalePct > 0 then FScale := Max(10, Min(400, FPs.ScalePct)) / 100
  else
  begin
    FScale := 1;
    if (FPs.FitWide > 0) and (totalW > 0) then FScale := Min(FScale, FPs.FitWide * availW / totalW);
    if FPs.FitTall > 0 then
    begin
      tall := 0;
      for a := 0 to High(areas) do
      begin
        wide := 0;
        for ci := areas[a].Top to areas[a].Bottom do wide := wide + Max(0, FM.RowHeight(ci));
        tall := Max(tall, wide * 0.75);
      end;
      if tall > 0 then FScale := Min(FScale, FPs.FitTall * availH / tall);
    end;
    FScale := Max(0.1, FScale);
  end;
  tries := 0;
  repeat
  over := False;
  FPages := nil;
  for a := 0 to High(areas) do
  begin
    area := areas[a];
    SetLength(colStarts, Max(1, area.Right - area.Left + 1));
    SetLength(rowStarts, Max(1, area.Bottom - area.Top + 1));
    Cut(False, area.Left, area.Right, FPs.RepeatLeft, FPs.RepeatRight, availW, colStarts, nc);
    Cut(True, area.Top, area.Bottom, FPs.RepeatTop, FPs.RepeatBottom, availH, rowStarts, nr);
    if (FPs.ScalePct <= 0) and (((FPs.FitWide > 0) and (nc > FPs.FitWide)) or ((FPs.FitTall > 0) and (nr > FPs.FitTall))) then over := True;
    k := Length(FPages);
    SetLength(FPages, k + nc * nr);
    { down first, then across }
    for j := 0 to nc - 1 do
      for i := 0 to nr - 1 do
      begin
        FPages[k].C1 := colStarts[j];
        if j < nc - 1 then FPages[k].C2 := colStarts[j + 1] - 1 else FPages[k].C2 := area.Right;
        FPages[k].R1 := rowStarts[i];
        if i < nr - 1 then FPages[k].R2 := rowStarts[i + 1] - 1 else FPages[k].R2 := area.Bottom;
        FPages[k].Cols := LineList(FPs.RepeatLeft, FPs.RepeatRight, FPages[k].C1, FPages[k].C2, availW, False);
        FPages[k].Rows := LineList(FPs.RepeatTop, FPs.RepeatBottom, FPages[k].R1, FPages[k].R2, availH, True);
        Inc(k);
      end;
  end;
    { pages end between rows and columns, so fitting can need a little more than the sum says }
    Inc(tries);
    if over and (FScale > 0.1) and (tries < 40) then FScale := Max(0.1, FScale * 0.97) else over := False;
  until not over;
end;

function TSheetPrinter.Count: Integer;
begin
  Result := Length(FPages);
end;

function TSheetPrinter.Expand(const s, title: string; no: Integer): string;
var
  i, j: Integer;
begin
  Result := '';
  i := 1;
  while i <= Length(s) do
  begin
    if (s[i] <> '&') or (i = Length(s)) then
    begin
      Result := Result + s[i];
      Inc(i);
      continue;
    end;
    Inc(i);
    case UpCase(s[i]) of
      '&': Result := Result + '&';
      'P': Result := Result + IntToStr(no);
      'N': Result := Result + IntToStr(Count);
      'D': Result := Result + FormatDateTime('yyyy-mm-dd', Now);
      'T': Result := Result + FormatDateTime('hh:nn', Now);
      'F': Result := Result + title;
      'A': Result := Result + FPs.SheetName;
      { the codes about fonts and pictures say nothing here }
      '"': begin j := i + 1; while (j <= Length(s)) and (s[j] <> '"') do Inc(j); i := j; end;
      'K': Inc(i, 6);
      '0'..'9': while (i < Length(s)) and (s[i + 1] in ['0'..'9']) do Inc(i);
    end;
    Inc(i);
  end;
end;

{ the text shortened so that it is not wider than w points }
function TSheetPrinter.Fit(it: TFPFontCacheItem; const s: string; size: Integer; w: Double): string;
var
  n: Integer;
begin
  Result := s;
  while (Result <> '') and (it.TextWidth(Result, size) * 0.75 > w) do
  begin
    n := Length(Result);
    { cut a whole UTF-8 character }
    repeat Dec(n); until (n <= 0) or ((Ord(Result[n + 1]) and $C0) <> $80);
    Result := Copy(Result, 1, n);
  end;
end;

procedure TSheetPrinter.Edge(kind: Integer; col: Integer; x1, y1, x2, y2: Double);
var
  w: Double;
begin
  if kind = 0 then Exit;
  w := 0.6 * Max(0.5, FScale);
  case kind of
    2: w := 1.1 * Max(0.5, FScale);          { medium }
    3: w := 1.8 * Max(0.5, FScale);          { thick }
    6: w := 1.4 * Max(0.5, FScale);          { double: drawn as one heavier line }
  end;
  if col < 0 then col := 0;
  FOut.Line(x1, y1, x2, y2, w, col and $FFFFFF);
end;

{ a colour part of the way to white, so that black text reads on it }
function Paler(c: Integer): Integer;

  function Part(shift: Integer): Integer;
  begin
    Result := 255 - ((255 - ((c shr shift) and 255)) * 47) div 100;
  end;

begin
  Result := (Part(16) shl 16) or (Part(8) shl 8) or Part(0);
end;

procedure TSheetPrinter.DrawCell(const pg: TPageInfo; r, c: Integer; x, y: Double; pass: Integer);
var
  st: TGridCellStyle;
  r1, c1, r2, c2, i, nlines: Integer;
  w, h, tw, tx, baseline, lineH, topY: Double;
  size: Integer;
  txt, line, word, rest: string;
  it: TFPFontCacheItem;
  ink: Integer;
  lines: TStringList;
  merged: Boolean;
  nc: Integer;
  iconW: Double;
  shapes: TGridIconShapes;
  pts: array of TXY;
  figure: Boolean;

  function Wide(const s: string): Double;
  begin
    Result := it.TextWidth(s, size) * 0.75;
  end;

begin
  w := ColPt(c);
  h := RowPt(r);
  merged := FM.MergeAt(r, c, r1, c1, r2, c2);
  if merged then
  begin
    if (r <> r1) or (c <> c1) then
    begin
      { a covered cell: only its top left cell draws }
      if not ((r = pg.R1) and (c = pg.C1) and (r1 < pg.R1) ) then Exit;
    end;
    w := 0; h := 0;
    for i in pg.Cols do if (i >= c1) and (i <= c2) then w := w + ColPt(i);
    for i in pg.Rows do if (i >= r1) and (i <= r2) then h := h + RowPt(i);
    if (r <> r1) or (c <> c1) then begin r := r1; c := c1; end;
  end;
  if (w <= 0) or (h <= 0) then Exit;
  st := DefaultGridStyle;
  FM.CellStyle(r, c, st);
  if pass = 0 then
  begin
    if st.BackColor >= 0 then
    begin
      FOut.FillRect(x, y, w, h, st.BackColor and $FFFFFF);
    end;
    if st.BarPart >= 0 then
      FOut.FillRect(x + FScale, y + FScale, (w - 2 * FScale) * st.BarPart, h - 2 * FScale, Paler(st.BarColor));
    Exit;
  end;
  iconW := 0;
  if st.Icon >= 0 then
  begin
    iconW := Min(9 * FScale, h - 3 * FScale);
    shapes := GridIconShapes(st.IconSet, st.Icon);
    for i := 0 to High(shapes) do
    begin
      SetLength(pts, Length(shapes[i].Pts));
      for nc := 0 to High(pts) do
      begin
        pts[nc].X := x + 2 * FScale + shapes[i].Pts[nc].x * iconW;
        pts[nc].Y := y + (h - iconW) / 2 + shapes[i].Pts[nc].y * iconW;
      end;
      FOut.Poly(pts, shapes[i].Color);
    end;
    iconW := iconW + 3 * FScale;
  end;
  txt := FM.CellText(r, c);
  if txt <> '' then
  begin
    size := Max(2, Round(IfThen(st.FontSize > 0, st.FontSize, 10) * FScale));
    it := Font(st.FontName, st.Bold, st.Italic);
    if st.FontColor >= 0 then ink := st.FontColor and $FFFFFF else ink := 0;
    lines := TStringList.Create;
    try
      figure := FM.CellIsFigure(r, c);
      if figure then txt := GridFitFigure(FM, r, c, txt, w - iconW - 2 * FScale, @Wide);
      if st.Wrap and not figure then
      begin
        rest := txt;
        line := '';
        while rest <> '' do
        begin
          i := Pos(' ', rest);
          if i = 0 then begin word := rest; rest := ''; end
          else begin word := Copy(rest, 1, i - 1); rest := Copy(rest, i + 1, MaxInt); end;
          if (line <> '') and (it.TextWidth(line + ' ' + word, size) * 0.75 > w - 4 * FScale) then
          begin
            lines.Add(line);
            line := word;
          end
          else if line = '' then line := word
          else line := line + ' ' + word;
        end;
        if line <> '' then lines.Add(line);
      end
      else lines.Add(txt);
      lineH := size * 1.2;
      nlines := lines.Count;
      case st.VAlign of
        gvTop: topY := y + 1.5 * FScale;
        gvBottom: topY := y + h - nlines * lineH - 1.5 * FScale;
      else
        topY := y + (h - nlines * lineH) / 2;
      end;
      for i := 0 to nlines - 1 do
      begin
        line := lines[i];
        { text that is too wide for its cell: it runs over the empty cells on its right, else it is cut }
        tw := w - 4 * FScale;
        if (not st.Wrap) and (not figure) and (st.HAlign in [ghAuto, ghLeft]) and (not merged) then
        begin
          nc := c + 1;
          while (nc <= pg.C2) and FM.CellIsEmpty(r, nc) and (it.TextWidth(line, size) * 0.75 > tw) do
          begin
            tw := tw + ColPt(nc);
            Inc(nc);
          end;
        end;
        if not figure then line := Fit(it, line, size, tw);
        case st.HAlign of
          ghCenter: tx := x + (w - it.TextWidth(line, size) * 0.75) / 2;
          ghRight: tx := x + w - 2 * FScale - it.TextWidth(line, size) * 0.75;
        else
          tx := x + 2 * FScale + st.Indent * 0.75 * FScale + iconW;
        end;
        baseline := topY + i * lineH + size;
        FOut.Text(tx, baseline, line, it, size, ink, st.Underline, st.Strike, False);
      end;
    finally
      lines.Free;
    end;
  end;
  { borders }
  Edge(Ord(st.Borders[0].Line), st.Borders[0].Color, x, y, x, y + h);
  Edge(Ord(st.Borders[1].Line), st.Borders[1].Color, x + w, y, x + w, y + h);
  Edge(Ord(st.Borders[2].Line), st.Borders[2].Color, x, y, x + w, y);
  Edge(Ord(st.Borders[3].Line), st.Borders[3].Color, x, y + h, x + w, y + h);
end;

{ ---- charts: the drawing list of uChart, in the units of the page ---- }

{ the width of a text in pixels at 96 dpi and 100 % }
function TSheetPrinter.Measure(const s: string; size: Integer; bold: Boolean): Double;
begin
  Result := Font('', bold, False).TextWidth(s, size) * 0.75;
end;

{ d with its top left corner at (x, y) of the page }
procedure TSheetPrinter.DrawChart(const d: TChartDef; x, y: Double);
var
  list: TDrawList;
  it: TDrawItem;
  i, k, size: Integer;
  sm: TSheetModel;
  f: TFPFontCacheItem;
  tx, rad, a: Double;
  ring: array of TXY;

  function Colour(c, alpha: Integer): Integer;
  var
    n: Integer;
    r: Integer;
  begin
    case c of
      ccText: r := $000000;
      ccBack: r := $FFFFFF;
      ccGrid: r := $D0D0D0;
      ccAxis: r := $777777;
    else
      r := c and $FFFFFF;
    end;
    { no see-through fills on paper: mixed with white instead }
    Result := 0;
    for n := 2 downto 0 do
      Result := Result shl 8 or (((r shr (n * 8) and $FF) * alpha + 255 * (255 - alpha)) div 255);
  end;

  function PX(v: Double): Double;
  begin
    Result := x + v * (0.75 * FScale);
  end;

  function PY(v: Double): Double;
  begin
    Result := y + v * (0.75 * FScale);
  end;

  function Corners(x1, y1, x2, y2: Double): specialize TArray<TXY>;
  begin
    SetLength(Result, 4);
    Result[0] := XY(x1, y1);
    Result[1] := XY(x2, y1);
    Result[2] := XY(x2, y2);
    Result[3] := XY(x1, y2);
  end;

begin
  sm := TSheetModel(FM);
  list := LayoutChart(ReadChartData(sm.Book, sm.Sheet, d), d, ChartPx(d.W), ChartPx(d.H), @Measure);
  for i := 0 to High(list) do
  begin
    it := list[i];
    case it.Kind of
      dkRect: FOut.Poly(Corners(PX(it.X1), PY(it.Y1), PX(it.X2), PY(it.Y2)), Colour(it.Color, it.Alpha));
      dkFrame: FOut.Stroke(Corners(PX(it.X1), PY(it.Y1), PX(it.X2), PY(it.Y2)), True, 0.5, Colour(it.Color, 255));
      dkLine: FOut.Stroke([XY(PX(it.X1), PY(it.Y1)), XY(PX(it.X2), PY(it.Y2))], False, Max(0.4, it.Width * (0.75 * FScale)), Colour(it.Color, 255));
      dkPoly:
        if Length(it.Pts) > 2 then
        begin
          SetLength(ring, Length(it.Pts));
          for k := 0 to High(it.Pts) do ring[k] := XY(PX(it.Pts[k].X), PY(it.Pts[k].Y));
          FOut.Poly(ring, Colour(it.Color, it.Alpha));
        end;
      dkDot:
        begin
          rad := it.X2;
          SetLength(ring, 12);
          for k := 0 to 11 do
          begin
            a := k * Pi / 6;
            ring[k] := XY(PX(it.X1 + rad * Cos(a)), PY(it.Y1 + rad * Sin(a)));
          end;
          FOut.Poly(ring, Colour(it.Color, 255));
        end;
      dkText:
        begin
          f := Font('', it.Bold, False);
          size := Max(2, Round(it.Size * (0.75 * FScale)));
          tx := f.TextWidth(it.Text, size) * 0.75;
          if it.Upright then
            FOut.Text(PX(it.X1) + size * 0.35, PY(it.Y1) + tx / 2, it.Text, f, size, Colour(it.Color, 255), False, False, True)
          else
          begin
            case it.HAlign of
              0: tx := PX(it.X1) - tx / 2;
              1: tx := PX(it.X1) - tx;
            else
              tx := PX(it.X1);
            end;
            FOut.Text(tx, PY(it.Y1) + size * 0.35, it.Text, f, size, Colour(it.Color, 255), False, False, False);
          end;
        end;
    end;
  end;
end;

{ the charts that show on this page, whose cells begin at (x0, y0) and are w by h; one that crosses the edge goes on
  on the next page }
procedure TSheetPrinter.DrawCharts(const pg: TPageInfo; x0, y0, w, h: Double);
var
  sm: TSheetModel;
  d: TChartDef;
  i, k: Integer;
  x, y, cw, ch: Double;
begin
  if not (FM is TSheetModel) then exit;
  sm := TSheetModel(FM);
  for i := 0 to sm.Sheet.Layout.ChartCount - 1 do
  begin
    d := sm.Sheet.Layout.Chart(i);
    x := x0 + ChartPx(d.DX) * (0.75 * FScale);
    for k := pg.C1 to d.Col - 2 do x := x + ColPt(k);
    for k := d.Col - 1 to pg.C1 - 1 do x := x - ColPt(k);
    y := y0 + ChartPx(d.DY) * (0.75 * FScale);
    for k := pg.R1 to d.Row - 2 do y := y + RowPt(k);
    for k := d.Row - 1 to pg.R1 - 1 do y := y - RowPt(k);
    cw := ChartPx(d.W) * (0.75 * FScale);
    ch := ChartPx(d.H) * (0.75 * FScale);
    if (x >= x0 + w - 0.5) or (y >= y0 + h - 0.5) or (x + cw <= x0 + 0.5) or (y + ch <= y0 + 0.5) then continue;
    FOut.ClipBegin(x0, y0, w, h);
    DrawChart(d, x, y);
    FOut.ClipEnd;
  end;
end;

procedure TSheetPrinter.DrawPage(const pg: TPageInfo; no: Integer; const title: string);
var
  r, c: Integer;
  x, y, x0, top, totalW, totalH, w: Double;
  it: TFPFontCacheItem;
  s: string;

  { a header or footer: its left, middle and right parts, each line under the one before }
  procedure Band(const code: string; at_: Double);
  var
    parts: array[0..2] of string;
    k, j: Integer;
    lines: TStringList;
    px, wide: Double;
  begin
    if code = '' then exit;
    HeaderParts(code, parts[0], parts[1], parts[2]);
    lines := TStringList.Create;
    try
      for k := 0 to 2 do
      begin
        lines.Text := Expand(parts[k], title, no);
        for j := 0 to lines.Count - 1 do
        begin
          wide := it.TextWidth(lines[j], 9) * 0.75;
          case k of
            0: px := FLeft;
            1: px := (FPageW - wide) / 2;
          else px := FPageW - Pt(FPs.RightMm) - wide;
          end;
          FOut.Text(px, at_ + j * 11, lines[j], it, 9, $555555, False, False, False);
        end;
      end;
    finally
      lines.Free;
    end;
  end;

begin
  totalW := 0;
  for c in pg.Cols do totalW := totalW + ColPt(c);
  totalH := 0;
  for r in pg.Rows do totalH := totalH + RowPt(r);
  x0 := FLeft;
  if FPs.CentreH then x0 := FLeft + Max(0, (FAvailW - totalW) / 2);
  top := FTop;
  if FPs.CentreV then top := FTop + Max(0, (FAvailH - totalH) / 2);
  y := top;
  { backgrounds, then the grid lines, then the text and the borders over them }
  for r in pg.Rows do
  begin
    x := x0;
    for c in pg.Cols do
    begin
      DrawCell(pg, r, c, x, y, 0);
      x := x + ColPt(c);
    end;
    y := y + RowPt(r);
  end;
  if FPs.Gridlines then
  begin
    y := top;
    for r in pg.Rows do
    begin
      FOut.Line(x0, y, x0 + totalW, y, 0.25, $C8C8C8);
      y := y + RowPt(r);
    end;
    FOut.Line(x0, y, x0 + totalW, y, 0.25, $C8C8C8);
    x := x0;
    y := top;
    for c in pg.Cols do
    begin
      FOut.Line(x, y, x, y + totalH, 0.25, $C8C8C8);
      x := x + ColPt(c);
    end;
    FOut.Line(x, y, x, y + totalH, 0.25, $C8C8C8);
  end;
  y := top;
  for r in pg.Rows do
  begin
    x := x0;
    for c in pg.Cols do
    begin
      DrawCell(pg, r, c, x, y, 1);
      x := x + ColPt(c);
    end;
    y := y + RowPt(r);
  end;
  y := top;
  { charts belong to the cells of the page, past the repeated ones }
  w := 0;
  for c in pg.Cols do if c < pg.C1 then w := w + ColPt(c);
  x := 0;
  for r in pg.Rows do if r < pg.R1 then x := x + RowPt(r);
  DrawCharts(pg, x0 + w, y + x, totalW - w, totalH - x);
  it := Font('', False, False);
  Band(FPs.Header, Pt(FPs.HeadMm) + 9);
  Band(FPs.Footer, FPageH - Pt(FPs.FootMm));
end;

procedure TSheetPrinter.Paint(index: Integer; const title: string; B: TBGRABitmap);
var
  o: TScreenOut;
begin
  B.Fill(BGRAWhite);
  if (index < 0) or (index > High(FPages)) then exit;
  o := TScreenOut.Create;
  try
    o.B := B;
    o.K := B.Width / FPageW;
    FOut := o;
    DrawPage(FPages[index], index + 1, title);
  finally
    FOut := nil;
    o.Free;
  end;
end;

procedure TSheetPrinter.Save(const title, fileName: string);
var
  i: Integer;
  pp: TPDFPaper;
  fs: TFileStream;
  doc: TPDFDocument;
  o: TPdfOut;
begin
  doc := TPDFDocument.Create(nil);
  o := TPdfOut.Create;
  try
    doc.Options := [poPageOriginAtTop, poCompressText, poCompressFonts, poSubsetFont];
    doc.Infos.Producer := 'mkcalc';
    doc.Infos.Title := title;
    doc.Infos.CreationDate := Now;
    doc.StartDocument;
    doc.Sections.AddSection;
    o.Pdf := doc;
    FOut := o;
    for i := 0 to High(FPages) do
    begin
      o.Page := doc.Pages.AddPage;
      o.Page.UnitOfMeasure := uomPixels;
      doc.Sections[0].AddPage(o.Page);
      { the size first: places on the page are counted from its top }
      pp.W := Round(FPageW);
      pp.H := Round(FPageH);
      pp.Printable.T := 0; pp.Printable.L := 0;
      pp.Printable.R := pp.W; pp.Printable.B := pp.H;
      o.Page.Paper := pp;
      { (the library takes the height into account only when the unit is changed) }
      o.Page.UnitOfMeasure := uomMillimeters;
      o.Page.UnitOfMeasure := uomPixels;
      DrawPage(FPages[i], i + 1, title);
    end;
    fs := TFileStream.Create(fileName, fmCreate);
    try
      doc.SaveToStream(fs);
    finally
      fs.Free;
    end;
  finally
    FOut := nil;
    o.Free;
    doc.Free;
  end;
end;

procedure SheetPaperSize(const Ps: TSheetPageSetup; out W, H: Integer);
var
  i: Integer;
begin
  i := Ps.Paper;
  if (i < 0) or (i > 3) then i := 0;
  W := PaperPt[i, Ord(Ps.Landscape)];
  H := PaperPt[i, 1 - Ord(Ps.Landscape)];
end;

procedure PaintSheetPage(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title: string; Index: Integer; B: TBGRABitmap);
var
  p: TSheetPrinter;
begin
  p := TSheetPrinter.Create(M, Rng, Ps);
  try
    p.Paint(Index, Title, B);
  finally
    p.Free;
  end;
end;

function ExportSheetPdf(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title, FileName: string): Integer;
var
  p: TSheetPrinter;
begin
  p := TSheetPrinter.Create(M, Rng, Ps);
  try
    p.Save(Title, FileName);
    Result := p.Count;
  finally
    p.Free;
  end;
end;

function SheetPageCount(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup): Integer;
var
  p: TSheetPrinter;
begin
  p := TSheetPrinter.Create(M, Rng, Ps);
  try
    Result := p.Count;
  finally
    p.Free;
  end;
end;

function ListPrinters(Names: TStrings; out Default: Integer): Boolean;
var
  s, dn: string;
  sl: TStringList;
  i, k: Integer;
begin
  Names.Clear;
  Default := -1;
  sl := TStringList.Create;
  try
    try
      if not RunCommand('lpstat', ['-e'], s) then s := '';
    except
      s := '';
    end;
    sl.Text := s;
    for i := 0 to sl.Count - 1 do
      if Trim(sl[i]) <> '' then Names.Add(Trim(sl[i]));
    try
      if RunCommand('lpstat', ['-d'], s) then
      begin
        k := Pos(':', s);
        if k > 0 then
        begin
          dn := Trim(Copy(s, k + 1, 200));
          Default := Names.IndexOf(dn);
        end;
      end;
    except
    end;
  finally
    sl.Free;
  end;
  if (Default < 0) and (Names.Count > 0) then Default := 0;
  Result := Names.Count > 0;
end;

function PrintPdfFile(const FileName, Printer, Title: string; Copies: Integer; out Err: string): Boolean;
var
  outp: string;
  args: array of string;
begin
  Result := False;
  Err := '';
  SetLength(args, 6);
  args[0] := '-d'; args[1] := Printer;
  args[2] := '-n'; args[3] := IntToStr(Max(1, Copies));
  args[4] := '-t'; args[5] := Title;
  SetLength(args, 7);
  args[6] := FileName;
  outp := '';
  try
    if not RunCommand('lp', args, outp) then
    begin
      Err := Trim(outp);
      if Err = '' then Err := 'The print command (lp) failed. Is CUPS installed?';
      Exit;
    end;
  except
    on E: Exception do begin Err := 'The print command (lp) could not be run: ' + E.Message; Exit; end;
  end;
  Result := True;
end;

initialization
  Dots := DefaultFormatSettings;
  Dots.DecimalSeparator := '.';
  Dots.ThousandSeparator := #0;

end.

unit uSheetPdf;
{$mode objfpc}{$H+}
{ A sheet (or a block of it) on paper: pages made with fcl-pdf from any grid model, so the same code serves a spreadsheet or a
  database table.  The sizes are the ones on screen, scaled; cells keep their fonts, colours, borders and alignment.  Pages
  go down first and then across; a header and a footer can carry the page number.  On Linux a PDF is handed to CUPS (lp). }

interface

uses
  Classes, SysUtils, uGrid;

type
  TSheetPageSetup = record
    Paper: Integer;            { 0 A4, 1 Letter, 2 Legal, 3 A3 }
    Landscape: Boolean;
    MarginMm: Integer;
    ScalePct: Integer;         { 10..400; 0 = as large as fits the width of the page }
    Gridlines: Boolean;
    Header, Footer: string;    { &P page number, &N number of pages, &D date, &T title }
  end;

const
  PaperNames: array[0..3] of string = ('A4', 'Letter', 'Legal', 'A3');

function DefaultSheetPageSetup: TSheetPageSetup;

{ the pages of Rng (zero-based rows and columns, Right and Bottom included) written to FileName; returns the number of pages;
  raises an exception when it can not be done }
function ExportSheetPdf(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title, FileName: string): Integer;

{ how many pages it comes to }
function SheetPageCount(M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup): Integer;

function ListPrinters(Names: TStrings; out Default: Integer): Boolean;
{ prints a PDF file with CUPS; False with Err filled in when it could not be done }
function PrintPdfFile(const FileName, Printer, Title: string; Copies: Integer; out Err: string): Boolean;

implementation

uses
  Math, Process, fppdf, fpttf, uStyles, uChart, uChartPaint, uSheetModel;

function DefaultSheetPageSetup: TSheetPageSetup;
begin
  Result.Paper := 0;
  Result.Landscape := False;
  Result.MarginMm := 15;
  Result.ScalePct := 100;
  Result.Gridlines := True;
  Result.Header := '';
  Result.Footer := 'Page &P of &N';
end;

type
  TPageInfo = record
    C1, C2, R1, R2: Integer;     { what the page holds }
  end;

  TSheetPrinter = class
  private
    FM: TGridModel;
    FRng: TRect;
    FPs: TSheetPageSetup;
    FScale: Double;              { 96 dpi pixels -> points on paper }
    FPageW, FPageH, FMargin: Double;
    FPages: array of TPageInfo;
    FPdf: TPDFDocument;
    FPage: TPDFPage;
    FFontIdx: array[0..3] of Integer;
    function ColPt(c: Integer): Double;
    function RowPt(r: Integer): Double;
    function Font(const name: string; bold, italic: Boolean): TFPFontCacheItem;
    function Measure(const s: string; size: Integer; bold: Boolean): Double;
    procedure Raw(const s: string);
    function At(x, y: Double): string;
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

constructor TSheetPrinter.Create(AM: TGridModel; const ARng: TRect; const APs: TSheetPageSetup);
begin
  inherited Create;
  FM := AM;
  FRng := ARng;
  FPs := APs;
  if FPs.Paper < 0 then FPs.Paper := 0;
  if FPs.Paper > 3 then FPs.Paper := 0;
  FPageW := PaperPt[FPs.Paper, 0];
  FPageH := PaperPt[FPs.Paper, 1];
  if FPs.Landscape then begin FMargin := FPageW; FPageW := FPageH; FPageH := FMargin; end;
  FMargin := Max(0, Min(60, FPs.MarginMm)) * 72 / 25.4;
  Paginate;
end;

destructor TSheetPrinter.Destroy;
begin
  FPdf.Free;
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
  c, r, totalW, availW, availH: Double;
  pw, ph: Double;
  rowStarts, colStarts: array of Integer;
  nr, nc, i, j, k: Integer;
  ci, ri: Integer;
begin
  availW := FPageW - 2 * FMargin;
  availH := FPageH - 2 * FMargin;
  if (FPs.Header <> '') then availH := availH - 14;
  if (FPs.Footer <> '') then availH := availH - 14;
  { the scale }
  totalW := 0;
  for ci := FRng.Left to FRng.Right do totalW := totalW + Max(0, FM.ColWidth(ci)) * 0.75;
  if FPs.ScalePct > 0 then FScale := Max(10, Min(400, FPs.ScalePct)) / 100
  else if totalW > 0 then FScale := Min(1, availW / totalW)
  else FScale := 1;
  { columns into groups }
  SetLength(colStarts, 0);
  SetLength(rowStarts, 0);
  pw := 0;
  SetLength(colStarts, 1);
  colStarts[0] := FRng.Left;
  for ci := FRng.Left to FRng.Right do
  begin
    if (pw + ColPt(ci) > availW + 0.01) and (ci > colStarts[High(colStarts)]) then
    begin
      SetLength(colStarts, Length(colStarts) + 1);
      colStarts[High(colStarts)] := ci;
      pw := 0;
    end;
    pw := pw + ColPt(ci);
  end;
  ph := 0;
  SetLength(rowStarts, 1);
  rowStarts[0] := FRng.Top;
  for ri := FRng.Top to FRng.Bottom do
  begin
    if (ph + RowPt(ri) > availH + 0.01) and (ri > rowStarts[High(rowStarts)]) then
    begin
      SetLength(rowStarts, Length(rowStarts) + 1);
      rowStarts[High(rowStarts)] := ri;
      ph := 0;
    end;
    ph := ph + RowPt(ri);
  end;
  nc := Length(colStarts);
  nr := Length(rowStarts);
  SetLength(FPages, nc * nr);
  k := 0;
  { down first, then across }
  for j := 0 to nc - 1 do
    for i := 0 to nr - 1 do
    begin
      FPages[k].C1 := colStarts[j];
      if j < nc - 1 then FPages[k].C2 := colStarts[j + 1] - 1 else FPages[k].C2 := FRng.Right;
      FPages[k].R1 := rowStarts[i];
      if i < nr - 1 then FPages[k].R2 := rowStarts[i + 1] - 1 else FPages[k].R2 := FRng.Bottom;
      Inc(k);
    end;
  c := 0; r := 0;
  if (c = r) then ;
end;

function TSheetPrinter.Count: Integer;
begin
  Result := Length(FPages);
end;

function TSheetPrinter.Expand(const s, title: string; no: Integer): string;
begin
  Result := StringReplace(s, '&P', IntToStr(no), [rfReplaceAll]);
  Result := StringReplace(Result, '&N', IntToStr(Count), [rfReplaceAll]);
  Result := StringReplace(Result, '&D', FormatDateTime('yyyy-mm-dd', Now), [rfReplaceAll]);
  Result := StringReplace(Result, '&T', title, [rfReplaceAll]);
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
  if col < 0 then FPage.SetColor($000000, True) else FPage.SetColor(col and $FFFFFF, True);
  FPage.DrawLine(x1, y1, x2, y2, w);
end;

procedure TSheetPrinter.DrawCell(const pg: TPageInfo; r, c: Integer; x, y: Double; pass: Integer);
var
  st: TGridCellStyle;
  r1, c1, r2, c2, i, nlines: Integer;
  w, h, tw, tx, baseline, lineH, topY: Double;
  size: Integer;
  txt, line, word, rest: string;
  it: TFPFontCacheItem;
  fi: Integer;
  lines: TStringList;
  merged: Boolean;
  nc: Integer;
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
    for i := Max(c1, pg.C1) to Min(c2, pg.C2) do w := w + ColPt(i);
    for i := Max(r1, pg.R1) to Min(r2, pg.R2) do h := h + RowPt(i);
    if (r <> r1) or (c <> c1) then begin r := r1; c := c1; end;
  end;
  if (w <= 0) or (h <= 0) then Exit;
  st := DefaultGridStyle;
  FM.CellStyle(r, c, st);
  if pass = 0 then
  begin
    if st.BackColor >= 0 then
    begin
      FPage.SetColor(st.BackColor and $FFFFFF, False);
      FPage.DrawRect(x, y + h, w, h, 0, True, False);
    end;
    Exit;
  end;
  txt := FM.CellText(r, c);
  if txt <> '' then
  begin
    size := Max(2, Round(IfThen(st.FontSize > 0, st.FontSize, 10) * FScale));
    it := Font(st.FontName, st.Bold, st.Italic);
    fi := FPdf.AddFont(it.FileName, it.PostScriptName);
    FPage.SetFont(fi, size);
    if st.FontColor >= 0 then FPage.SetColor(st.FontColor and $FFFFFF, False) else FPage.SetColor($000000, False);
    lines := TStringList.Create;
    try
      if st.Wrap then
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
        if (not st.Wrap) and (st.HAlign in [ghAuto, ghLeft]) and (not merged) then
        begin
          nc := c + 1;
          while (nc <= pg.C2) and FM.CellIsEmpty(r, nc) and (it.TextWidth(line, size) * 0.75 > tw) do
          begin
            tw := tw + ColPt(nc);
            Inc(nc);
          end;
        end;
        line := Fit(it, line, size, tw);
        case st.HAlign of
          ghCenter: tx := x + (w - it.TextWidth(line, size) * 0.75) / 2;
          ghRight: tx := x + w - 2 * FScale - it.TextWidth(line, size) * 0.75;
        else
          tx := x + 2 * FScale + st.Indent * 0.75 * FScale;
        end;
        baseline := topY + i * lineH + size;
        FPage.WriteText(tx, baseline, line, 0, st.Underline, st.Strike);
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

procedure TSheetPrinter.Raw(const s: string);
begin
  FPage.AddObject(TPDFFreeFormString.Create(FPdf, s + #13#10));
end;

{ a place on the page as the file writes it }
function TSheetPrinter.At(x, y: Double): string;
var
  p: TPDFCoord;
begin
  p := FPage.Matrix.Transform(x, y);
  Result := FormatFloat('0.###', p.X, Dots) + ' ' + FormatFloat('0.###', p.Y, Dots);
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
  path: string;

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

  procedure Box(x1, y1, x2, y2: Double; const op: string);
  begin
    Raw(At(x1, y1) + ' m ' + At(x2, y1) + ' l ' + At(x2, y2) + ' l ' + At(x1, y2) + ' l h ' + op);
  end;

begin
  sm := TSheetModel(FM);
  list := LayoutChart(ReadChartData(sm.Book, sm.Sheet, d), d, ChartPx(d.W), ChartPx(d.H), @Measure);
  for i := 0 to High(list) do
  begin
    it := list[i];
    case it.Kind of
      dkRect:
        begin
          FPage.SetColor(Colour(it.Color, it.Alpha), False);
          Box(PX(it.X1), PY(it.Y1), PX(it.X2), PY(it.Y2), 'f');
        end;
      dkFrame:
        begin
          FPage.SetColor(Colour(it.Color, 255), True);
          Raw('0.5 w');
          Box(PX(it.X1), PY(it.Y1), PX(it.X2), PY(it.Y2), 'S');
        end;
      dkLine:
        begin
          FPage.SetColor(Colour(it.Color, 255), True);
          Raw(FormatFloat('0.###', Max(0.4, it.Width * (0.75 * FScale)), Dots) + ' w');
          Raw(At(PX(it.X1), PY(it.Y1)) + ' m ' + At(PX(it.X2), PY(it.Y2)) + ' l S');
        end;
      dkPoly:
        if Length(it.Pts) > 2 then
        begin
          FPage.SetColor(Colour(it.Color, it.Alpha), False);
          path := At(PX(it.Pts[0].X), PY(it.Pts[0].Y)) + ' m';
          for k := 1 to High(it.Pts) do path := path + ' ' + At(PX(it.Pts[k].X), PY(it.Pts[k].Y)) + ' l';
          Raw(path + ' h f');
        end;
      dkDot:
        begin
          FPage.SetColor(Colour(it.Color, 255), False);
          rad := it.X2;
          path := At(PX(it.X1 + rad), PY(it.Y1)) + ' m';
          for k := 1 to 11 do
          begin
            a := k * Pi / 6;
            path := path + ' ' + At(PX(it.X1 + rad * Cos(a)), PY(it.Y1 + rad * Sin(a))) + ' l';
          end;
          Raw(path + ' h f');
        end;
      dkText:
        begin
          f := Font('', it.Bold, False);
          size := Max(2, Round(it.Size * (0.75 * FScale)));
          FPage.SetFont(FPdf.AddFont(f.FileName, f.PostScriptName), size);
          FPage.SetColor(Colour(it.Color, 255), False);
          tx := f.TextWidth(it.Text, size) * 0.75;
          if it.Upright then
            FPage.WriteText(PX(it.X1) + size * 0.35, PY(it.Y1) + tx / 2, it.Text, 90)
          else
          begin
            case it.HAlign of
              0: tx := PX(it.X1) - tx / 2;
              1: tx := PX(it.X1) - tx;
            else
              tx := PX(it.X1);
            end;
            FPage.WriteText(tx, PY(it.Y1) + size * 0.35, it.Text);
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
    Raw('q ' + At(x0, y0) + ' m ' + At(x0 + w, y0) + ' l ' + At(x0 + w, y0 + h) + ' l ' + At(x0, y0 + h) + ' l h W n');
    DrawChart(d, x, y);
    Raw('Q');
  end;
end;

procedure TSheetPrinter.DrawPage(const pg: TPageInfo; no: Integer; const title: string);
var
  r, c: Integer;
  x, y, x0, totalW, totalH, w: Double;
  it: TFPFontCacheItem;
  s: string;
begin
  FPage := FPdf.Pages.AddPage;
  FPage.UnitOfMeasure := uomPixels;
  FPdf.Sections[0].AddPage(FPage);
  totalW := 0;
  for c := pg.C1 to pg.C2 do totalW := totalW + ColPt(c);
  totalH := 0;
  for r := pg.R1 to pg.R2 do totalH := totalH + RowPt(r);
  x0 := FMargin;
  y := FMargin;
  if FPs.Header <> '' then y := y + 14;
  { backgrounds, then the grid lines, then the text and the borders over them }
  for r := pg.R1 to pg.R2 do
  begin
    x := x0;
    for c := pg.C1 to pg.C2 do
    begin
      DrawCell(pg, r, c, x, y, 0);
      x := x + ColPt(c);
    end;
    y := y + RowPt(r);
  end;
  if FPs.Gridlines then
  begin
    FPage.SetColor($C8C8C8, True);
    y := FMargin;
    if FPs.Header <> '' then y := y + 14;
    for r := pg.R1 to pg.R2 do
    begin
      FPage.DrawLine(x0, y, x0 + totalW, y, 0.25);
      y := y + RowPt(r);
    end;
    FPage.DrawLine(x0, y, x0 + totalW, y, 0.25);
    x := x0;
    y := FMargin;
    if FPs.Header <> '' then y := y + 14;
    for c := pg.C1 to pg.C2 do
    begin
      FPage.DrawLine(x, y, x, y + totalH, 0.25);
      x := x + ColPt(c);
    end;
    FPage.DrawLine(x, y, x, y + totalH, 0.25);
  end;
  y := FMargin;
  if FPs.Header <> '' then y := y + 14;
  for r := pg.R1 to pg.R2 do
  begin
    x := x0;
    for c := pg.C1 to pg.C2 do
    begin
      DrawCell(pg, r, c, x, y, 1);
      x := x + ColPt(c);
    end;
    y := y + RowPt(r);
  end;
  y := FMargin;
  if FPs.Header <> '' then y := y + 14;
  DrawCharts(pg, x0, y, totalW, totalH);
  { header and footer, centred }
  it := Font('', False, False);
  FPage.SetFont(FPdf.AddFont(it.FileName, it.PostScriptName), 9);
  FPage.SetColor($555555, False);
  if FPs.Header <> '' then
  begin
    s := Expand(FPs.Header, title, no);
    w := it.TextWidth(s, 9) * 0.75;
    FPage.WriteText((FPageW - w) / 2, FMargin * 0.6 + 9, s);
  end;
  if FPs.Footer <> '' then
  begin
    s := Expand(FPs.Footer, title, no);
    w := it.TextWidth(s, 9) * 0.75;
    FPage.WriteText((FPageW - w) / 2, FPageH - FMargin * 0.6, s);
  end;
end;

procedure TSheetPrinter.Save(const title, fileName: string);
var
  i: Integer;
  pp: TPDFPaper;
  fs: TFileStream;
begin
  FPdf.Free;
  FPdf := TPDFDocument.Create(nil);
  FPdf.Options := [poPageOriginAtTop, poCompressText, poCompressFonts, poSubsetFont];
  FPdf.Infos.Producer := 'mkcalc';
  FPdf.Infos.Title := title;
  FPdf.Infos.CreationDate := Now;
  FPdf.StartDocument;
  FPdf.Sections.AddSection;
  for i := 0 to High(FPages) do
  begin
    DrawPage(FPages[i], i + 1, title);
    pp.W := Round(FPageW);
    pp.H := Round(FPageH);
    FillChar(pp.Printable, SizeOf(pp.Printable), 0);
    FPage.Paper := pp;
  end;
  fs := TFileStream.Create(fileName, fmCreate);
  try
    FPdf.SaveToStream(fs);
  finally
    fs.Free;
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

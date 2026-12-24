unit uSheetModel;
{$mode objfpc}{$H+}
{ mkcalc: a sheet of mksheet shown by the grid of mkgui.  The grid counts from 0, the sheet from 1. }

interface

uses
  Classes, SysUtils, Types, Graphics, Forms, BGRABitmap, BGRABitmapTypes, uGrid, uSheet, uWorkbook, uCalc, uStyles, uCondFmt;

type
  { an entry that breaks a validation rule: True lets it through (a warning the user goes on from) }
  TValidateEvent = function(const Rule: TValRule; const Msg: string): Boolean of object;

  TSheetCellNotify = procedure(r, c: Integer) of object;

  TButtonClick = procedure(Sender: TObject; index: Integer) of object;

  TSheetModel = class(TGridModel)
  private
    FSheet: TSheet;
    FCalc: TCalc;
    FCondCache: TCondCache;
    FOnEdited: TNotifyEvent;
    FOnFigure: TSheetCellNotify;
    FOnBefore: TNotifyEvent;
    FOnValidate: TValidateEvent;
    FOnArrayPart: TNotifyEvent;
    FOnBeforeObject: TNotifyEvent;
    FOnButton: TButtonClick;
    FOnSlicer: TButtonClick;
    FScroll: TStringList;             { how far each slicer's list is scrolled, by its name }
    FMulti: TStringList;              { the slicers where a click adds and removes, by name }
    FOnRefused: TNotifyEvent;
    FOnFolded: TNotifyEvent;
  public
    ShowFormulas: Boolean;            { View > Show Formulas }
    Spill: Boolean;                   { View > Spill Array Results }
  public
    Book: TWorkbook;               { charts may show the cells of other sheets }
    EditedR, EditedC: Integer;     { the cell last typed into (from 0) }
    ActiveR, ActiveC: Integer;     { the cell with the cursor: a list rule shows its drop-down button there }
    property OnArrayPart: TNotifyEvent read FOnArrayPart write FOnArrayPart; { typing over one cell of an array block was refused }
    property OnValidate: TValidateEvent read FOnValidate write FOnValidate;
    constructor Create(ASheet: TSheet; ACalc: TCalc);
    destructor Destroy; override;
    property Sheet: TSheet read FSheet;
    property OnBeforeEdit: TNotifyEvent read FOnBefore write FOnBefore;     { before the user's text is put into a cell: the program remembers the cell for undo }
    property OnEdited: TNotifyEvent read FOnEdited write FOnEdited;     { the user typed a value into a cell }
    property OnFigureEntered: TSheetCellNotify read FOnFigure write FOnFigure;   { a date or other formatted value was typed into a cell }
    property OnFolded: TNotifyEvent read FOnFolded write FOnFolded;         { a group was folded or opened in the headings }
    property OnRefused: TNotifyEvent read FOnRefused write FOnRefused;      { a locked cell of a protected sheet }
    property OnBeforeObject: TNotifyEvent read FOnBeforeObject write FOnBeforeObject;   { before a chart is moved or sized }
    property OnButton: TButtonClick read FOnButton write FOnButton;
    property OnSlicer: TButtonClick read FOnSlicer write FOnSlicer;
    { the slicer that object i is, or -1 }
    function SlicerOf(i: Integer): Integer;
    procedure DrawSlicer(k: Integer; B: TBGRABitmap; const rc: TRect; scale: Double);
    { what a click at ClickX, ClickY does to slicer k.  True when the choice is to change: chosen holds it.  extra:
      the key that adds and removes is held }
    function SlicerClicked(k: Integer; extra: Boolean; chosen: TStrings): Boolean;
    { the last row and column (from 0) that a chart covers; False when there is no chart }
    function ChartExtent(out lastRow, lastCol: Integer): Boolean;
    function ObjectCount: Integer; override;
    procedure ObjectPlace(i: Integer; out r, c, dx, dy, w, h: Integer); override;
    procedure SetObjectPlace(i, r, c, dx, dy, w, h: Integer); override;
    procedure DrawObject(i: Integer; B: TBGRABitmap; const rc: TRect; scale: Double); override;
    function RowCount: Integer; override;
    function ColCount: Integer; override;
    function CellText(r, c: Integer): string; override;
    function CellIsFigure(r, c: Integer): Boolean; override;
    function CellShorter(r, c, step: Integer): string; override;
    procedure CellStyle(r, c: Integer; var st: TGridCellStyle); override;
    { the values and look of a sparkline }
    function ObjectClick(i: Integer): Boolean; override;
    { the button that object i is, or -1 }
    function ButtonOf(i: Integer): Integer;
    procedure DrawControl(k: Integer; B: TBGRABitmap; const rc: TRect; scale: Double);
    function ClickedValue(k: Integer; out value: Integer): Boolean;
    { the parts of a text that was formatted in parts }
    procedure RichInto(r, c: Integer; var st: TGridCellStyle);
    procedure SparkInto(const d: TSparkline; var st: TGridCellStyle);
    procedure BeginPaint; override;
    function CellIsEmpty(r, c: Integer): Boolean; override;
    function CellButton(r, c: Integer): Integer; override;
    function CellNote(r, c: Integer): string; override;
    function CellPrompt(r, c: Integer; out title, text: string): Boolean; override;
    function MergeAt(r, c: Integer; out r1, c1, r2, c2: Integer): Boolean; override;
    function ColWidth(c: Integer): Integer; override;
    function RowHeight(r: Integer): Integer; override;
    function FrozenRows: Integer; override;
    function FrozenCols: Integer; override;
    function SplitRows: Integer; override;
    function SplitCols: Integer; override;
    procedure SetSplit(rows, cols: Integer); override;
    procedure UsedExtent(out lastRow, lastCol: Integer); override;
    function ShowLines: Boolean; override;
    function Grouped(isRow: Boolean): Boolean; override;
    function GroupMark(isRow: Boolean; i: Integer; out mark: Integer): Integer; override;
    procedure ToggleGroup(isRow: Boolean; i: Integer); override;
    function CanEdit(r, c: Integer): Boolean; override;
    function EditText(r, c: Integer): string; override;
    function SetCellText(r, c: Integer; const text: string): Boolean; override;
    procedure SetColWidth(c, w: Integer); override;
    procedure SetRowHeight(r, h: Integer); override;
  end;

{ the cell's text for editing: a formula as it is, a label without its mark }
function EditTextOf(sh: TSheet; r, c: Integer): string;

implementation

uses uSlicer, uControls, uArray, uTable, uFilter, uEditOps, Math, uLimits, uFormula, uCsv, uValidate, uTheme, uPictures, uChartPaint, uNumFmt, uProtect;

function EditTextOf(sh: TSheet; r, c: Integer): string;
var
  cell: TCell;
  d: Double;
begin
  Result := '';
  cell := sh.Find(r, c);
  if cell = nil then Exit;
  if cell.Formula <> nil then Exit(cell.Raw);
  if IsNumberLiteral(cell.Raw, d) then Exit(cell.Raw);
  if (cell.Raw <> '') and (cell.Raw[1] in LabelPrefixes) then Exit(Copy(cell.Raw, 2, MaxInt));
  Result := cell.Raw;
end;

destructor TSheetModel.Destroy;
begin
  FCondCache.Free;
  FScroll.Free;
  FMulti.Free;
  inherited;
end;

constructor TSheetModel.Create(ASheet: TSheet; ACalc: TCalc);
begin
  inherited Create;
  FScroll := TStringList.Create;
  FMulti := TStringList.Create;
  ActiveR := -1;
  ActiveC := -1;
  FSheet := ASheet;
  FCalc := ACalc;
  FCondCache := TCondCache.Create;
end;

function TSheetModel.ChartExtent(out lastRow, lastCol: Integer): Boolean;
var
  i, r, c: Integer;
  d: TChartDef;
  x, y: Double;
begin
  Result := FSheet.Layout.ChartCount > 0;
  lastRow := 0;
  lastCol := 0;
  for i := 0 to FSheet.Layout.ChartCount - 1 do
  begin
    d := FSheet.Layout.Chart(i);
    c := d.Col - 1;
    x := ChartPx(d.DX + d.W);
    while (c < ColCount - 1) and (x > ColWidth(c)) do begin x := x - ColWidth(c); Inc(c); end;
    r := d.Row - 1;
    y := ChartPx(d.DY + d.H);
    while (r < RowCount - 1) and (y > RowHeight(r)) do begin y := y - RowHeight(r); Inc(r); end;
    lastRow := Max(lastRow, r);
    lastCol := Max(lastCol, c);
  end;
end;

{ charts: the sheet keeps points, the grid pixels at 96 dpi }
function TSheetModel.ObjectCount: Integer;
begin
  { the charts, then the pictures, then the buttons, then the slicers }
  Result := FSheet.Layout.ChartCount + PictureCount(FSheet.Layout) + Length(FSheet.Layout.ButtonList) +
    Length(FSheet.Layout.SlicerList);
end;

function TSheetModel.ButtonOf(i: Integer): Integer;
begin
  Result := i - FSheet.Layout.ChartCount - PictureCount(FSheet.Layout);
  if (Result < 0) or (Result >= Length(FSheet.Layout.ButtonList)) then Result := -1;
end;

function TSheetModel.SlicerOf(i: Integer): Integer;
begin
  Result := i - FSheet.Layout.ChartCount - PictureCount(FSheet.Layout) - Length(FSheet.Layout.ButtonList);
  if (Result < 0) or (Result >= Length(FSheet.Layout.SlicerList)) then Result := -1;
end;

const
  { of a slicer, at 96 dpi }
  SlicerHead = 28;
  SlicerRow = 25;

procedure TSheetModel.DrawSlicer(k: Integer; B: TBGRABitmap; const rc: TRect; scale: Double);
var
  s: TSlicer;
  items: TStringList;
  i, top, shown, y, cols, wide, col: Integer;
  ts: TTextStyle;
  box: TRect;
  edge, ink, head: TBGRAPixel;
  multi, filtering: Boolean;

  function P(v: Integer): Integer;
  begin
    Result := Round(v * scale);
  end;

  procedure Text_(const t: string; const r: TRect; colour: TBGRAPixel);
  begin
    B.ClipRect := r;
    B.TextRect(r, r.Left, r.Top, t, ts, colour);
    B.NoClip;
  end;

begin
  s := FSheet.Layout.SlicerList[k];
  edge := BGRA(185, 185, 185);
  ink := BGRA(34, 34, 34);
  head := BGRA(61, 90, 138);
  B.FontName := Screen.SystemFont.Name;
  if (B.FontName = '') or (B.FontName = 'default') then B.FontName := 'Sans';
  B.FontHeight := Round(13 * scale);
  B.FontStyle := [];
  ts := Default(TTextStyle);
  ts.Layout := tlCenter;
  ts.Clipping := True;
  B.FillRect(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRAWhite, dmSet);
  B.Rectangle(rc.Left, rc.Top, rc.Right, rc.Bottom, edge, dmSet);
  items := TStringList.Create;
  try
    if not SlicerItems(Book, s, items) then
    begin
      Text_('(what it filtered is gone)', Rect(rc.Left + P(6), rc.Top, rc.Right, rc.Bottom), ink);
      exit;
    end;
    multi := FMulti.IndexOf(s.Name) >= 0;
    filtering := False;
    for i := 0 to items.Count - 1 do filtering := filtering or (items.Objects[i] = nil);
    Text_(s.Caption, Rect(rc.Left + P(8), rc.Top + 1, rc.Right - P(52), rc.Top + P(SlicerHead)), head);
    { "several at once": two ticked lines }
    box := Rect(rc.Right - P(48), rc.Top + P(4), rc.Right - P(28), rc.Top + P(24));
    if multi then B.FillRect(box.Left, box.Top, box.Right, box.Bottom, BGRA(207, 227, 247), dmSet);
    for i := 0 to 1 do
    begin
      y := box.Top + P(6) + i * P(8);
      B.DrawPolyLineAntialias([PointF(box.Left + P(3), y), PointF(box.Left + P(5), y + P(2)), PointF(box.Left + P(8), y - P(2))], ink, 1.4 * scale);
      B.DrawLineAntialias(box.Left + P(10), y, box.Left + P(17), y, ink, 1.4 * scale);
    end;
    { "show all": a funnel with a cross, plain while nothing is left out }
    box := Rect(rc.Right - P(24), rc.Top + P(4), rc.Right - P(4), rc.Top + P(24));
    if filtering then edge := ink;
    B.DrawPolygonAntialias([PointF(box.Left + P(2), box.Top + P(4)), PointF(box.Left + P(13), box.Top + P(4)),
      PointF(box.Left + P(9), box.Top + P(9)), PointF(box.Left + P(9), box.Top + P(16)), PointF(box.Left + P(6), box.Top + P(13)),
      PointF(box.Left + P(6), box.Top + P(9))], edge, 1.3 * scale);
    if filtering then
    begin
      B.DrawLineAntialias(box.Left + P(12), box.Top + P(11), box.Left + P(18), box.Top + P(17), BGRA(155, 61, 61), 1.6 * scale);
      B.DrawLineAntialias(box.Left + P(18), box.Top + P(11), box.Left + P(12), box.Top + P(17), BGRA(155, 61, 61), 1.6 * scale);
    end;
    edge := BGRA(185, 185, 185);
    cols := Max(1, s.Columns);
    wide := (rc.Right - rc.Left - P(8)) div cols;
    shown := Max(1, (rc.Bottom - rc.Top - P(SlicerHead) - P(4)) div P(SlicerRow));
    { too many for the frame: the last line holds the arrows }
    if items.Count > shown * cols then shown := Max(1, shown - 1);
    top := EnsureRange(StrToIntDef(FScroll.Values[s.Name], 0), 0, Max(0, (items.Count + cols - 1) div cols - shown));
    for i := top * cols to Min(items.Count, (top + shown) * cols) - 1 do
    begin
      col := i mod cols;
      y := rc.Top + P(SlicerHead) + (i div cols - top) * P(SlicerRow);
      box := Rect(rc.Left + P(5) + col * wide, y, rc.Left + P(5) + (col + 1) * wide - P(3), y + P(SlicerRow) - P(3));
      if items.Objects[i] <> nil then B.FillRect(box.Left, box.Top, box.Right, box.Bottom, BGRA(207, 227, 247), dmSet);
      B.Rectangle(box.Left, box.Top, box.Right, box.Bottom, edge, dmSet);
      Inc(box.Left, P(6));
      if items[i] = '' then Text_('(blank)', box, ink) else Text_(items[i], box, ink);
    end;
    if items.Count > shown * cols then
    begin
      y := rc.Top + P(SlicerHead) + shown * P(SlicerRow) + P(8);
      i := (rc.Left + rc.Right) div 2;
      B.FillPolyAntialias([PointF(i - P(30), y + P(4)), PointF(i - P(20), y + P(4)), PointF(i - P(25), y - P(2))], ink);
      B.FillPolyAntialias([PointF(i + P(20), y - P(2)), PointF(i + P(30), y - P(2)), PointF(i + P(25), y + P(4))], ink);
    end;
  finally
    items.Free;
  end;
end;

function TSheetModel.SlicerClicked(k: Integer; extra: Boolean; chosen: TStrings): Boolean;
var
  s: TSlicer;
  items: TStringList;
  i, at_, shown, top, cols, wide, row, col, count: Integer;
begin
  Result := False;
  chosen.Clear;
  s := FSheet.Layout.SlicerList[k];
  items := TStringList.Create;
  try
    if not SlicerItems(Book, s, items) then exit;
    if ClickY < S_(SlicerHead) then
    begin
      if ClickX >= ClickW - S_(26) then
      begin
        { show all }
        for i := 0 to items.Count - 1 do
        begin
          chosen.Add(items[i]);
          Result := Result or (items.Objects[i] = nil);
        end;
      end
      else if ClickX >= ClickW - S_(50) then
      begin
        i := FMulti.IndexOf(s.Name);
        if i >= 0 then FMulti.Delete(i) else FMulti.Add(s.Name);
        Changed;
      end;
      exit;
    end;
    cols := Max(1, s.Columns);
    wide := Max(1, (ClickW - S_(8)) div cols);
    shown := Max(1, (ClickH - S_(SlicerHead) - S_(4)) div S_(SlicerRow));
    count := items.Count;
    if count > shown * cols then shown := Max(1, shown - 1);
    top := EnsureRange(StrToIntDef(FScroll.Values[s.Name], 0), 0, Max(0, (count + cols - 1) div cols - shown));
    row := (ClickY - S_(SlicerHead)) div S_(SlicerRow);
    if row >= shown then
    begin
      if count <= shown * cols then exit;
      if ClickX < ClickW div 2 then top := Max(0, top - shown)
      else top := Min((count + cols - 1) div cols - shown, top + shown);
      FScroll.Values[s.Name] := IntToStr(top);
      Changed;
      exit;
    end;
    col := Min(cols - 1, Max(0, ClickX - S_(5)) div wide);
    at_ := (top + row) * cols + col;
    if at_ >= count then exit;
    if extra or (FMulti.IndexOf(s.Name) >= 0) then
    begin
      { in or out }
      for i := 0 to count - 1 do
        if (items.Objects[i] <> nil) <> (i = at_) then chosen.Add(items[i]);
    end
    else chosen.Add(items[at_]);
    Result := chosen.Count > 0;
  finally
    items.Free;
  end;
end;

function TSheetModel.ObjectClick(i: Integer): Boolean;
begin
  if SlicerOf(i) >= 0 then
  begin
    { its caption is the place to take hold of it }
    Result := Assigned(FOnSlicer) and not ((ClickY < S_(SlicerHead)) and (ClickX < ClickW - S_(50)));
    if Result then FOnSlicer(Self, SlicerOf(i));
    exit;
  end;
  Result := (ButtonOf(i) >= 0) and Assigned(FOnButton);
  { a group box and a label do nothing by themselves: a click selects them }
  if Result then
    with FSheet.Layout.ButtonList[ButtonOf(i)] do
      Result := not (Kind in [ctGroup, ctLabel]) or (Macro <> '');
  if Result then FOnButton(Self, ButtonOf(i));
end;

procedure TSheetModel.ObjectPlace(i: Integer; out r, c, dx, dy, w, h: Integer);
var
  d: TChartDef;
  row, col: Integer;
  px, py, pw, ph: Double;
  b: TFormButton;
  sl: TSlicer;
  k: Integer;
begin
  if SlicerOf(i) >= 0 then
  begin
    sl := FSheet.Layout.SlicerList[SlicerOf(i)];
    r := sl.R1 - 1;
    c := sl.C1 - 1;
    dx := sl.DX1;
    dy := sl.DY1;
    w := sl.DX2 - sl.DX1;
    for k := sl.C1 to sl.C2 - 1 do Inc(w, ColWidth(k - 1));
    h := sl.DY2 - sl.DY1;
    for k := sl.R1 to sl.R2 - 1 do Inc(h, RowHeight(k - 1));
    exit;
  end;
  if ButtonOf(i) >= 0 then
  begin
    b := FSheet.Layout.ButtonList[ButtonOf(i)];
    r := b.R1 - 1;
    c := b.C1 - 1;
    dx := b.DX1;
    dy := b.DY1;
    w := b.DX2 - b.DX1;
    for k := b.C1 to b.C2 - 1 do Inc(w, ColWidth(k - 1));
    h := b.DY2 - b.DY1;
    for k := b.R1 to b.R2 - 1 do Inc(h, RowHeight(k - 1));
    exit;
  end;
  if i >= FSheet.Layout.ChartCount then
  begin
    PicturePlace(FSheet.Layout, FSheet.Layout.Kept[PictureIndex(FSheet.Layout, i - FSheet.Layout.ChartCount)], row, col, px, py, pw, ph);
    r := row - 1;
    c := col - 1;
    dx := Round(ChartPx(px)); dy := Round(ChartPx(py));
    w := Round(ChartPx(pw)); h := Round(ChartPx(ph));
    exit;
  end;
  d := FSheet.Layout.Chart(i);
  r := d.Row - 1;
  c := d.Col - 1;
  dx := Round(ChartPx(d.DX));
  dy := Round(ChartPx(d.DY));
  w := Round(ChartPx(d.W));
  h := Round(ChartPx(d.H));
end;

procedure TSheetModel.SetObjectPlace(i, r, c, dx, dy, w, h: Integer);
var
  d: TChartDef;
  list: TFormButtonArray;
  b: TFormButton;
  k, left: Integer;
  sl: TSlicer;
  slicers: TSlicerArray;
begin
  if Assigned(FOnBeforeObject) then FOnBeforeObject(Self);
  k := SlicerOf(i);
  if k >= 0 then
  begin
    slicers := FSheet.Layout.SlicerList;
    sl := slicers[k];
    { (not "with": the slicer has a RowHeight of its own) }
    sl.R1 := r + 1; sl.C1 := c + 1; sl.DX1 := dx; sl.DY1 := dy;
    sl.C2 := sl.C1;
    left := dx + w;
    while (sl.C2 < MaxCol) and (left >= ColWidth(sl.C2 - 1)) do begin Dec(left, ColWidth(sl.C2 - 1)); Inc(sl.C2); end;
    sl.DX2 := left;
    sl.R2 := sl.R1;
    left := dy + h;
    while (sl.R2 < MaxRow) and (left >= RowHeight(sl.R2 - 1)) do begin Dec(left, RowHeight(sl.R2 - 1)); Inc(sl.R2); end;
    sl.DY2 := left;
    slicers[k] := sl;
    FSheet.Layout.SetSlicerList(slicers);
    Changed;
    if Assigned(FOnEdited) then FOnEdited(Self);
    exit;
  end;
  k := ButtonOf(i);
  if k >= 0 then
  begin
    list := FSheet.Layout.ButtonList;
    b := list[k];
    b.R1 := r + 1; b.C1 := c + 1; b.DX1 := dx; b.DY1 := dy;
    b.C2 := b.C1;
    left := dx + w;
    while (b.C2 < MaxCol) and (left >= ColWidth(b.C2 - 1)) do begin Dec(left, ColWidth(b.C2 - 1)); Inc(b.C2); end;
    b.DX2 := left;
    b.R2 := b.R1;
    left := dy + h;
    while (b.R2 < MaxRow) and (left >= RowHeight(b.R2 - 1)) do begin Dec(left, RowHeight(b.R2 - 1)); Inc(b.R2); end;
    b.DY2 := left;
    list[k] := b;
    FSheet.Layout.SetButtonList(list);
    Changed;
    if Assigned(FOnEdited) then FOnEdited(Self);
    exit;
  end;
  if i >= FSheet.Layout.ChartCount then
  begin
    SetPicturePlace(FSheet.Layout.Kept[PictureIndex(FSheet.Layout, i - FSheet.Layout.ChartCount)], r + 1, c + 1,
      dx * 72 / 96, dy * 72 / 96, w * 72 / 96, h * 72 / 96);
    Changed;
    if Assigned(FOnEdited) then FOnEdited(Self);
    exit;
  end;
  d := FSheet.Layout.Chart(i);
  d.Row := r + 1;
  d.Col := c + 1;
  d.DX := dx * 72 / 96;
  d.DY := dy * 72 / 96;
  d.W := w * 72 / 96;
  d.H := h * 72 / 96;
  FSheet.Layout.SetChart(i, d);
  Changed;
  if Assigned(FOnEdited) then FOnEdited(Self);
end;

{ the first entry a list box shows: the chosen one is in view }
function ListTop(value, count, shown: Integer): Integer;
begin
  Result := Max(0, Min(value - shown, count - shown));
end;

{ a form control as it is drawn }
procedure TSheetModel.DrawControl(k: Integer; B: TBGRABitmap; const rc: TRect; scale: Double);
var
  list: TFormButtonArray;
  c: TFormButton;
  value, i, h, top, shown, side, y, len, at_: Integer;
  items: TStringList;
  ts: TTextStyle;
  box: TRect;
  edge, ink, face: TBGRAPixel;

  function P(v: Integer): Integer;
  begin
    Result := Round(v * scale);
  end;

  procedure Text_(const s: string; const r: TRect; align: TAlignment; colour: TBGRAPixel);
  begin
    ts.Alignment := align;
    B.ClipRect := r;
    B.TextRect(r, r.Left, r.Top, s, ts, colour);
    B.NoClip;
  end;

  { a small triangle pointing 0 up, 1 down, 2 left, 3 right in the middle of r }
  procedure Arrow(const r: TRect; way: Integer);
  var
    cx, cy, d: Single;
  begin
    cx := (r.Left + r.Right) / 2;
    cy := (r.Top + r.Bottom) / 2;
    d := 4 * scale;
    case way of
      0: B.FillPolyAntialias([PointF(cx - d, cy + d / 2), PointF(cx + d, cy + d / 2), PointF(cx, cy - d / 2)], ink);
      1: B.FillPolyAntialias([PointF(cx - d, cy - d / 2), PointF(cx + d, cy - d / 2), PointF(cx, cy + d / 2)], ink);
      2: B.FillPolyAntialias([PointF(cx + d / 2, cy - d), PointF(cx + d / 2, cy + d), PointF(cx - d / 2, cy)], ink);
      3: B.FillPolyAntialias([PointF(cx - d / 2, cy - d), PointF(cx - d / 2, cy + d), PointF(cx + d / 2, cy)], ink);
    end;
  end;

  procedure Key(const r: TRect; way: Integer);
  begin
    B.FillRect(r.Left, r.Top, r.Right, r.Bottom, face, dmSet);
    B.Rectangle(r.Left, r.Top, r.Right, r.Bottom, edge, dmSet);
    Arrow(r, way);
  end;

begin
  list := FSheet.Layout.ButtonList;
  c := list[k];
  edge := BGRA(150, 150, 150);
  ink := BGRA(34, 34, 34);
  face := BGRA(228, 228, 228);
  B.FontName := Screen.SystemFont.Name;
  if (B.FontName = '') or (B.FontName = 'default') then B.FontName := 'Sans';
  B.FontHeight := Round(13 * scale);
  B.FontStyle := [];
  ts := Default(TTextStyle);
  ts.Layout := tlCenter;
  ts.Clipping := True;
  value := ControlValue(FSheet, FCalc, list, k);
  h := rc.Bottom - rc.Top;
  case c.Kind of
    ctCheck, ctOption:
      begin
        y := (rc.Top + rc.Bottom) div 2;
        box := Rect(rc.Left + P(2), y - P(7), rc.Left + P(16), y + P(7));
        if c.Kind = ctCheck then
        begin
          B.FillRect(box.Left, box.Top, box.Right, box.Bottom, BGRAWhite, dmSet);
          B.Rectangle(box.Left, box.Top, box.Right, box.Bottom, edge, dmSet);
          if value = 1 then
            B.DrawPolyLineAntialias([PointF(box.Left + P(3), y), PointF(box.Left + P(6), y + P(3)), PointF(box.Right - P(3), y - P(4))], ink, 2 * scale)
          else if value = 2 then B.FillRect(box.Left + P(3), box.Top + P(3), box.Right - P(3), box.Bottom - P(3), edge, dmSet);
        end
        else
        begin
          B.FillEllipseAntialias(box.Left + P(7), y, P(7), P(7), BGRAWhite);
          B.EllipseAntialias(box.Left + P(7), y, P(7), P(7), edge, scale);
          if value = 1 then B.FillEllipseAntialias(box.Left + P(7), y, P(4), P(4), ink);
        end;
        Text_(c.Caption, Rect(box.Right + P(5), rc.Top, rc.Right, rc.Bottom), taLeftJustify, ink);
      end;
    ctGroup:
      begin
        y := rc.Top + P(8);
        B.Rectangle(rc.Left, y, rc.Right, rc.Bottom, edge, dmSet);
        len := B.TextSize(c.Caption).cx;
        if c.Caption <> '' then
        begin
          B.FillRect(rc.Left + P(8), rc.Top, rc.Left + P(16) + len, rc.Top + P(17), BGRAWhite, dmSet);
          Text_(c.Caption, Rect(rc.Left + P(12), rc.Top, rc.Right, rc.Top + P(17)), taLeftJustify, ink);
        end;
      end;
    ctLabel: Text_(c.Caption, rc, taLeftJustify, ink);
    ctDrop, ctList:
      begin
        items := TStringList.Create;
        try
          ControlItems(FSheet, FCalc, c, items);
          B.FillRect(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRAWhite, dmSet);
          B.Rectangle(rc.Left, rc.Top, rc.Right, rc.Bottom, edge, dmSet);
          side := P(18);
          if c.Kind = ctDrop then
          begin
            if (value >= 1) and (value <= items.Count) then
              Text_(items[value - 1], Rect(rc.Left + P(5), rc.Top, rc.Right - side, rc.Bottom), taLeftJustify, ink);
            Key(Rect(rc.Right - side, rc.Top, rc.Right, rc.Bottom), 1);
          end
          else
          begin
            shown := Max(1, h div P(18));
            top := ListTop(value, items.Count, shown);
            if items.Count <= shown then side := 0;
            for i := top to Min(items.Count, top + shown) - 1 do
            begin
              box := Rect(rc.Left + 1, rc.Top + 1 + (i - top) * P(18), rc.Right - side - 1, rc.Top + 1 + (i - top + 1) * P(18));
              box.Bottom := Min(box.Bottom, rc.Bottom - 1);
              if i = value - 1 then B.FillRect(box.Left, box.Top, box.Right, box.Bottom, BGRA(0, 120, 212), dmSet);
              Inc(box.Left, P(4));
              if i = value - 1 then Text_(items[i], box, taLeftJustify, BGRAWhite) else Text_(items[i], box, taLeftJustify, ink);
            end;
            if side > 0 then
            begin
              Key(Rect(rc.Right - side, rc.Top, rc.Right, rc.Top + h div 2), 0);
              Key(Rect(rc.Right - side, rc.Top + h div 2, rc.Right, rc.Bottom), 1);
            end;
          end;
        finally
          items.Free;
        end;
      end;
    ctSpin:
      if rc.Right - rc.Left <= h then
      begin
        Key(Rect(rc.Left, rc.Top, rc.Right, rc.Top + h div 2), 0);
        Key(Rect(rc.Left, rc.Top + h div 2, rc.Right, rc.Bottom), 1);
      end
      else
      begin
        Key(Rect(rc.Left, rc.Top, (rc.Left + rc.Right) div 2, rc.Bottom), 2);
        Key(Rect((rc.Left + rc.Right) div 2, rc.Top, rc.Right, rc.Bottom), 3);
      end;
    ctScroll:
      begin
        B.FillRect(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRA(244, 244, 244), dmSet);
        B.Rectangle(rc.Left, rc.Top, rc.Right, rc.Bottom, edge, dmSet);
        if rc.Right - rc.Left > h then
        begin
          side := h;
          Key(Rect(rc.Left, rc.Top, rc.Left + side, rc.Bottom), 2);
          Key(Rect(rc.Right - side, rc.Top, rc.Right, rc.Bottom), 3);
          len := rc.Right - rc.Left - 3 * side;
          at_ := rc.Left + side + Round(len * (Max(c.Min, Min(c.Max, value)) - c.Min) / Max(1, c.Max - c.Min));
          if len >= 0 then B.FillRect(at_ + 1, rc.Top + 2, at_ + side - 1, rc.Bottom - 2, BGRA(176, 176, 176), dmSet);
        end
        else
        begin
          side := rc.Right - rc.Left;
          Key(Rect(rc.Left, rc.Top, rc.Right, rc.Top + side), 0);
          Key(Rect(rc.Left, rc.Bottom - side, rc.Right, rc.Bottom), 1);
          len := h - 3 * side;
          at_ := rc.Top + side + Round(len * (Max(c.Min, Min(c.Max, value)) - c.Min) / Max(1, c.Max - c.Min));
          if len >= 0 then B.FillRect(rc.Left + 2, at_ + 1, rc.Right - 2, at_ + side - 1, BGRA(176, 176, 176), dmSet);
        end;
      end;
  end;
end;

{ what a click at ClickX, ClickY makes control k's value; False when it changes nothing by itself (a drop-down
  list, whose entry is chosen from a menu) }
function TSheetModel.ClickedValue(k: Integer; out value: Integer): Boolean;
var
  list: TFormButtonArray;
  c: TFormButton;
  cur, shown, along, len, side, thumb, count: Integer;
  across: Boolean;
  items: TStringList;
begin
  list := FSheet.Layout.ButtonList;
  c := list[k];
  cur := ControlValue(FSheet, FCalc, list, k);
  value := cur;
  Result := True;
  across := ClickW > ClickH;
  if across then begin along := ClickX; len := ClickW; side := ClickH; end
  else begin along := ClickY; len := ClickH; side := ClickW; end;
  case c.Kind of
    ctCheck: value := Ord(cur <> 1);
    ctOption: value := 1;
    ctSpin:
      { up and right are more }
      if (along * 2 < len) = across then value := cur - c.Step else value := cur + c.Step;
    ctScroll:
      begin
        thumb := side + Round((len - 3 * side) * (Max(c.Min, Min(c.Max, cur)) - c.Min) / Max(1, c.Max - c.Min));
        if along < side then value := cur - c.Step
        else if along >= len - side then value := cur + c.Step
        else if along < thumb then value := cur - c.Page
        else if along >= thumb + side then value := cur + c.Page;
      end;
    ctList:
      begin
        items := TStringList.Create;
        try
          ControlItems(FSheet, FCalc, c, items);
          count := items.Count;
        finally
          items.Free;
        end;
        { (at the screen's scale, as it was drawn) }
        shown := Max(1, ClickH div S_(18));
        if (count > shown) and (ClickX >= ClickW - S_(18)) then
        begin
          if ClickY * 2 < ClickH then value := Max(1, cur - 1) else value := Min(count, cur + 1);
        end
        else
        begin
          along := ListTop(cur, count, shown) + (ClickY - 1) div S_(18);
          if along < count then value := along + 1;
        end;
      end;
  else
    Result := False;
  end;
end;

procedure TSheetModel.DrawObject(i: Integer; B: TBGRABitmap; const rc: TRect; scale: Double);
var
  ts: TTextStyle;
begin
  if SlicerOf(i) >= 0 then
  begin
    DrawSlicer(SlicerOf(i), B, rc, scale);
    exit;
  end;
  if (ButtonOf(i) >= 0) and (FSheet.Layout.ButtonList[ButtonOf(i)].Kind <> ctButton) then
  begin
    DrawControl(ButtonOf(i), B, rc, scale);
    exit;
  end;
  if ButtonOf(i) >= 0 then
  begin
    B.FillRect(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRA(228, 228, 228), dmSet);
    B.Rectangle(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRA(150, 150, 150), dmSet);
    B.FontName := Screen.SystemFont.Name;
    if (B.FontName = '') or (B.FontName = 'default') then B.FontName := 'Sans';
    B.FontHeight := Round(13 * scale);
    ts := Default(TTextStyle);
    ts.Alignment := taCenter;
    ts.Layout := tlCenter;
    ts.Wordbreak := True;
    ts.Clipping := False;
    B.TextRect(rc, rc.Left, rc.Top, FSheet.Layout.ButtonList[ButtonOf(i)].Caption, ts, BGRA(34, 34, 34));
    exit;
  end;
  if i >= FSheet.Layout.ChartCount then
    PaintPicture(B, rc, PictureData(FSheet.Layout.Kept[PictureIndex(FSheet.Layout, i - FSheet.Layout.ChartCount)]))
  else
    PaintChart(B, rc, scale, Book, FSheet, FSheet.Layout.Chart(i));
end;

function TSheetModel.RowCount: Integer;
begin
  Result := MaxRow;
end;

function TSheetModel.ColCount: Integer;
begin
  Result := MaxCol;
end;

function FigureOf(sh: TSheet; r, c: Integer; out d: Double): Boolean; forward;

function TSheetModel.CellText(r, c: Integer): string;
var
  cell: TCell;
  d: Double;
begin
  if ShowFormulas then
  begin
    cell := FSheet.Find(r + 1, c + 1);
    if (cell <> nil) and (cell.Formula <> nil) then Exit(EditText(r, c));
  end;
  if FSheet.Layout.HideZeros and FigureOf(FSheet, r + 1, c + 1, d) and (d = 0) then Exit('');
  Result := uCsv.CellText(FSheet, r + 1, c + 1, True);
end;

{ the number in a cell, typed or worked out }
function FigureOf(sh: TSheet; r, c: Integer; out d: Double): Boolean;
var
  cell: TCell;
begin
  Result := False;
  d := 0;
  cell := sh.Find(r, c);
  if cell = nil then Exit;
  if cell.Formula = nil then Exit(IsNumberLiteral(cell.Raw, d));
  Result := (cell.Val.Kind = vkNum) and not cell.Val.IsBool;
  if Result then d := cell.Val.Num;
end;

function TSheetModel.CellIsFigure(r, c: Integer): Boolean;
var
  d: Double;
begin
  Result := FigureOf(FSheet, r + 1, c + 1, d);
end;

{ a number with no format of its own may be rounded, then written with a power of ten; one with a format may not }
function TSheetModel.CellShorter(r, c, step: Integer): string;
var
  d, back: Double;
  i, n: Integer;
  s, last: string;

  { counts the writings that differ and still say something, up to the one asked for }
  function Take(const t: string): Boolean;
  begin
    Result := False;
    if (t = last) or ((d <> 0) and TryStrToFloat(t, back) and (back = 0)) then Exit;
    last := t;
    Inc(n);
    Result := n = step;
  end;

begin
  Result := '';
  if not FigureOf(FSheet, r + 1, c + 1, d) then Exit;
  if FSheet.Layout.Styles.Get(FSheet.Layout.StyleIndex(r + 1, c + 1)).NumFmt <> '' then Exit;
  last := GeneralText(d);
  n := 0;
  if (Pos('E', last) = 0) and (Pos(DefaultFormatSettings.DecimalSeparator, last) > 0) then
    for i := Length(last) - Pos(DefaultFormatSettings.DecimalSeparator, last) - 1 downto 0 do
    begin
      s := FloatToStrF(d, ffFixed, 15, i);
      if Take(s) then Exit(s);
    end;
  if d <> 0 then
    for i := 3 downto 1 do
    begin
      s := FormatFloat(Copy('0.00', 1, IfThen(i = 1, 1, i + 1)) + 'E+00', d);
      if Take(s) then Exit(s);
    end;
end;

function TSheetModel.CellIsEmpty(r, c: Integer): Boolean;
var
  cell: TCell;
begin
  cell := FSheet.Find(r + 1, c + 1);
  Result := (cell = nil) or ((cell.Formula = nil) and (cell.Raw = ''));
end;

function TSheetModel.CellButton(r, c: Integer): Integer;
var
  area: TFilterArea;
begin
  Result := 0;
  if FilterAreaAt(FSheet, r + 1, c + 1, area) then
    if AreaFiltered(FSheet, area, c + 1) then Result := 2 else Result := 1;
  if (Result = 0) and (r = ActiveR) and (c = ActiveC) then
  begin
    c := FSheet.Layout.ValAt(r + 1, c + 1);
    if (c >= 0) and (FSheet.Layout.Val(c).Kind = 2) then Result := 1;
  end;
end;

function TSheetModel.CellPrompt(r, c: Integer; out title, text: string): Boolean;
var
  i: Integer;
begin
  title := '';
  text := '';
  i := FSheet.Layout.ValAt(r + 1, c + 1);
  if i >= 0 then
  begin
    title := FSheet.Layout.Val(i).InTitle;
    text := FSheet.Layout.Val(i).InMsg;
  end;
  Result := (title <> '') or (text <> '');
end;

function TSheetModel.CellNote(r, c: Integer): string;
var
  i: Integer;
  q: TQueryDef;
begin
  Result := FSheet.Layout.NoteAt(r + 1, c + 1);
  if Result <> '' then exit;
  i := FSheet.Layout.QueryAt(r + 1, c + 1);
  if i < 0 then exit;
  q := FSheet.Layout.Query(i);
  if (q.R = r + 1) and (q.C = c + 1) then
  begin
    Result := 'Database query "' + q.Name + '" (' + q.Conn + ')';
    if q.ColNames <> '' then Result := Result + LineEnding + 'Column names:' + LineEnding +
      '  ' + StringReplace(q.ColNames, ';', LineEnding + '  ', [rfReplaceAll]);
  end;
end;

procedure TSheetModel.BeginPaint;
begin
  FCondCache.Clear;
end;

procedure TSheetModel.RichInto(r, c: Integer; var st: TGridCellStyle);
var
  cell: TCell;
  parts: TRichPartArray;
  cs: TCellStyle;
  i: Integer;
begin
  cell := FSheet.Find(r, c);
  if (cell = nil) or (cell.Formula <> nil) or (cell.Raw = '') then exit;
  if not FSheet.Layout.RichAt(r, c, Copy(cell.Raw, 2, MaxInt), parts) then exit;
  cs := FSheet.Layout.StyleOf(r, c);
  SetLength(st.Parts, Length(parts));
  for i := 0 to High(parts) do
  begin
    st.Parts[i].Text := parts[i].Text;
    if parts[i].Own then
    begin
      st.Parts[i].Bold := parts[i].Bold;
      st.Parts[i].Italic := parts[i].Italic;
      st.Parts[i].Underline := parts[i].Underline;
      st.Parts[i].Strike := parts[i].Strike;
    end
    else
    begin
      st.Parts[i].Bold := cs.Bold;
      st.Parts[i].Italic := cs.Italic;
      st.Parts[i].Underline := cs.Underline;
      st.Parts[i].Strike := cs.Strike;
    end;
    st.Parts[i].Color := parts[i].Color;
  end;
end;

procedure TSheetModel.SparkInto(const d: TSparkline; var st: TGridCellStyle);
var
  owner_: TWorkbook;
  sh: TSheet;
  r, c, n: Integer;
  cell: TCell;
  v: Double;
  m: TSparkMark;
begin
  if d.Data.R1 = 0 then exit;
  owner_ := FCalc.Book;
  if owner_ = nil then sh := FSheet else sh := owner_.ById(d.Data.SheetId);
  if sh = nil then exit;
  n := 0;
  SetLength(st.Spark, 500);
  for r := d.Data.R1 to d.Data.R2 do
    for c := d.Data.C1 to d.Data.C2 do
    begin
      if n >= 500 then break;
      cell := sh.Find(r, c);
      st.Spark[n] := NaN;
      if (cell <> nil) and (cell.Raw <> '') then
      begin
        if cell.Formula <> nil then
        begin
          if (cell.Val.Kind = vkNum) and not cell.Val.IsBool then st.Spark[n] := cell.Val.Num;
        end
        else if IsNumberLiteral(cell.Raw, v) then st.Spark[n] := v;
      end;
      Inc(n);
    end;
  SetLength(st.Spark, n);
  st.SparkKind := Ord(d.Kind);
  st.SparkColor := d.Color;
  st.SparkMarkColor := d.MarkColor;
  for m := Low(TSparkMark) to High(TSparkMark) do
    if m in d.Marks then
      case m of
        smMarkers: Include(st.SparkMarks, gsMarkers);
        smHigh: Include(st.SparkMarks, gsHigh);
        smLow: Include(st.SparkMarks, gsLow);
        smFirst: Include(st.SparkMarks, gsFirst);
        smLast: Include(st.SparkMarks, gsLast);
        smNegative: Include(st.SparkMarks, gsNegative);
      end;
end;

procedure TSheetModel.CellStyle(r, c: Integer; var st: TGridCellStyle);
var
  s: TCellStyle;
  i: Integer;
  cell: TCell;
  d: Double;
  isNum: Boolean;
  vis: TCondVisual;
  back, font: Integer;
  strong: Boolean;
begin
  s := FSheet.Layout.StyleOf(r + 1, c + 1);
  if (FSheet.Layout.QueryCount > 0) and (s.BackColor < 0) then
  begin
    i := FSheet.Layout.QueryAt(r + 1, c + 1);
    if (i >= 0) and (FSheet.Layout.Query(i).R = r + 1) and (FSheet.Layout.Query(i).Rows > 0) then
      if Dark then s.BackColor := $2A3550 else s.BackColor := $E4EBF7;
  end;
  { a table's style, where the cell has no colours of its own }
  if Length(FSheet.Layout.Tables) > 0 then
  begin
    i := FSheet.Layout.TableAt(r + 1, c + 1);
    if i >= 0 then
    begin
      TableLook(FSheet.Layout.Tables[i], r + 1, c + 1, Dark, back, font, strong);
      if s.BackColor < 0 then s.BackColor := back;
      if s.FontColor < 0 then s.FontColor := font;
      if strong then s.Bold := True;
    end;
  end;
  RichInto(r + 1, c + 1, st);
  if FSheet.Layout.SparkCount > 0 then
  begin
    i := FSheet.Layout.SparkAt(r + 1, c + 1);
    if i >= 0 then SparkInto(FSheet.Layout.Spark(i), st);
  end;
  if FSheet.Layout.CondCount > 0 then
  begin
    i := CondRuleAt(FSheet, r + 1, c + 1, FCalc, FCondCache);
    if i >= 0 then ApplyCondLook(FSheet.Layout.Cond(i), s);
    vis := CondVisualAt(FSheet, r + 1, c + 1, FCondCache, FCalc);
    { a colour scale gives way to a rule that fills the cell }
    if (vis.ScaleColor >= 0) and ((i < 0) or (FSheet.Layout.Cond(i).BackColor < 0)) then s.BackColor := vis.ScaleColor;
    st.BarPart := vis.Bar;
    st.BarColor := vis.BarColor;
    st.IconSet := vis.IconSet;
    st.Icon := vis.Icon;
  end;
  st.FontName := s.FontName;
  st.FontSize := s.FontSize;
  st.Bold := s.Bold;
  st.Italic := s.Italic;
  st.Underline := s.Underline;
  st.Strike := s.Strike;
  st.FontColor := s.FontColor;
  st.BackColor := s.BackColor;
  st.Wrap := s.Wrap;
  st.Indent := s.Indent;
  case s.VAlign of
    vaTop: st.VAlign := gvTop;
    vaBottom: st.VAlign := gvBottom;
  else
    st.VAlign := gvMiddle;
  end;
  case s.HAlign of
    haLeft: st.HAlign := ghLeft;
    haCenter: st.HAlign := ghCenter;
    haRight: st.HAlign := ghRight;
  else
    begin
      { numbers on the right, text on the left }
      isNum := False;
      cell := FSheet.Find(r + 1, c + 1);
      if cell <> nil then
      begin
        if cell.Formula <> nil then isNum := (cell.Val.Kind = vkNum) and not cell.Val.IsBool
        else isNum := IsNumberLiteral(cell.Raw, d);
      end;
      if isNum then st.HAlign := ghRight else st.HAlign := ghLeft;
    end;
  end;
  for i := 0 to 3 do
  begin
    case s.Borders[i].Kind of
      bkHair, bkThin: st.Borders[i].Line := glThin;
      bkMedium: st.Borders[i].Line := glMedium;
      bkThick: st.Borders[i].Line := glThick;
      bkDashed: st.Borders[i].Line := glDashed;
      bkDotted: st.Borders[i].Line := glDotted;
      bkDouble: st.Borders[i].Line := glDouble;
    else
      st.Borders[i].Line := glNone;
    end;
    st.Borders[i].Color := s.Borders[i].Color;
  end;
end;

function TSheetModel.MergeAt(r, c: Integer; out r1, c1, r2, c2: Integer): Boolean;
var
  m: TMerge;
begin
  Result := FSheet.Layout.MergeAt(r + 1, c + 1, m);
  if Result then
  begin
    r1 := m.R1 - 1; c1 := m.C1 - 1; r2 := m.R2 - 1; c2 := m.C2 - 1;
  end
  else
  begin
    r1 := r; c1 := c; r2 := r; c2 := c;
  end;
end;

function TSheetModel.ColWidth(c: Integer): Integer;
begin
  if FSheet.Layout.ColHidden(c + 1) then Exit(0);
  Result := Round(FSheet.Layout.ColWidth(c + 1) / 0.75);
end;

function TSheetModel.RowHeight(r: Integer): Integer;
begin
  if FSheet.Layout.RowHidden(r + 1) then Exit(0);
  Result := Round(FSheet.Layout.RowHeight(r + 1) / 0.75);
end;

function TSheetModel.FrozenRows: Integer;
begin
  Result := FSheet.Layout.FreezeRows;
end;

function TSheetModel.FrozenCols: Integer;
begin
  Result := FSheet.Layout.FreezeCols;
end;

function TSheetModel.SplitRows: Integer;
begin
  Result := FSheet.Layout.SplitRows;
end;

function TSheetModel.SplitCols: Integer;
begin
  Result := FSheet.Layout.SplitCols;
end;

procedure TSheetModel.SetSplit(rows, cols: Integer);
begin
  if (rows = FSheet.Layout.SplitRows) and (cols = FSheet.Layout.SplitCols) then exit;
  FSheet.Layout.SplitRows := rows;
  FSheet.Layout.SplitCols := cols;
  if Assigned(FOnEdited) then FOnEdited(Self);
end;

procedure TSheetModel.UsedExtent(out lastRow, lastCol: Integer);
var
  r, c: Integer;
begin
  FSheet.UsedExtent(r, c);
  lastRow := Max(0, r - 1);
  lastCol := Max(0, c - 1);
end;

function TSheetModel.ShowLines: Boolean;
begin
  Result := not FSheet.Layout.HideGrid;
end;

function TSheetModel.Grouped(isRow: Boolean): Boolean;
begin
  Result := Length(FSheet.Layout.Grouped(isRow)) > 0;
end;

function TSheetModel.GroupMark(isRow: Boolean; i: Integer; out mark: Integer): Integer;
var
  lay: TSheetLayout;
  j: Integer;
begin
  lay := FSheet.Layout;
  Result := lay.GroupLevel(isRow, i + 1);
  mark := 0;
  j := lay.GroupAt(isRow, i + 1);
  if (j = 0) or (j = i + 1) then Exit;
  if (isRow and lay.RowHidden(j)) or ((not isRow) and lay.ColHidden(j)) then mark := 2 else mark := 1;
end;

procedure TSheetModel.ToggleGroup(isRow: Boolean; i: Integer);
var
  lay: TSheetLayout;
  j, mark: Integer;
begin
  GroupMark(isRow, i, mark);
  if mark = 0 then Exit;
  lay := FSheet.Layout;
  j := lay.GroupAt(isRow, i + 1);
  lay.SetFolded(isRow, j, mark = 1);
  Changed;
  if Assigned(FOnFolded) then FOnFolded(Self);
end;

function TSheetModel.CanEdit(r, c: Integer): Boolean;
begin
  Result := (not FSheet.Layout.IsProtected) or not CellLocked(FSheet, r + 1, c + 1);
  if (not Result) and Assigned(FOnRefused) then FOnRefused(Self);
end;

function TSheetModel.EditText(r, c: Integer): string;
var
  a: TArrayPlace;
begin
  { an array formula is edited as the formula itself (the formula bar shows it in braces) }
  if ArrayOf(FSheet.Find(r + 1, c + 1), a) then Exit('=' + a.Text);
  Result := EditTextOf(FSheet, r + 1, c + 1);
end;

function TSheetModel.SetCellText(r, c: Integer; const text: string): Boolean;
var
  num: Double;
  raw, fmt, msg: string;
  st: TCellStyle;
  vi: Integer;
  a: TArrayPlace;
  f: TFormula;
  badAt: Integer;
begin
  EditedR := r;
  EditedC := c;
  if FSheet.Layout.IsProtected and CellLocked(FSheet, r + 1, c + 1) then
  begin
    { (the formula bar gives back what was there: nothing to say then) }
    if (text <> EditText(r, c)) and Assigned(FOnRefused) then FOnRefused(Self);
    Exit(False);
  end;
  if ArrayOf(FSheet.Find(r + 1, c + 1), a) then
  begin
    { left as it was: it stays an array formula }
    if text = '=' + a.Text then Exit(True);
    { one cell of a block cannot be typed over by itself }
    { (a cell a result spilled into may be typed over: the formula then says it has no room) }
    if not a.Spill and ((a.Rows > 1) or (a.Cols > 1)) and ArrayWhole(FSheet, r + 1, c + 1, a) then
    begin
      if Assigned(FOnArrayPart) then FOnArrayPart(Self);
      Exit(False);
    end;
  end;
  vi := FSheet.Layout.ValAt(r + 1, c + 1);
  if (vi >= 0) and not ValAllows(FSheet, FSheet.Layout.Val(vi), text, msg, FCalc, r + 1, c + 1) then
  begin
    if (not Assigned(FOnValidate)) or (not FOnValidate(FSheet.Layout.Val(vi), msg)) then Exit(False);
  end;
  if Assigned(FOnBefore) then FOnBefore(Self);
  raw := EntryToRaw(TypedEntry(text), True, True, fmt);
  { a number typed into a percent cell is that many percent }
  if (fmt = '') and (Pos('%', FSheet.Layout.StyleOf(r + 1, c + 1).NumFmt) > 0) and (Copy(raw, 1, 1) <> '''') and
     IsNumberLiteral(raw, num) and (Abs(num) >= 1) then
    raw := NumToRaw(num / 100);
  { a cell formatted as text takes what is typed as it is }
  if (FSheet.Layout.StyleOf(r + 1, c + 1).NumFmt = '@') and (text <> '') and (text[1] <> '''') then
  begin
    raw := '''' + text;
    fmt := '';
  end;
  { typed just under a table, it becomes a row of it }
  if raw <> '' then
  begin
    vi := TableBelow(FSheet, r + 1, c + 1);
    if vi >= 0 then ExtendTable(FSheet, vi, c + 1)
    else
    begin
      vi := TableBeside(FSheet, r + 1, c + 1);
      if vi >= 0 then WidenTable(FSheet, vi);
    end;
  end;
  { a formula that gives several values takes the cells it needs }
  if Spill and (Copy(raw, 1, 1) = '=') and CompileFormula(raw, f, badAt) then
  begin
    if f.CanSpill then raw := '=SPILLFORMULA(' + Copy(raw, 2, MaxInt) + ')';
    f.Free;
  end;
  FSheet.Put(r + 1, c + 1, raw);
  if fmt <> '' then
  begin
    st := FSheet.Layout.StyleOf(r + 1, c + 1);
    if st.NumFmt = '' then
    begin
      st.NumFmt := fmt;
      FSheet.Layout.SetStyle(r + 1, c + 1, st);
    end;
  end;
  FCalc.RecalcChanged;
  Changed;
  Result := True;
  if (fmt <> '') and Assigned(FOnFigure) then FOnFigure(r, c);
  if Assigned(FOnEdited) then FOnEdited(Self);
end;

procedure TSheetModel.SetColWidth(c, w: Integer);
begin
  FSheet.Layout.SetColWidth(c + 1, w * 0.75);
  if Assigned(FOnEdited) then FOnEdited(Self);
end;

procedure TSheetModel.SetRowHeight(r, h: Integer);
begin
  FSheet.Layout.SetRowHeight(r + 1, h * 0.75);
  if Assigned(FOnEdited) then FOnEdited(Self);
end;

end.

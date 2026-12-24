unit uChartPaint;
{$mode objfpc}{$H+}
{ A chart's drawing (uChart's list) on a BGRABitmap: the sheet and the preview in the chart window. }

interface

uses
  Classes, SysUtils, Types, BGRABitmap, BGRABitmapTypes, uTheme, uChart, uStyles, uSheet, uWorkbook;

{ d, with the cells of host and book, drawn into rc of B; scale: screen pixels for one pixel at 96 dpi }
procedure PaintChart(B: TBGRABitmap; const rc: TRect; scale: Double; book: TWorkbook; host: TSheet; const d: TChartDef);
{ a chart is d.W by d.H points: its size in pixels at 96 dpi }
function ChartPx(points: Double): Double;

{ a picture from the bytes of its file, stretched into rc; a grey box when the kind of file cannot be read }
procedure PaintPicture(B: TBGRABitmap; const rc: TRect; const data: RawByteString);

implementation

uses Math, Graphics;

type
  TBgraMeasure = class
    B: TBGRABitmap;
    Scale: Double;
    function Measure(const s: string; size: Integer; bold: Boolean): Double;
  end;

procedure SetLetters(B: TBGRABitmap; size: Integer; bold: Boolean; scale: Double);
begin
  B.FontName := Theme.SansName;
  B.FontHeight := Max(5, Round(size * scale * 1.15));
  if bold then B.FontStyle := [fsBold] else B.FontStyle := [];
end;

function TBgraMeasure.Measure(const s: string; size: Integer; bold: Boolean): Double;
begin
  SetLetters(B, size, bold, Scale);
  Result := B.TextSize(s).cx / Scale;
end;

function ChartPx(points: Double): Double;
begin
  Result := points * 96 / 72;
end;

function Colour(c, alpha: Integer): TBGRAPixel;
begin
  case c of
    ccText: Result := Pix(Theme.Text);
    ccBack: Result := Pix(Theme.Bg);
    ccGrid: Result := Pix(Theme.Line);
    ccAxis: Result := Pix(Theme.Muted);
  else
    Result := BGRA((c shr 16) and $FF, (c shr 8) and $FF, c and $FF);
  end;
  Result.alpha := alpha;
end;

procedure PaintChart(B: TBGRABitmap; const rc: TRect; scale: Double; book: TWorkbook; host: TSheet; const d: TChartDef);
var
  m: TBgraMeasure;
  list: TDrawList;
  i, k, tw, th: Integer;
  it: TDrawItem;
  pts: array of TPointF;
  t, u: TBGRABitmap;

  function X(v: Double): Single;
  begin
    Result := rc.Left + v * scale;
  end;

  function Y(v: Double): Single;
  begin
    Result := rc.Top + v * scale;
  end;

begin
  m := TBgraMeasure.Create;
  try
    m.B := B;
    m.Scale := scale;
    B.FontQuality := fqFineAntialiasing;
    list := LayoutChart(ReadChartData(book, host, d), d, (rc.Right - rc.Left) / scale, (rc.Bottom - rc.Top) / scale, @m.Measure);
    for i := 0 to High(list) do
    begin
      it := list[i];
      case it.Kind of
        dkRect:
          B.FillRect(Round(X(it.X1)), Round(Y(it.Y1)), Round(X(it.X2)), Round(Y(it.Y2)), Colour(it.Color, it.Alpha), dmDrawWithTransparency);
        dkFrame:
          B.Rectangle(Round(X(it.X1)), Round(Y(it.Y1)), Round(X(it.X2)), Round(Y(it.Y2)), Colour(it.Color, 255), dmSet);
        dkLine:
          if (it.Width <= 1) and ((it.X1 = it.X2) or (it.Y1 = it.Y2)) then
          begin
            { a straight line stays sharp }
            if it.X1 = it.X2 then
              B.FillRect(Round(X(it.X1)), Round(Min(Y(it.Y1), Y(it.Y2))), Round(X(it.X1)) + Max(1, Round(scale)), Round(Max(Y(it.Y1), Y(it.Y2))),
                Colour(it.Color, 255), dmSet)
            else
              B.FillRect(Round(Min(X(it.X1), X(it.X2))), Round(Y(it.Y1)), Round(Max(X(it.X1), X(it.X2))), Round(Y(it.Y1)) + Max(1, Round(scale)),
                Colour(it.Color, 255), dmSet);
          end
          else
            B.DrawLineAntialias(X(it.X1), Y(it.Y1), X(it.X2), Y(it.Y2), Colour(it.Color, 255), it.Width * scale);
        dkPoly:
          begin
            SetLength(pts, Length(it.Pts));
            for k := 0 to High(it.Pts) do pts[k] := PointF(X(it.Pts[k].X), Y(it.Pts[k].Y));
            B.FillPolyAntialias(pts, Colour(it.Color, it.Alpha));
          end;
        dkDot:
          B.FillEllipseAntialias(X(it.X1), Y(it.Y1), it.X2 * scale, it.X2 * scale, Colour(it.Color, 255));
        dkText:
          begin
            SetLetters(B, it.Size, it.Bold, scale);
            tw := B.TextSize(it.Text).cx;
            th := B.TextSize(it.Text).cy;
            if it.Upright then
            begin
              t := TBGRABitmap.Create(tw + 2, th + 2, BGRAPixelTransparent);
              try
                SetLetters(t, it.Size, it.Bold, scale);
                t.FontQuality := fqFineAntialiasing;
                t.TextOut(1, 1, it.Text, Colour(it.Color, 255));
                u := t.RotateCCW as TBGRABitmap;
                try
                  B.PutImage(Round(X(it.X1) - u.Width / 2), Round(Y(it.Y1) - u.Height / 2), u, dmDrawWithTransparency);
                finally
                  u.Free;
                end;
              finally
                t.Free;
              end;
            end
            else
            begin
              case it.HAlign of
                0: k := Round(X(it.X1) - tw / 2);
                1: k := Round(X(it.X1)) - tw;
              else
                k := Round(X(it.X1));
              end;
              B.TextOut(k, Round(Y(it.Y1) - th / 2), it.Text, Colour(it.Color, 255));
            end;
          end;
      end;
    end;
  finally
    m.Free;
  end;
end;

var
  { the pictures lately drawn, so that scrolling does not read them again }
  Drawn: array[0..7] of record
    Data: RawByteString;
    Bmp: TBGRABitmap;
  end;
  NextDrawn: Integer = 0;

procedure PaintPicture(B: TBGRABitmap; const rc: TRect; const data: RawByteString);
var
  i: Integer;
  bmp: TBGRABitmap;
  s: TStringStream;
begin
  bmp := nil;
  for i := 0 to High(Drawn) do
    if Pointer(Drawn[i].Data) = Pointer(data) then bmp := Drawn[i].Bmp;
  if bmp = nil then
  begin
    s := TStringStream.Create(data);
    try
      try
        bmp := TBGRABitmap.Create;
        bmp.LoadFromStream(s);
      except
        FreeAndNil(bmp);
      end;
    finally
      s.Free;
    end;
    if bmp <> nil then
    begin
      Drawn[NextDrawn].Bmp.Free;
      Drawn[NextDrawn].Bmp := bmp;
      Drawn[NextDrawn].Data := data;
      NextDrawn := (NextDrawn + 1) mod Length(Drawn);
    end;
  end;
  if (bmp = nil) or (bmp.Width = 0) then
  begin
    B.FillRect(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRA(235, 235, 235), dmSet);
    B.Rectangle(rc.Left, rc.Top, rc.Right, rc.Bottom, BGRA(150, 150, 150), dmSet);
  end
  else B.StretchPutImage(rc, bmp, dmDrawWithTransparency);
end;

end.

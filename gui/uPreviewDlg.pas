unit uPreviewDlg;
{$mode objfpc}{$H+}
{ Print preview: the pages one at a time, the whole page or as wide as the window. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, Graphics, StdCtrls, ExtCtrls, LCLType, BGRABitmap, BGRABitmapTypes,
  BGRAVirtualScreen, uGrid, uTheme, uFlat, uSheetPdf;

{ True when Print was chosen (there is such a button only with CanPrint) }
function PreviewDialog(Owner: TComponent; M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title: string;
  CanPrint: Boolean): Boolean;

type
  TPreviewForm = class(TForm)
  private
    FModel: TGridModel;
    FRng: TRect;
    FPs: TSheetPageSetup;
    FTitle: string;
    FPage, FCount: Integer;
    FWide: Boolean;              { as wide as the window, scrolled; else the whole page }
    FBox: TScrollBox;
    FSheet: TBGRAVirtualScreen;
    FInfo: TLabel;
    procedure DrawSheet(Sender: TObject; B: TBGRABitmap);
    procedure Arrange;
    procedure Resized(Sender: TObject);
    procedure PrevClick(Sender: TObject);
    procedure NextClick(Sender: TObject);
    procedure SizeClick(Sender: TObject);
    procedure KeyPressed(Sender: TObject; var Key: Word; Shift: TShiftState);
  public
    procedure ShowPage(i: Integer);
    property Page: Integer read FPage;
    property Count: Integer read FCount;
  end;

{ for the tests: run instead of showing the window }
var
  PreviewProbe: procedure(Form: TPreviewForm) = nil;

implementation

procedure TPreviewForm.DrawSheet(Sender: TObject; B: TBGRABitmap);
begin
  PaintSheetPage(FModel, FRng, FPs, FTitle, FPage, B);
  B.Rectangle(0, 0, B.Width, B.Height, BGRA($D0, $D0, $D0), dmSet);
end;

{ the sheet of paper in the middle of the box, as large as the way of looking asks }
procedure TPreviewForm.Arrange;
var
  pw, ph, w, h, roomW, roomH: Integer;
begin
  SheetPaperSize(FPs, pw, ph);
  roomW := FBox.Width - S_(32);
  roomH := FBox.Height - S_(32);
  if (roomW < 50) or (roomH < 50) then Exit;
  if FWide then
  begin
    w := roomW - S_(20);
    h := Round(w * ph / pw);
  end
  else
  begin
    w := Min(roomW, Round(roomH * pw / ph));
    h := Round(w * ph / pw);
  end;
  FBox.VertScrollBar.Position := 0;
  FSheet.SetBounds(Max(S_(16), (FBox.ClientWidth - w) div 2), S_(16), w, h);
  FSheet.DiscardBitmap;
end;

procedure TPreviewForm.ShowPage(i: Integer);
begin
  FPage := Max(0, Min(FCount - 1, i));
  FInfo.Caption := 'Page ' + IntToStr(FPage + 1) + ' of ' + IntToStr(FCount);
  FBox.VertScrollBar.Position := 0;
  FSheet.DiscardBitmap;
end;

procedure TPreviewForm.Resized(Sender: TObject);
begin
  Arrange;
end;

procedure TPreviewForm.PrevClick(Sender: TObject);
begin
  ShowPage(FPage - 1);
end;

procedure TPreviewForm.NextClick(Sender: TObject);
begin
  ShowPage(FPage + 1);
end;

procedure TPreviewForm.SizeClick(Sender: TObject);
begin
  FWide := not FWide;
  Arrange;
end;

procedure TPreviewForm.KeyPressed(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  case Key of
    VK_PRIOR, VK_LEFT: ShowPage(FPage - 1);
    VK_NEXT, VK_RIGHT: ShowPage(FPage + 1);
    VK_HOME: ShowPage(0);
    VK_END: ShowPage(FCount - 1);
    VK_ESCAPE: ModalResult := mrCancel;
  else Exit;
  end;
  Key := 0;
end;

function PreviewDialog(Owner: TComponent; M: TGridModel; const Rng: TRect; const Ps: TSheetPageSetup; const Title: string;
  CanPrint: Boolean): Boolean;
var
  f: TPreviewForm;
  bar: TPanel;
  x: Integer;
begin
  f := TPreviewForm.CreateNew(Owner);
  try
    f.FModel := M;
    f.FRng := Rng;
    f.FPs := Ps;
    f.FTitle := Title;
    f.FCount := SheetPageCount(M, Rng, Ps);
    f.Scaled := False;
    f.Caption := 'Print Preview';
    f.Position := poOwnerFormCenter;
    f.Width := Min(S_(820), Screen.Width - S_(80));
    f.Height := Min(S_(860), Screen.Height - S_(100));
    ThemeDialog(f);
    f.KeyPreview := True;
    f.OnKeyDown := @f.KeyPressed;
    bar := TPanel.Create(f);
    bar.Parent := f;
    bar.Align := alTop;
    bar.Height := S_(52);
    bar.BevelOuter := bvNone;
    bar.Color := f.Color;
    FlatButton(f, 'Previous', S_(12), S_(9), S_(100), False).OnClick := @f.PrevClick;
    FlatButton(f, 'Next', S_(120), S_(9), S_(80), False).OnClick := @f.NextClick;
    f.FInfo := FlatLabel(f, '', S_(214), S_(16));
    FlatButton(f, 'Page / Width', S_(360), S_(9), S_(130), False).OnClick := @f.SizeClick;
    x := S_(500);
    if CanPrint then
    begin
      FlatButton(f, 'Print...', x, S_(9), S_(90), False, mrOk);
      x := x + S_(98);
    end;
    FlatButton(f, 'Close', x, S_(9), S_(90), True, mrCancel);
    for x := f.ControlCount - 1 downto 0 do
      if (f.Controls[x] <> bar) and (f.Controls[x].Top < bar.Height) then f.Controls[x].Parent := bar;
    f.FBox := TScrollBox.Create(f);
    f.FBox.Parent := f;
    f.FBox.Align := alClient;
    f.FBox.BorderStyle := bsNone;
    f.FBox.Color := $00E8E8E8;
    f.FSheet := TBGRAVirtualScreen.Create(f);
    f.FSheet.Parent := f.FBox;
    f.FSheet.OnRedraw := @f.DrawSheet;
    f.FBox.OnResize := @f.Resized;
    f.ShowPage(0);
    if Assigned(PreviewProbe) then
    begin
      f.Show;
      Application.ProcessMessages;
      f.Arrange;
      Application.ProcessMessages;
      PreviewProbe(f);
      f.Hide;
      Result := False;
    end
    else Result := f.ShowModal = mrOk;
  finally
    f.Free;
  end;
end;

end.

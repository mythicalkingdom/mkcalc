unit uComplete;
{$mode objfpc}{$H+}
{ Help while a formula is typed: a list of the functions whose names start as the word being typed, and inside a function its
  arguments.  The window below the field shows one or the other; the field keeps the keys and the focus. }

interface

uses
  Classes, SysUtils, Math, LCLType, Controls, Forms, BGRABitmap, BGRABitmapTypes, uTheme, uFlat, uFormula, uFuncInfo,
  uFuncLib;

type
  TCompleter = class(TFlatPopup)
  private
    FNames: array of string;
    FTexts: array of string;
    FSelected, FWordAt, FWordLen: Integer;      { the word in the field: where it starts (1 based) and how long }
    FHint, FArg: string;
    FOnAccept: TNotifyEvent;
    procedure DoRedraw(Sender: TObject; B: TBGRABitmap);
    procedure DoUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
    procedure Place(AForm: TCustomForm; const AtScreen: TPoint; w, h: Integer);
  public
    constructor Create(AOwner: TComponent); override;
    { looks at the text with the caret after its first SelStart characters and shows what helps there (or nothing) }
    procedure Look(AForm: TCustomForm; const AtScreen: TPoint; const s: string; caret: Integer);
    { Up, Down, Tab and Escape while the list is shown; True when used }
    function HandleKey(Key: Word): Boolean;
    function Listing: Boolean;
    function Count: Integer;
    function Name_(i: Integer): string;
    { the text with the chosen function written in; caret comes back after its "(" }
    function Accepted(const s: string; out caret: Integer): string;
    property Selected: Integer read FSelected;
    property HintText: string read FHint;
    property OnAccept: TNotifyEvent read FOnAccept write FOnAccept;     { an item was clicked }
  end;

implementation

const
  MaxShown = 10;

function IsFormula(const s: string): Boolean;
begin
  Result := (s <> '') and (s[1] in ['=', '+', '-']);
end;

constructor TCompleter.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  ControlStyle := ControlStyle + [csNoFocus];
  OnRedraw := @DoRedraw;
  OnMouseUp := @DoUp;
end;

function TCompleter.Listing: Boolean;
begin
  Result := Visible and (Length(FNames) > 0);
end;

function TCompleter.Count: Integer;
begin
  Result := Length(FNames);
end;

function TCompleter.Name_(i: Integer): string;
begin
  Result := FNames[i];
end;

procedure TCompleter.Look(AForm: TCustomForm; const AtScreen: TPoint; const s: string; caret: Integer);
var
  i, k, depth, arg, w, h, d, minA, maxA: Integer;
  word, fn: string;
  inStr: Boolean;
  info: TFuncInfo;
  mz: TBGRABitmap;
begin
  FNames := nil;
  FTexts := nil;
  FHint := '';
  FArg := '';
  if (not IsFormula(s)) or (caret < 1) or (caret > Length(s)) then begin if Visible then Close; Exit; end;
  { inside a s in quotes there is nothing to help with }
  inStr := False;
  for i := 1 to caret do
    if s[i] = '"' then inStr := not inStr;
  if inStr then begin if Visible then Close; Exit; end;
  { the word that ends at the caret, when nothing of it follows }
  k := caret;
  while (k >= 1) and (s[k] in ['A'..'Z', 'a'..'z', '0'..'9', '.', '_']) do Dec(k);
  word := Copy(s, k + 1, caret - k);
  if (word <> '') and (word[1] in ['A'..'Z', 'a'..'z']) and (k >= 1) and (s[k] in ['=', '(', ';', ',', '+', '-', '*', '/', '^', '&', '<', '>', ' '])
     and ((caret = Length(s)) or not (s[caret + 1] in ['A'..'Z', 'a'..'z', '0'..'9', '.', '_', '(', ':', '!'])) then
  begin
    for i := 0 to FuncInfoCount - 1 do
    begin
      info := FuncInfoAt(i);
      if SameText(Copy(info.Name, 1, Length(word)), word) and (FindOFFunc(info.Name) >= 0) then
      begin
        { in order of the names }
        d := Length(FNames);
        SetLength(FNames, d + 1);
        SetLength(FTexts, d + 1);
        while (d > 0) and (FNames[d - 1] > info.Name) do
        begin
          FNames[d] := FNames[d - 1];
          FTexts[d] := FTexts[d - 1];
          Dec(d);
        end;
        FNames[d] := info.Name;
        FTexts[d] := info.Text;
      end;
    end;
    FWordAt := k + 1;
    FWordLen := Length(word);
  end;
  if Length(FNames) = 0 then
  begin
    { the function whose brackets the caret is in, and which argument }
    depth := 0; arg := 1; inStr := False;
    k := caret;
    while k >= 1 do
    begin
      if s[k] = '"' then inStr := not inStr
      else if not inStr then
        case s[k] of
          ')', '}': Inc(depth);
          '{': Dec(depth);
          ';', ',': if depth = 0 then Inc(arg);
          '(':
            if depth > 0 then Dec(depth)
            else
            begin
              i := k - 1;
              while (i >= 1) and (s[i] in ['A'..'Z', 'a'..'z', '0'..'9', '.', '_']) do Dec(i);
              fn := UpperCase(Copy(s, i + 1, k - 1 - i));
              if (fn <> '') and FindFuncInfo(fn, info) then Break;
              { plain brackets: the function is further out, and what was counted was inside them }
              arg := 1;
              fn := '';
            end;
        end;
      Dec(k);
    end;
    if (k < 1) or (fn = '') then begin if Visible then Close; Exit; end;
    d := FindOFFunc(info.Name);
    minA := 0; maxA := 0;
    if d >= 0 then begin minA := FuncMinArgs(d); maxA := FuncMaxArgs(d); end;
    FHint := FuncSyntax(info, minA, maxA);
    if maxA > 0 then FArg := 'argument ' + IntToStr(arg);
  end;
  FSelected := 0;
  mz := TBGRABitmap.Create(1, 1);
  try
    mz.FontName := Theme.SansName;
    mz.FontHeight := S_(14);
    if FHint <> '' then
    begin
      w := mz.TextSize(FHint + '     ' + FArg).cx + S_(28);
      h := S_(30);
    end
    else
    begin
      w := S_(180);
      for i := 0 to High(FTexts) do w := Max(w, mz.TextSize(FTexts[i]).cx + S_(28));
      w := Min(w, S_(560));
      h := Min(Length(FNames), MaxShown) * S_(24) + S_(36);
    end;
  finally
    mz.Free;
  end;
  Place(AForm, AtScreen, w, h);
end;

procedure TCompleter.Place(AForm: TCustomForm; const AtScreen: TPoint; w, h: Integer);
var
  p: TPoint;
begin
  Parent := AForm;
  p := AForm.ScreenToClient(AtScreen);
  if p.X + w > AForm.ClientWidth then p.X := Max(0, AForm.ClientWidth - w);
  if p.Y + h > AForm.ClientHeight then p.Y := Max(0, p.Y - h - S_(30));
  SetBounds(p.X, p.Y, w, h);
  Visible := True;
  BringToFront;
  FEntered := False;
  DiscardBitmap;
end;

procedure TCompleter.DoRedraw(Sender: TObject; B: TBGRABitmap);
var
  i, first, y: Integer;
begin
  B.Fill(Pix(Theme.Line));
  B.FillRect(1, 1, Width - 1, Height - 1, Pix(Theme.Bg), dmSet);
  B.FontQuality := fqFineAntialiasing;
  B.FontName := Theme.SansName;
  B.FontHeight := S_(14);
  if FHint <> '' then
  begin
    B.TextOut(S_(12), (Height - B.TextSize('Ag').cy) div 2, FHint, Pix(Theme.Text));
    B.TextOut(Width - S_(12), (Height - B.TextSize('Ag').cy) div 2, FArg, Pix(Theme.Muted), taRightJustify);
    Exit;
  end;
  if Length(FNames) = 0 then Exit;
  first := Max(0, Min(FSelected - MaxShown + 1, Length(FNames) - MaxShown));
  y := S_(4);
  for i := first to Min(High(FNames), first + MaxShown - 1) do
  begin
    if i = FSelected then B.FillRoundRectAntialias(S_(4), y, Width - S_(4), y + S_(24), S_(6), S_(6), Pix(Theme.AccentSoft));
    B.TextOut(S_(12), y + (S_(24) - B.TextSize('Ag').cy) div 2, FNames[i], Pix(Theme.Text));
    Inc(y, S_(24));
  end;
  B.FillRect(1, y + S_(3), Width - 1, y + S_(4), Pix(Theme.Line), dmSet);
  B.FontHeight := S_(13);
  B.TextOut(S_(12), y + S_(9), FTexts[FSelected], Pix(Theme.Muted));
end;

procedure TCompleter.DoUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  i, first: Integer;
begin
  if Length(FNames) = 0 then Exit;
  first := Max(0, Min(FSelected - MaxShown + 1, Length(FNames) - MaxShown));
  i := first + (Y - S_(4)) div S_(24);
  if (Y < S_(4)) or (i > High(FNames)) or (i >= first + MaxShown) then Exit;
  FSelected := i;
  if Assigned(FOnAccept) then FOnAccept(Self);
end;

function TCompleter.HandleKey(Key: Word): Boolean;
begin
  Result := False;
  if not Visible then Exit;
  if Key = VK_ESCAPE then begin Result := Length(FNames) > 0; Close; Exit; end;
  if Length(FNames) = 0 then Exit;
  case Key of
    VK_DOWN: FSelected := (FSelected + 1) mod Length(FNames);
    VK_UP: FSelected := (FSelected + Length(FNames) - 1) mod Length(FNames);
    VK_TAB: begin if Assigned(FOnAccept) then FOnAccept(Self); Exit(True); end;
  else
    Exit;
  end;
  DiscardBitmap;
  Result := True;
end;

function TCompleter.Accepted(const s: string; out caret: Integer): string;
begin
  caret := Length(s);
  Result := s;
  if (Length(FNames) = 0) or (FSelected > High(FNames)) then Exit;
  Result := Copy(s, 1, FWordAt - 1) + FNames[FSelected] + '(' + Copy(s, FWordAt + FWordLen, MaxInt);
  caret := FWordAt + Length(FNames[FSelected]);
end;

end.

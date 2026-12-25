unit uPrintDlg;
{$mode objfpc}{$H+}
{ The Print window: where to, what part of the sheet, the paper, the scale, a header and a footer. }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, LCLType, uTheme, uFlat, uSheetPdf;

type
  TPrintAction = (paCancel, paPrint, paPdf);

  TPrintCountEvent = function(const Ps: TSheetPageSetup; Selection: Boolean): Integer of object;
  TPrintPreviewEvent = procedure(const Ps: TSheetPageSetup; Selection: Boolean) of object;

{ Ps comes in as the setup of last time and goes out as chosen (on Cancel too); Printer and Copies are for the Print button;
  HasSelection says that there is more than one cell selected }
function PrintDialog(Owner: TComponent; var Ps: TSheetPageSetup; var Selection: Boolean; HasSelection: Boolean;
  out Printer: string; out Copies: Integer; Counter: TPrintCountEvent; Preview: TPrintPreviewEvent): TPrintAction;

implementation

type
  TPrintForm = class(TForm)
  public
    Printers: TFlatCombo;
    Copies: TEdit;
    Paper, Orient, Scale, Part: TFlatCombo;
    Margin, Header, Footer: TEdit;
    Grid: TCheckBox;
    Info: TLabel;
    Counter: TPrintCountEvent;
    Preview: TPrintPreviewEvent;
    Chosen: TPrintAction;
    NoPrinters: Boolean;
    Given: TSheetPageSetup;           { as it came in: what is not touched stays }
    GivenScale: Integer;              { the entry of the scale list that stands for it }
    procedure DoPreview(Sender: TObject);
    function Current: TSheetPageSetup;
    procedure Changed(Sender: TObject);
    procedure DoPrint(Sender: TObject);
    procedure DoPdf(Sender: TObject);
  end;

const
  ScaleNames: array[0..8] of string = ('Fit to the width of the page', '50%', '75%', '90%', '100%', '125%', '150%', '200%', 'Fit on one page');
  ScaleVals: array[0..8] of Integer = (0, 50, 75, 90, 100, 125, 150, 200, 0);

{ one number when the four margins are alike, else left right top bottom }
function MarginText(const ps: TSheetPageSetup): string;

  function N(d: Double): string;
  var
    f: TFormatSettings;
  begin
    f := DefaultFormatSettings;
    f.DecimalSeparator := '.';
    Result := FormatFloat('0.#', d, f);
  end;

begin
  Result := N(ps.LeftMm);
  if (Result <> N(ps.RightMm)) or (Result <> N(ps.TopMm)) or (Result <> N(ps.BottomMm)) then
    Result := Result + ' ' + N(ps.RightMm) + ' ' + N(ps.TopMm) + ' ' + N(ps.BottomMm);
end;

{ and back; what cannot be read leaves them as they were }
procedure SetMargins(var ps: TSheetPageSetup; const s: string);
var
  words: TStringList;
  v: array[0..3] of Double;
  i: Integer;
  f: TFormatSettings;
begin
  if Trim(s) = MarginText(ps) then exit;
  f := DefaultFormatSettings;
  f.DecimalSeparator := '.';
  words := TStringList.Create;
  try
    words.Delimiter := ' ';
    words.DelimitedText := Trim(s);
    if (words.Count <> 1) and (words.Count <> 4) then exit;
    for i := 0 to 3 do
      if not TryStrToFloat(words[Min(i, words.Count - 1)], v[i], f) then exit;
    ps.LeftMm := v[0]; ps.RightMm := v[1]; ps.TopMm := v[2]; ps.BottomMm := v[3];
  finally
    words.Free;
  end;
end;

function TPrintForm.Current: TSheetPageSetup;
begin
  Result := Given;
  Result.Paper := Paper.ItemIndex;
  Result.Landscape := Orient.ItemIndex = 1;
  SetMargins(Result, Margin.Text);
  if Scale.ItemIndex <> GivenScale then
  begin
    Result.ScalePct := ScaleVals[Min(Scale.ItemIndex, 8)];
    Result.FitWide := 1;
    if Scale.ItemIndex = 8 then Result.FitTall := 1 else Result.FitTall := 0;
  end;
  Result.Gridlines := Grid.Checked;
  Result.Header := Header.Text;
  Result.Footer := Footer.Text;
end;

procedure TPrintForm.Changed(Sender: TObject);
var
  n: Integer;
begin
  if not Assigned(Counter) then Exit;
  n := Counter(Current, Part.ItemIndex = 1);
  if n = 1 then Info.Caption := 'It comes to 1 page' else Info.Caption := 'It comes to ' + IntToStr(n) + ' pages';
end;

procedure TPrintForm.DoPreview(Sender: TObject);
begin
  CloseFlatPopups;
  if Assigned(Preview) then Preview(Current, Part.ItemIndex = 1);
end;

procedure TPrintForm.DoPrint(Sender: TObject);
begin
  if NoPrinters then
  begin
    Info.Caption := 'No printer was found: save a PDF instead';
    Exit;
  end;
  Chosen := paPrint;
  ModalResult := mrOk;
end;

procedure TPrintForm.DoPdf(Sender: TObject);
begin
  Chosen := paPdf;
  ModalResult := mrOk;
end;

function PrintDialog(Owner: TComponent; var Ps: TSheetPageSetup; var Selection: Boolean; HasSelection: Boolean;
  out Printer: string; out Copies: Integer; Counter: TPrintCountEvent; Preview: TPrintPreviewEvent): TPrintAction;
var
  f: TPrintForm;
  names: TStringList;
  def, i, k: Integer;
begin
  Printer := '';
  Copies := 1;
  f := TPrintForm.CreateNew(Owner);
  names := TStringList.Create;
  try
    f.Given := Ps;
    f.Counter := Counter;
    f.Preview := Preview;
    f.Chosen := paCancel;
    f.Scaled := False;
    f.Caption := 'Print';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(560);
    f.ClientHeight := S_(520);
    ThemeDialog(f);
    FlatLabel(f, 'Printer', S_(20), S_(18));
    f.Printers := TFlatCombo.Create(f);
    f.Printers.Parent := f;
    f.Printers.SetBounds(S_(130), S_(12), S_(300), S_(32));
    f.NoPrinters := not ListPrinters(names, def);
    if f.NoPrinters then f.Printers.Items.Add('(no printer found)') else f.Printers.Items.AddStrings(names);
    f.Printers.ItemIndex := Max(0, def);
    FlatLabel(f, 'Copies', S_(444), S_(18));
    f.Copies := FlatField(f, S_(500), S_(12), S_(50));
    f.Copies.Text := '1';
    FlatLabel(f, 'Print', S_(20), S_(66));
    f.Part := TFlatCombo.Create(f);
    f.Part.Parent := f;
    f.Part.SetBounds(S_(130), S_(60), S_(300), S_(32));
    f.Part.Items.Add('The whole sheet');
    f.Part.Items.Add('The selected cells');
    if HasSelection and Selection then f.Part.ItemIndex := 1 else f.Part.ItemIndex := 0;
    f.Part.OnSelect := @f.Changed;
    FlatLabel(f, 'Paper', S_(20), S_(114));
    f.Paper := TFlatCombo.Create(f);
    f.Paper.Parent := f;
    f.Paper.SetBounds(S_(130), S_(108), S_(140), S_(32));
    for i := 0 to High(PaperNames) do f.Paper.Items.Add(PaperNames[i]);
    f.Paper.ItemIndex := Ps.Paper;
    f.Paper.OnSelect := @f.Changed;
    f.Orient := TFlatCombo.Create(f);
    f.Orient.Parent := f;
    f.Orient.SetBounds(S_(290), S_(108), S_(140), S_(32));
    f.Orient.Items.Add('Portrait');
    f.Orient.Items.Add('Landscape');
    f.Orient.ItemIndex := Ord(Ps.Landscape);
    f.Orient.OnSelect := @f.Changed;
    FlatLabel(f, 'Scale', S_(20), S_(162));
    f.Scale := TFlatCombo.Create(f);
    f.Scale.Parent := f;
    f.Scale.SetBounds(S_(130), S_(156), S_(300), S_(32));
    for i := 0 to 8 do f.Scale.Items.Add(ScaleNames[i]);
    k := -1;
    if Ps.ScalePct > 0 then
    begin
      for i := 1 to 7 do if ScaleVals[i] = Ps.ScalePct then k := i;
    end
    else if (Ps.FitWide = 1) and (Ps.FitTall = 0) then k := 0
    else if (Ps.FitWide = 1) and (Ps.FitTall = 1) then k := 8;
    if k < 0 then
    begin
      { a setting of the file's that the list does not have }
      if Ps.ScalePct > 0 then f.Scale.Items.Add(IntToStr(Ps.ScalePct) + '%')
      else f.Scale.Items.Add(Format('Fit to %d pages wide, %d tall', [Ps.FitWide, Ps.FitTall]));
      k := f.Scale.Items.Count - 1;
    end;
    f.GivenScale := k;
    f.Scale.ItemIndex := k;
    f.Scale.OnSelect := @f.Changed;
    FlatLabel(f, 'Margins (mm)', S_(20), S_(210));
    f.Margin := FlatField(f, S_(130), S_(204), S_(170));
    f.Margin.Text := MarginText(Ps);
    f.Margin.OnChange := @f.Changed;
    f.Grid := TCheckBox.Create(f);
    f.Grid.Parent := f;
    f.Grid.Caption := 'Print the grid lines';
    f.Grid.Font.Height := -S_(15);
    f.Grid.SetBounds(S_(320), S_(208), S_(220), S_(24));
    f.Grid.Checked := Ps.Gridlines;
    f.Grid.OnClick := @f.Changed;
    FlatLabel(f, 'Header', S_(20), S_(258));
    f.Header := FlatField(f, S_(130), S_(252), S_(420));
    f.Header.Text := Ps.Header;
    f.Header.OnChange := @f.Changed;
    FlatLabel(f, 'Footer', S_(20), S_(306));
    f.Footer := FlatField(f, S_(130), S_(300), S_(420));
    f.Footer.Text := Ps.Footer;
    f.Footer.OnChange := @f.Changed;
    FlatLabel(f, '&&L &&C &&R left, centre, right   &&P page   &&N pages   &&D date   &&F file   &&A sheet', S_(20), S_(346));
    f.Info := FlatLabel(f, '', S_(20), S_(400));
    FlatButton(f, 'Preview', S_(20), S_(466), S_(100), False).OnClick := @f.DoPreview;
    FlatButton(f, 'Print', S_(250), S_(466), S_(90), True).OnClick := @f.DoPrint;
    FlatButton(f, 'Save PDF...', S_(348), S_(466), S_(110), False).OnClick := @f.DoPdf;
    FlatButton(f, 'Cancel', S_(466), S_(466), S_(84), False, mrCancel);
    f.Changed(nil);
    if f.ShowModal = mrOk then
    begin
      CloseFlatPopups;
      Ps := f.Current;
      Selection := f.Part.ItemIndex = 1;
      Printer := f.Printers.Text;
      Copies := Max(1, StrToIntDef(Trim(f.Copies.Text), 1));
      Result := f.Chosen;
    end
    else
    begin
      { what was chosen is remembered even when nothing is printed }
      CloseFlatPopups;
      Ps := f.Current;
      Result := paCancel;
    end;
  finally
    names.Free;
    f.Free;
  end;
end;

end.

unit uFmtDlg;
{$mode objfpc}{$H+}
{ Format Cells: the number format (a code, as in Excel), where the text sits in the cell, and how the letters look. }

interface

uses
  Classes, SysUtils, LCLType, Forms, Controls, StdCtrls, uTheme, uFlat, uStyles, uNumFmt;

{ the style of the active cell goes in, and comes back as chosen; False when the window is cancelled }
function FormatDialog(Owner: TComponent; var st: TCellStyle): Boolean;

const
  FormatCodes: array[0..18] of record Name, Code: string end = (
    (Name: 'General'; Code: ''),
    (Name: 'Whole number'; Code: '0'),
    (Name: 'Number'; Code: '0.00'),
    (Name: 'Thousands'; Code: '#,##0'),
    (Name: 'Thousands, decimals'; Code: '#,##0.00'),
    (Name: 'Negatives in red'; Code: '#,##0.00;[Red]-#,##0.00'),
    (Name: 'Negatives in brackets'; Code: '#,##0.00;(#,##0.00)'),
    (Name: 'Currency'; Code: '$#,##0.00'),
    (Name: 'Currency, negatives in red'; Code: '$#,##0.00;[Red]-$#,##0.00'),
    (Name: 'Accounting'; Code: '_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)'),
    (Name: 'Percent'; Code: '0%'),
    (Name: 'Percent, decimals'; Code: '0.00%'),
    (Name: 'Scientific'; Code: '0.00E+00'),
    (Name: 'Date'; Code: 'yyyy-mm-dd'),
    (Name: 'Date, month first'; Code: 'm/d/yyyy'),
    (Name: 'Date, short'; Code: 'd-mmm-yy'),
    (Name: 'Time'; Code: 'hh:mm:ss'),
    (Name: 'Date and time'; Code: 'yyyy-mm-dd hh:mm'),
    (Name: 'Text'; Code: '@'));

implementation

type
  TFmtWindow = class(TForm)
  public
    Kind: TFlatCombo;
    Code: TEdit;
    Sample: TLabel;
    procedure Picked(Sender: TObject);
    procedure Changed(Sender: TObject);
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TFmtWindow.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_ESCAPE then ModalResult := mrCancel
  else if Key = VK_RETURN then ModalResult := mrOk
  else Exit;
  Key := 0;
end;

procedure TFmtWindow.Picked(Sender: TObject);
begin
  if (Kind.ItemIndex >= 0) and (Kind.ItemIndex <= High(FormatCodes)) then Code.Text := FormatCodes[Kind.ItemIndex].Code;
end;

procedure TFmtWindow.Changed(Sender: TObject);
var
  v: Double;
  fmtTag: string;
begin
  if IsDateCode(Code.Text) then v := Now else v := -1234.567;
  if Pos('%', Code.Text) > 0 then v := 0.1234;
  if Code.Text = '' then Sample.Caption := 'Example:  ' + GeneralText(v)
  else if Code.Text = '@' then Sample.Caption := 'Example:  what is typed, as it is'
  else Sample.Caption := 'Example:  ' + FormatByCode(v, Code.Text, fmtTag);
end;

function FormatDialog(Owner: TComponent; var st: TCellStyle): Boolean;
var
  f: TFmtWindow;
  CH, CV: TFlatCombo;
  EIndent: TEdit;
  cWrap, cStrike, cBold, cItalic, cUnder, cLocked, cHide: TCheckBox;
  i: Integer;

  function Tick(const caption: string; x, y: Integer; checked: Boolean): TCheckBox;
  begin
    Result := TCheckBox.Create(f);
    Result.Parent := f;
    Result.Caption := caption;
    Result.Font.Height := -S_(15);
    Result.SetBounds(x, y, S_(170), S_(24));
    Result.Checked := checked;
  end;

  function Field(x, y, w: Integer; const text: string): TEdit;
  begin
    Result := TEdit.Create(f);
    Result.Parent := f;
    Result.Font.Height := -S_(15);
    Result.SetBounds(x, y, w, S_(30));
    Result.Text := text;
  end;

  function Combo(x, y, w: Integer): TFlatCombo;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(x, y, w, S_(32));
  end;

begin
  Result := False;
  f := TFmtWindow.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Format Cells';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(420);
    f.ClientHeight := S_(532);
    ThemeDialog(f);
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    FlatLabel(f, 'Number format', S_(20), S_(16));
    f.Kind := Combo(S_(20), S_(42), S_(380));
    for i := 0 to High(FormatCodes) do f.Kind.Items.Add(FormatCodes[i].Name);
    f.Kind.Items.Add('Custom');
    FlatLabel(f, 'Format code', S_(20), S_(84));
    f.Code := Field(S_(20), S_(108), S_(380), st.NumFmt);
    f.Sample := FlatLabel(f, '', S_(20), S_(146));
    f.Kind.ItemIndex := High(FormatCodes) + 1;
    for i := High(FormatCodes) downto 0 do
      if FormatCodes[i].Code = st.NumFmt then f.Kind.ItemIndex := i;
    f.Kind.OnSelect := @f.Picked;
    f.Code.OnChange := @f.Changed;
    f.Changed(nil);

    FlatLabel(f, 'Across', S_(20), S_(180));
    CH := Combo(S_(20), S_(204), S_(180));
    CH.Items.Add('General'); CH.Items.Add('Left'); CH.Items.Add('Centre'); CH.Items.Add('Right');
    CH.ItemIndex := Ord(st.HAlign);
    FlatLabel(f, 'Up and down', S_(220), S_(180));
    CV := Combo(S_(220), S_(204), S_(180));
    CV.Items.Add('Bottom'); CV.Items.Add('Top'); CV.Items.Add('Middle');
    case st.VAlign of
      vaTop: CV.ItemIndex := 1;
      vaMiddle: CV.ItemIndex := 2;
    else CV.ItemIndex := 0;
    end;
    FlatLabel(f, 'Indent', S_(20), S_(250));
    EIndent := Field(S_(20), S_(274), S_(80), IntToStr(st.Indent));
    cWrap := Tick('Wrap text', S_(220), S_(278), st.Wrap);

    cBold := Tick('Bold', S_(20), S_(330), st.Bold);
    cItalic := Tick('Italic', S_(220), S_(330), st.Italic);
    cUnder := Tick('Underline', S_(20), S_(362), st.Underline);
    cStrike := Tick('Strikethrough', S_(220), S_(362), st.Strike);

    FlatLabel(f, 'While the sheet is protected', S_(20), S_(404));
    cLocked := Tick('Locked', S_(20), S_(428), not st.Unlocked);
    cHide := Tick('Hide the formula', S_(220), S_(428), st.HideFormula);

    FlatButton(f, 'OK', S_(184), S_(478), S_(100), True, mrOk);
    FlatButton(f, 'Cancel', S_(300), S_(478), S_(100), False, mrCancel);
    if f.ShowModal <> mrOk then Exit;
    st.NumFmt := f.Code.Text;
    if SameText(st.NumFmt, 'General') then st.NumFmt := '';
    if CH.ItemIndex >= 0 then st.HAlign := THAlign(CH.ItemIndex);
    case CV.ItemIndex of
      1: st.VAlign := vaTop;
      2: st.VAlign := vaMiddle;
      0: st.VAlign := vaBottom;
    end;
    st.Indent := StrToIntDef(Trim(EIndent.Text), st.Indent);
    if st.Indent < 0 then st.Indent := 0;
    if st.Indent > 15 then st.Indent := 15;
    st.Wrap := cWrap.Checked;
    st.Bold := cBold.Checked;
    st.Italic := cItalic.Checked;
    st.Underline := cUnder.Checked;
    st.Strike := cStrike.Checked;
    st.Unlocked := not cLocked.Checked;
    st.HideFormula := cHide.Checked;
    Result := True;
  finally
    f.Free;
  end;
end;

end.

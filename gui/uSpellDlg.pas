unit uSpellDlg;
{$mode objfpc}{$H+}
{ The Spelling window: one word that is not in the dictionary at a time. }

interface

uses
  Classes, SysUtils, Forms, Controls, StdCtrls, BCButton, uTheme, uFlat;

type
  TSpellAnswer = (saClose, saIgnore, saIgnoreAll, saReplace, saReplaceAll, saAdd);

{ word is in the cell at where_; on an answer to replace, change holds the word to put in its place }
function SpellDialog(Owner: TComponent; const word, where_, text_: string; suggestions: TStrings; out change: string): TSpellAnswer;

implementation

type
  TSpellForm = class(TForm)
  public
    List: TFlatListView;
    EWord: TEdit;
    Words: TStrings;
    Answer: TSpellAnswer;
    procedure Picked(Sender: TObject);
    procedure Pressed(Sender: TObject);
  end;

procedure TSpellForm.Picked(Sender: TObject);
begin
  if (List.ItemIndex >= 0) and (List.ItemIndex < Words.Count) then EWord.Text := Words[List.ItemIndex];
end;

procedure TSpellForm.Pressed(Sender: TObject);
begin
  Answer := TSpellAnswer(TComponent(Sender).Tag);
  ModalResult := mrOk;
end;

function SpellDialog(Owner: TComponent; const word, where_, text_: string; suggestions: TStrings; out change: string): TSpellAnswer;
var
  f: TSpellForm;
  i: Integer;
  shown: string;

  procedure Button_(const caption: string; y: Integer; a: TSpellAnswer; primary: Boolean);
  var
    b: TBCButton;
  begin
    b := FlatButton(f, caption, S_(360), S_(y), S_(130), primary);
    b.Tag := Ord(a);
    b.OnClick := @f.Pressed;
  end;

begin
  f := TSpellForm.CreateNew(Owner);
  try
    f.Scaled := False;
    f.Caption := 'Spelling';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(510);
    f.ClientHeight := S_(390);
    ThemeDialog(f);
    f.Words := suggestions;
    f.Answer := saClose;
    shown := text_;
    if Length(shown) > 70 then shown := Copy(shown, 1, 67) + '...';
    FlatLabel(f, 'Not in the dictionary, in ' + where_ + ':  ' + word, S_(20), S_(14));
    FlatLabel(f, shown, S_(20), S_(40));
    FlatLabel(f, 'Change to', S_(20), S_(78));
    f.EWord := FlatField(f, S_(20), S_(100), S_(320));
    if suggestions.Count > 0 then f.EWord.Text := suggestions[0] else f.EWord.Text := word;
    FlatLabel(f, 'Suggestions', S_(20), S_(142));
    f.List := TFlatListView.Create(f);
    f.List.Parent := f;
    f.List.SetBounds(S_(20), S_(166), S_(320), S_(200));
    for i := 0 to suggestions.Count - 1 do f.List.Add(suggestions[i]);
    if suggestions.Count > 0 then f.List.ItemIndex := 0;
    f.List.OnSelect := @f.Picked;
    Button_('Change', 100, saReplace, True);
    Button_('Change All', 140, saReplaceAll, False);
    Button_('Ignore', 190, saIgnore, False);
    Button_('Ignore All', 230, saIgnoreAll, False);
    Button_('Add to Words', 280, saAdd, False);
    FlatButton(f, 'Close', S_(360), S_(330), S_(130), False, mrCancel);
    f.ActiveControl := f.EWord;
    f.ShowModal;
    CloseFlatPopups;
    Result := f.Answer;
    change := f.EWord.Text;
  finally
    f.Free;
  end;
end;

end.

unit uSpell;
{$mode objfpc}{$H+}
{ Spelling, checked with the hunspell library and dictionaries of the system when they are there.  The words the user
  adds are kept in a file of their own. }

interface

uses
  Classes, SysUtils;

type
  TSpellWord = record
    Start, Len: Integer;        { in bytes of the text }
    Text: string;
  end;
  TSpellWords = array of TSpellWord;

  TSpeller = class
  private
    FLib: PtrUInt;
    FHandle: Pointer;
    FExtra, FIgnored: TStringList;
    FUserFile: string;
  public
    constructor Create(const userFile: string);
    destructor Destroy; override;
    { '' when the library and a dictionary are loaded, else what is missing }
    function Open: string;
    function Good(const word: string): Boolean;
    procedure Suggest(const word: string; list: TStrings);
    procedure IgnoreAll(const word: string);
    procedure Add(const word: string);          { kept from now on }
  end;

{ the words of a text that are worth checking: not numbers, codes, capitals only, addresses of mail or the web }
function SpellWords(const s: string): TSpellWords;

implementation

uses
  dynlibs, ctypes;

type
  PPAnsiChar_ = ^PAnsiChar;

var
  HCreate: function(aff, dic: PAnsiChar): Pointer; cdecl;
  HDestroy: procedure(h: Pointer); cdecl;
  HSpell: function(h: Pointer; word: PAnsiChar): cint; cdecl;
  HSuggest: function(h: Pointer; var list: PPAnsiChar_; word: PAnsiChar): cint; cdecl;
  HFreeList: procedure(h: Pointer; var list: PPAnsiChar_; n: cint); cdecl;

function SpellWords(const s: string): TSpellWords;
var
  i, j, n, start, k: Integer;
  token: string;

  function Separator(at: Integer; out len: Integer): Boolean;
  begin
    len := 1;
    if s[at] in [' ', #9, #10, #13] then exit(True);
    Result := False;
  end;

  { a letter, an apostrophe between letters, or part of a letter beyond ASCII; the dashes and quotes of U+2000 are not }
  function Letter(at: Integer): Boolean;
  begin
    if s[at] in ['A'..'Z', 'a'..'z'] then exit(True);
    if s[at] = '''' then exit((at > 1) and (at < Length(s)) and Letter(at - 1) and Letter(at + 1));
    if Ord(s[at]) < 128 then exit(False);
    Result := True;
    if (s[at] = #$E2) and (at < Length(s)) and (s[at + 1] in [#$80, #$81]) then Result := False;
    if (at > 1) and (s[at - 1] = #$E2) and (s[at] in [#$80, #$81]) then Result := False;
    if (at > 2) and (s[at - 2] = #$E2) and (s[at - 1] in [#$80, #$81]) then Result := False;
    if (s[at] = #$C2) or ((at > 1) and (s[at - 1] = #$C2)) then Result := False;
  end;

  function Capitals(const w: string): Boolean;
  var
    c: Char;
  begin
    for c in w do
      if c in ['a'..'z'] then exit(False);
    Result := True;
  end;

begin
  Result := nil;
  n := 0;
  i := 1;
  while i <= Length(s) do
  begin
    if Separator(i, k) then begin Inc(i, k); continue; end;
    { a run without spaces: an address or a code is left alone as a whole }
    j := i;
    while (j <= Length(s)) and not Separator(j, k) do Inc(j);
    token := Copy(s, i, j - i);
    if (Pos('@', token) = 0) and (Pos('://', token) = 0) and (Pos('www.', LowerCase(token)) = 0) and (Pos('\', token) = 0) then
    begin
      start := i;
      while start < j do
      begin
        if not (Letter(start) or (s[start] in ['0'..'9', '_'])) then begin Inc(start); continue; end;
        k := start;
        while (k < j) and (Letter(k) or (s[k] in ['0'..'9', '_'])) do Inc(k);
        token := Copy(s, start, k - start);
        if (Length(token) > 1) and (LastDelimiter('0123456789_', token) = 0) and not Capitals(token) then
        begin
          SetLength(Result, n + 1);
          Result[n].Start := start;
          Result[n].Len := k - start;
          Result[n].Text := token;
          Inc(n);
        end;
        start := k;
      end;
    end;
    i := j;
  end;
end;

constructor TSpeller.Create(const userFile: string);
begin
  FUserFile := userFile;
  FExtra := TStringList.Create;
  FIgnored := TStringList.Create;
  FIgnored.Sorted := True;
  FIgnored.CaseSensitive := True;
  if FileExists(FUserFile) then
    try
      FExtra.LoadFromFile(FUserFile);
    except
      FExtra.Clear;
    end;
end;

destructor TSpeller.Destroy;
begin
  if FHandle <> nil then HDestroy(FHandle);
  if FLib <> 0 then UnloadLibrary(FLib);
  FExtra.Free;
  FIgnored.Free;
  inherited Destroy;
end;

function TSpeller.Open: string;
const
  Libs: array[0..3] of string = ('libhunspell-1.7.so.0', 'libhunspell-1.7.so', 'libhunspell-1.6.so.0', 'libhunspell-1.7-0.dll');
  Dirs: array[0..1] of string = ('/usr/share/hunspell/', '/usr/share/myspell/');
var
  i: Integer;
  lang, base: string;
begin
  Result := '';
  if FHandle <> nil then exit;
  for i := 0 to High(Libs) do
  begin
    FLib := LoadLibrary(Libs[i]);
    if FLib <> 0 then break;
  end;
  if FLib = 0 then exit('Spelling needs the hunspell library (the package libhunspell-1.7-0), which is not installed.');
  Pointer(HCreate) := GetProcedureAddress(FLib, 'Hunspell_create');
  Pointer(HDestroy) := GetProcedureAddress(FLib, 'Hunspell_destroy');
  Pointer(HSpell) := GetProcedureAddress(FLib, 'Hunspell_spell');
  Pointer(HSuggest) := GetProcedureAddress(FLib, 'Hunspell_suggest');
  Pointer(HFreeList) := GetProcedureAddress(FLib, 'Hunspell_free_list');
  if (Pointer(HCreate) = nil) or (Pointer(HSpell) = nil) or (Pointer(HSuggest) = nil) or (Pointer(HDestroy) = nil) or
    (Pointer(HFreeList) = nil) then exit('The hunspell library cannot be used.');
  { the dictionary of the user's language, else US English }
  lang := GetEnvironmentVariable('LANG');
  if Pos('.', lang) > 0 then lang := Copy(lang, 1, Pos('.', lang) - 1);
  base := '';
  for i := 0 to High(Dirs) do
    if (base = '') and (lang <> '') and FileExists(Dirs[i] + lang + '.dic') then base := Dirs[i] + lang;
  for i := 0 to High(Dirs) do
    if (base = '') and FileExists(Dirs[i] + 'en_US.dic') then base := Dirs[i] + 'en_US';
  if base = '' then exit('Spelling needs a dictionary (the package hunspell-en-us), which is not installed.');
  FHandle := HCreate(PAnsiChar(base + '.aff'), PAnsiChar(base + '.dic'));
  if FHandle = nil then Result := 'The dictionary cannot be read.';
end;

function TSpeller.Good(const word: string): Boolean;
var
  w: string;
begin
  w := StringReplace(word, #$E2#$80#$99, '''', [rfReplaceAll]);
  Result := (FHandle = nil) or (FIgnored.IndexOf(w) >= 0) or (FExtra.IndexOf(w) >= 0) or (HSpell(FHandle, PAnsiChar(w)) <> 0);
end;

procedure TSpeller.Suggest(const word: string; list: TStrings);
var
  p: PPAnsiChar_;
  n, i: cint;
begin
  list.Clear;
  if FHandle = nil then exit;
  p := nil;
  n := HSuggest(FHandle, p, PAnsiChar(StringReplace(word, #$E2#$80#$99, '''', [rfReplaceAll])));
  for i := 0 to n - 1 do
    if i < 12 then list.Add(StrPas(p[i]));
  if n > 0 then HFreeList(FHandle, p, n);
end;

procedure TSpeller.IgnoreAll(const word: string);
begin
  FIgnored.Add(StringReplace(word, #$E2#$80#$99, '''', [rfReplaceAll]));
end;

procedure TSpeller.Add(const word: string);
begin
  FExtra.Add(StringReplace(word, #$E2#$80#$99, '''', [rfReplaceAll]));
  try
    ForceDirectories(ExtractFileDir(FUserFile));
    FExtra.SaveToFile(FUserFile);
  except
    { kept for this run only }
  end;
end;

end.

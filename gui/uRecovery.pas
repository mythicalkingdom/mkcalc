{ mkcalc - recovery copies of unsaved work.
  Copyright (C) 2026 The mkcalc authors

  This program is free software: you can redistribute it and/or modify
  it under the terms of the GNU General Public License as published by
  the Free Software Foundation, either version 3 of the License, or
  (at your option) any later version.

  This program is distributed in the hope that it will be useful,
  but WITHOUT ANY WARRANTY; without even the implied warranty of
  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
  GNU General Public License for more details.

  You should have received a copy of the GNU General Public License
  along with this program.  If not, see <https://www.gnu.org/licenses/>. }

{ Each running program writes copies of its workbooks with unsaved changes into one folder, under names starting with
  its own mark, and holds <mark>.lock open while it runs.  Copies whose lock is free belong to a program that did not
  close them: they are offered at the next start.  A copy is <mark>-<number>.ods|xlsx|xlsm beside <mark>-<number>.info
  (the name of the workbook's own file, empty when it has none). }
unit uRecovery;
{$mode objfpc}{$H+}

interface

uses Classes;

type
  TRecoveryCopy = record
    Data, Info, Name: string;        { the copy, its .info and the workbook's own file }
    Saved: TDateTime;
  end;

  TRecovery = class
  private
    FDir, FMark: string;
    FLock: THandle;
    FTaken: TStringList;             { marks of dead programs this one has claimed, with their lock handles }
    procedure Claim;
  public
    constructor Create(const dir: string);
    destructor Destroy; override;    { a normal end: this program's copies are removed }
    { where copy n goes; ext with its dot }
    function CopyPath(n: Integer; const ext: string): string;
    procedure Note(n: Integer; const ownFile: string);
    procedure Discard(n: Integer);
    { the copies left by programs that are gone; they stay claimed by this one until Done }
    function Left(out list: array of TRecoveryCopy): Integer;
    procedure Remove(const c: TRecoveryCopy);
    property Dir: string read FDir;
    property Mark: string read FMark;
  end;

implementation

uses SysUtils {$ifdef unix}, BaseUnix{$endif};

constructor TRecovery.Create(const dir: string);
begin
  FDir := IncludeTrailingPathDelimiter(dir);
  ForceDirectories(FDir);
  {$ifdef unix} FpChmod(ExcludeTrailingPathDelimiter(FDir), &700); {$endif}      { the copies hold the user's data }
  FTaken := TStringList.Create;
  FMark := FormatDateTime('yyyymmddhhnnsszzz', Now) + 'p' + IntToStr(GetProcessID);
  FLock := FileCreate(FDir + FMark + '.lock');
  if FLock <> THandle(-1) then
  begin
    FileClose(FLock);
    FLock := FileOpen(FDir + FMark + '.lock', fmOpenReadWrite or fmShareExclusive);
  end;
end;

destructor TRecovery.Destroy;
var
  i: Integer;
  f: TSearchRec;
begin
  if FindFirst(FDir + FMark + '-*', faAnyFile, f) = 0 then
    repeat
      DeleteFile(FDir + f.Name);
    until FindNext(f) <> 0;
  FindClose(f);
  if FLock <> THandle(-1) then FileClose(FLock);
  DeleteFile(FDir + FMark + '.lock');
  { claimed and not dealt with: let go of, and offered again another time }
  for i := 0 to FTaken.Count - 1 do FileClose(THandle(PtrInt(FTaken.Objects[i])));
  FTaken.Free;
  inherited;
end;

function TRecovery.CopyPath(n: Integer; const ext: string): string;
begin
  Result := FDir + FMark + '-' + IntToStr(n) + ext;
end;

procedure TRecovery.Note(n: Integer; const ownFile: string);
var
  s: TStringList;
begin
  s := TStringList.Create;
  try
    s.Add(ownFile);
    s.SaveToFile(FDir + FMark + '-' + IntToStr(n) + '.info');
  finally
    s.Free;
  end;
end;

procedure TRecovery.Discard(n: Integer);
const
  Exts: array[0..3] of string = ('.info', '.ods', '.xlsx', '.xlsm');
var
  e: string;
begin
  for e in Exts do
    if FileExists(CopyPath(n, e)) then DeleteFile(CopyPath(n, e));
end;

procedure TRecovery.Claim;
var
  f: TSearchRec;
  who: string;
  h: THandle;
begin
  if FindFirst(FDir + '*.lock', faAnyFile, f) = 0 then
    repeat
      who := ChangeFileExt(f.Name, '');
      if (who = FMark) or (FTaken.IndexOf(who) >= 0) then continue;
      h := FileOpen(FDir + f.Name, fmOpenReadWrite or fmShareExclusive);
      if h <> THandle(-1) then FTaken.AddObject(who, TObject(PtrInt(h)));     { else: its program is running }
    until FindNext(f) <> 0;
  FindClose(f);
end;

function TRecovery.Left(out list: array of TRecoveryCopy): Integer;
const
  Exts: array[0..2] of string = ('.ods', '.xlsx', '.xlsm');
var
  i: Integer;
  f: TSearchRec;
  base, e: string;
  s: TStringList;
  c: TRecoveryCopy;
  any: Boolean;
begin
  Result := 0;
  Claim;
  for i := FTaken.Count - 1 downto 0 do
  begin
    any := False;
    if FindFirst(FDir + FTaken[i] + '-*.info', faAnyFile, f) = 0 then
      repeat
        base := FDir + ChangeFileExt(f.Name, '');
        c := Default(TRecoveryCopy);
        c.Info := FDir + f.Name;
        for e in Exts do
          if FileExists(base + e) then c.Data := base + e;
        if c.Data = '' then begin DeleteFile(c.Info); continue; end;
        any := True;
        s := TStringList.Create;
        try
          s.LoadFromFile(c.Info);
          if s.Count > 0 then c.Name := s[0];
        finally
          s.Free;
        end;
        FileAge(c.Data, c.Saved);
        if Result <= High(list) then
        begin
          list[Result] := c;
          Inc(Result);
        end;
      until FindNext(f) <> 0;
    FindClose(f);
    if not any then
    begin
      { a program that left nothing behind }
      FileClose(THandle(PtrInt(FTaken.Objects[i])));
      DeleteFile(FDir + FTaken[i] + '.lock');
      FTaken.Delete(i);
    end;
  end;
end;

procedure TRecovery.Remove(const c: TRecoveryCopy);
begin
  DeleteFile(c.Data);
  DeleteFile(c.Info);
end;

end.

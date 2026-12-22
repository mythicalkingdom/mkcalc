unit uDbConn;
{$mode objfpc}{$H+}
{ The user's database connections, and which queries from files the user has agreed to run.  Both live in
  the settings folder, never in a workbook.  (Passwords, when there are databases that need them, go to
  the desktop's keyring and not here.) }

interface

uses
  Classes, SysUtils, uStyles, uQuery;

type
  TDbConn = record
    Name, Kind: string;           { Kind: 'sqlite' }
    Path: string;                 { the database file of SQLite }
  end;
  TDbConnArray = array of TDbConn;

function LoadConnections(const dir: string): TDbConnArray;
procedure SaveConnections(const dir: string; const list: TDbConnArray);
function FindConnection(const list: TDbConnArray; const name: string): Integer;

{ a query is trusted as long as its SQL and the database it goes to stay the same }
function QueryTrusted(const dir: string; const q: TQueryDef; const conn: TDbConn): Boolean;
procedure TrustQuery(const dir: string; const q: TQueryDef; const conn: TDbConn);

function DialectOf(const kind: string): TSqlDialect;
function RunOnConnection(const conn: TDbConn; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck): TQueryResult;

implementation

uses IniFiles, md5, uQuerySqlite;

function ConnFile(const dir: string): string;
begin
  Result := IncludeTrailingPathDelimiter(dir) + 'connections.ini';
end;

function TrustFile(const dir: string): string;
begin
  Result := IncludeTrailingPathDelimiter(dir) + 'trusted-queries.txt';
end;

function LoadConnections(const dir: string): TDbConnArray;
var
  ini: TMemIniFile;
  names: TStringList;
  i, n: Integer;
begin
  Result := nil;
  if not FileExists(ConnFile(dir)) then exit;
  ini := TMemIniFile.Create(ConnFile(dir));
  names := TStringList.Create;
  try
    ini.ReadSections(names);
    n := 0;
    SetLength(Result, names.Count);
    for i := 0 to names.Count - 1 do
    begin
      Result[n].Name := names[i];
      Result[n].Kind := ini.ReadString(names[i], 'kind', 'sqlite');
      Result[n].Path := ini.ReadString(names[i], 'path', '');
      Inc(n);
    end;
  finally
    names.Free;
    ini.Free;
  end;
end;

procedure SaveConnections(const dir: string; const list: TDbConnArray);
var
  ini: TMemIniFile;
  i: Integer;
begin
  ForceDirectories(dir);
  ini := TMemIniFile.Create(ConnFile(dir));
  try
    ini.Clear;
    for i := 0 to High(list) do
    begin
      ini.WriteString(list[i].Name, 'kind', list[i].Kind);
      ini.WriteString(list[i].Name, 'path', list[i].Path);
    end;
    ini.UpdateFile;
  finally
    ini.Free;
  end;
end;

function FindConnection(const list: TDbConnArray; const name: string): Integer;
var
  i: Integer;
begin
  for i := 0 to High(list) do
    if SameText(list[i].Name, name) then exit(i);
  Result := -1;
end;

function Print(const q: TQueryDef; const conn: TDbConn): string;
begin
  Result := MD5Print(MD5String(q.Sql + #0 + conn.Name + #0 + conn.Kind + #0 + conn.Path));
end;

function QueryTrusted(const dir: string; const q: TQueryDef; const conn: TDbConn): Boolean;
var
  sl: TStringList;
begin
  if not FileExists(TrustFile(dir)) then exit(False);
  sl := TStringList.Create;
  try
    sl.LoadFromFile(TrustFile(dir));
    Result := sl.IndexOf(Print(q, conn)) >= 0;
  finally
    sl.Free;
  end;
end;

procedure TrustQuery(const dir: string; const q: TQueryDef; const conn: TDbConn);
var
  sl: TStringList;
begin
  if QueryTrusted(dir, q, conn) then exit;
  ForceDirectories(dir);
  sl := TStringList.Create;
  try
    if FileExists(TrustFile(dir)) then sl.LoadFromFile(TrustFile(dir));
    sl.Add(Print(q, conn));
    sl.SaveToFile(TrustFile(dir));
  finally
    sl.Free;
  end;
end;

function DialectOf(const kind: string): TSqlDialect;
begin
  if kind = 'postgresql' then Result := sdPostgres else Result := sdSqlite;
end;

function RunOnConnection(const conn: TDbConn; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck): TQueryResult;
begin
  if conn.Kind = 'sqlite' then exit(RunSqlite(conn.Path, sql, values, limit, cancel));
  Result := Default(TQueryResult);
  Result.Error := 'This version cannot use ' + conn.Kind + ' databases.';
end;

end.

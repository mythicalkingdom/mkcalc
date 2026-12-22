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
    Name, Kind: string;           { Kind: 'sqlite', 'postgresql' or 'mysql' (MariaDB too) }
    Path: string;                 { the database file of SQLite }
    Host: string;                 { PostgreSQL; '' the local socket }
    Port: Integer;                { 0 the usual one }
    Database, User: string;
    SslMode: string;              { '' prefer }
    AskPassword: Boolean;         { do not keep it in the keyring }
  end;
  TDbConnArray = array of TDbConn;

function LoadConnections(const dir: string): TDbConnArray;
procedure SaveConnections(const dir: string; const list: TDbConnArray);
function FindConnection(const list: TDbConnArray; const name: string): Integer;

{ a query is trusted as long as its SQL and the database it goes to stay the same }
function QueryTrusted(const dir: string; const q: TQueryDef; const conn: TDbConn): Boolean;
procedure TrustQuery(const dir: string; const q: TQueryDef; const conn: TDbConn);
{ the same for anything else a file may ask to have run: what is agreed to is told apart by its text }
function IsTrusted(const dir, what: string): Boolean;
procedure Trust(const dir, what: string);

function DialectOf(const kind: string): TSqlDialect;
{ who the password belongs to; '' for a database that has none }
function AccountOf(const conn: TDbConn): string;

{ needPassword: the server asked for one that was not given, or refused the one given }
function RunOnConnection(const conn: TDbConn; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; const password: string; out needPassword: Boolean; ownSql: Boolean = False): TQueryResult;

implementation

uses IniFiles, md5, uQuerySqlite, uQueryPg, uQueryMy;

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
      Result[n].Host := ini.ReadString(names[i], 'host', '');
      Result[n].Port := ini.ReadInteger(names[i], 'port', 0);
      Result[n].Database := ini.ReadString(names[i], 'database', '');
      Result[n].User := ini.ReadString(names[i], 'user', '');
      Result[n].SslMode := ini.ReadString(names[i], 'sslmode', '');
      Result[n].AskPassword := ini.ReadString(names[i], 'password', 'keyring') = 'ask';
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
      if list[i].Kind = 'sqlite' then ini.WriteString(list[i].Name, 'path', list[i].Path)
      else
      begin
        ini.WriteString(list[i].Name, 'host', list[i].Host);
        ini.WriteInteger(list[i].Name, 'port', list[i].Port);
        ini.WriteString(list[i].Name, 'database', list[i].Database);
        ini.WriteString(list[i].Name, 'user', list[i].User);
        ini.WriteString(list[i].Name, 'sslmode', list[i].SslMode);
        if list[i].AskPassword then ini.WriteString(list[i].Name, 'password', 'ask')
        else ini.WriteString(list[i].Name, 'password', 'keyring');
      end;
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
  Result := MD5Print(MD5String(q.Sql + #0 + conn.Name + #0 + conn.Kind + #0 + conn.Path + #0 + AccountOf(conn)));
end;

function ListedIn(const dir, mark: string): Boolean;
var
  sl: TStringList;
begin
  if not FileExists(TrustFile(dir)) then exit(False);
  sl := TStringList.Create;
  try
    sl.LoadFromFile(TrustFile(dir));
    Result := sl.IndexOf(mark) >= 0;
  finally
    sl.Free;
  end;
end;

procedure ListIn(const dir, mark: string);
var
  sl: TStringList;
begin
  if ListedIn(dir, mark) then exit;
  ForceDirectories(dir);
  sl := TStringList.Create;
  try
    if FileExists(TrustFile(dir)) then sl.LoadFromFile(TrustFile(dir));
    sl.Add(mark);
    sl.SaveToFile(TrustFile(dir));
  finally
    sl.Free;
  end;
end;

function QueryTrusted(const dir: string; const q: TQueryDef; const conn: TDbConn): Boolean;
begin
  Result := ListedIn(dir, Print(q, conn));
end;

procedure TrustQuery(const dir: string; const q: TQueryDef; const conn: TDbConn);
begin
  ListIn(dir, Print(q, conn));
end;

function IsTrusted(const dir, what: string): Boolean;
begin
  Result := ListedIn(dir, MD5Print(MD5String(what)));
end;

procedure Trust(const dir, what: string);
begin
  ListIn(dir, MD5Print(MD5String(what)));
end;

function DialectOf(const kind: string): TSqlDialect;
begin
  if kind = 'postgresql' then Result := sdPostgres
  else if kind = 'mysql' then Result := sdMysql
  else Result := sdSqlite;
end;

function AccountOf(const conn: TDbConn): string;
begin
  if (conn.Kind <> 'postgresql') and (conn.Kind <> 'mysql') then exit('');
  Result := conn.User + '@' + conn.Host + ':' + IntToStr(conn.Port) + '/' + conn.Database;
  if conn.Kind = 'mysql' then Result := 'mysql:' + Result;
end;

function RunOnConnection(const conn: TDbConn; const sql: string; const values: TQueryValues; limit: Integer;
  cancel: TCancelCheck; const password: string; out needPassword: Boolean; ownSql: Boolean): TQueryResult;
var
  server: TPgServer;
  my: TMyServer;
begin
  needPassword := False;
  if conn.Kind = 'sqlite' then exit(RunSqlite(conn.Path, sql, values, limit, cancel, ownSql));
  if conn.Kind = 'postgresql' then
  begin
    server := Default(TPgServer);
    server.Host := conn.Host;
    server.Port := conn.Port;
    server.Database := conn.Database;
    server.User := conn.User;
    server.Password := password;
    server.SslMode := conn.SslMode;
    Result := RunPostgres(server, sql, values, limit, cancel, needPassword);
    if not Result.Ok and (Pos('password authentication failed', Result.Error) > 0) then needPassword := True;
    exit;
  end;
  if conn.Kind = 'mysql' then
  begin
    my := Default(TMyServer);
    my.Host := conn.Host;
    my.Port := conn.Port;
    my.Database := conn.Database;
    my.User := conn.User;
    my.Password := password;
    my.SslMode := conn.SslMode;
    exit(RunMysql(my, sql, values, limit, cancel, needPassword));
  end;
  Result := Default(TQueryResult);
  Result.Error := 'This version cannot use ' + conn.Kind + ' databases.';
end;

end.

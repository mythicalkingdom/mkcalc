unit uDbConn;
{$mode objfpc}{$H+}
{ The user's database connections, and which queries from files the user has agreed to run.  Neither is ever in a
  workbook.  The list of connections is mkdb's, one for the MK programs (mkdata shows the same); what has been agreed
  to is mkcalc's own.  Passwords are in the desktop's keyring. }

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

{ dir: mkcalc's settings folder.  In its usual place the shared list is used }
function LoadConnections(const dir: string): TDbConnArray;
{ the list as a whole }
procedure SaveConnections(const dir: string; const list: TDbConnArray);
{ only what was changed from was to now, so that what another program has added meanwhile stays }
procedure SaveChanged(const dir: string; const was, now: TDbConnArray);

{ the password kept in the keyring, '' none }
function PasswordOf(const conn: TDbConn): string;
function KeepPassword(const conn: TDbConn; const labelText, password: string; out why: string): Boolean;
procedure DropPassword(const conn: TDbConn);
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

uses IniFiles, md5, uDbSession, uDbConnList, uQuerySqlite, uQueryPg, uQueryMy;

function TrustFile(const dir: string): string;
begin
  Result := IncludeTrailingPathDelimiter(dir) + 'trusted-queries.txt';
end;

{ the record mkdb keeps: the file of SQLite is its database, and a file has no server }
function ToShared(const c: uDbConn.TDbConn): TDbSaved;
begin
  Result := Default(TDbSaved);
  Result.Name := c.Name;
  if c.Kind = 'sqlite' then
  begin
    Result.Conn.Kind := skSqlite;
    Result.Conn.Database := c.Path;
    exit;
  end;
  if c.Kind = 'mysql' then Result.Conn.Kind := skMysql else Result.Conn.Kind := skPostgres;
  Result.Conn.Host := c.Host;
  Result.Conn.Port := c.Port;
  Result.Conn.Database := c.Database;
  Result.Conn.User := c.User;
  Result.Conn.SslMode := c.SslMode;
  Result.AskPassword := c.AskPassword;
end;

function FromShared(const s: TDbSaved): uDbConn.TDbConn;
begin
  Result := Default(uDbConn.TDbConn);
  Result.Name := s.Name;
  case s.Conn.Kind of
    skSqlite:
      begin
        Result.Kind := 'sqlite';
        Result.Path := s.Conn.Database;
        exit;
      end;
    skMysql: Result.Kind := 'mysql';
  else
    Result.Kind := 'postgresql';
  end;
  Result.Host := s.Conn.Host;
  Result.Port := s.Conn.Port;
  Result.Database := s.Conn.Database;
  Result.User := s.Conn.User;
  Result.SslMode := s.Conn.SslMode;
  Result.AskPassword := s.AskPassword;
end;

function LoadConnections(const dir: string): TDbConnArray;
var
  list: TDbSavedList;
  i: Integer;
begin
  list := uDbConnList.LoadConnections(ConnectionsFileFor(dir));
  Result := nil;
  SetLength(Result, Length(list));
  for i := 0 to High(list) do Result[i] := FromShared(list[i]);
end;

procedure SaveConnections(const dir: string; const list: TDbConnArray);
var
  out_: TDbSavedList;
  i: Integer;
begin
  out_ := nil;
  SetLength(out_, Length(list));
  for i := 0 to High(list) do out_[i] := ToShared(list[i]);
  uDbConnList.SaveConnections(ConnectionsFileFor(dir), out_);
end;

function Same(const a, b: uDbConn.TDbConn): Boolean;
var
  x, y: TDbSaved;
begin
  x := ToShared(a);
  y := ToShared(b);
  Result := (x.Name = y.Name) and (x.Conn.Kind = y.Conn.Kind) and (x.Conn.Host = y.Conn.Host) and
    (x.Conn.Port = y.Conn.Port) and (x.Conn.Database = y.Conn.Database) and (x.Conn.User = y.Conn.User) and
    (x.Conn.SslMode = y.Conn.SslMode) and (x.AskPassword = y.AskPassword);
end;

procedure SaveChanged(const dir: string; const was, now: TDbConnArray);
var
  file_: string;
  list: TDbSavedList;
  i, k: Integer;
begin
  file_ := ConnectionsFileFor(dir);
  list := uDbConnList.LoadConnections(file_);
  for i := 0 to High(was) do
    if FindConnection(now, was[i].Name) < 0 then
    begin
      k := ConnectionIndex(list, was[i].Name);
      if k >= 0 then Delete(list, k, 1);
    end;
  for i := 0 to High(now) do
  begin
    k := FindConnection(was, now[i].Name);
    if (k >= 0) and Same(was[k], now[i]) then continue;
    k := ConnectionIndex(list, now[i].Name);
    if k < 0 then Insert(ToShared(now[i]), list, Length(list)) else list[k] := ToShared(now[i]);
  end;
  uDbConnList.SaveConnections(file_, list);
end;

function PasswordOf(const conn: TDbConn): string;
begin
  Result := SavedPassword(ToShared(conn).Conn);
end;

function KeepPassword(const conn: TDbConn; const labelText, password: string; out why: string): Boolean;
begin
  Result := StorePassword(ToShared(conn).Conn, labelText, password, why);
end;

procedure DropPassword(const conn: TDbConn);
begin
  ForgetPassword(ToShared(conn).Conn);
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

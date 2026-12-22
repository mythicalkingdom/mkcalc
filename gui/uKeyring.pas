unit uKeyring;
{$mode objfpc}{$H+}
{ Database passwords in the desktop's keyring (the Secret Service, through libsecret, which is loaded when
  first used).  A password belongs to an account "user@host:port/database", so it is only ever offered to
  the server it was given for.  Nothing is written to a file.  On other systems than Linux there is no
  keyring here yet (Windows: its Credential Manager would go here). }

interface

function KeyringAvailable: Boolean;
{ '' when there is none, or no keyring }
function KeyringLookup(const account: string): string;
{ why: what the keyring said when it did not take it }
function KeyringStore(const account, labelText, password: string; out why: string): Boolean;
procedure KeyringForget(const account: string);

implementation

{$IFDEF LINUX}
uses SysUtils, dynlibs;

type
  {$PACKRECORDS C}
  TSchemaAttribute = record
    Name: PAnsiChar;
    Kind: LongInt;                  { 0: a text }
  end;
  TSchema = record
    Name: PAnsiChar;
    Flags: LongInt;
    Attributes: array[0..31] of TSchemaAttribute;
    Reserved: LongInt;
    Reserved1, Reserved2, Reserved3, Reserved4, Reserved5, Reserved6, Reserved7: Pointer;
  end;
  {$PACKRECORDS DEFAULT}

var
  Tried: Boolean = False;
  Ready: Boolean = False;
  Schema: TSchema;
  secret_store: function(schema, attributes: Pointer; collection, labelText, password: PAnsiChar; cancellable: Pointer; error: PPointer): LongInt; cdecl;
  secret_lookup: function(schema, attributes, cancellable: Pointer; error: PPointer): PAnsiChar; cdecl;
  secret_clear: function(schema, attributes, cancellable: Pointer; error: PPointer): LongInt; cdecl;
  secret_free: procedure(password: PAnsiChar); cdecl;
  g_hash_table_new: function(hash, equal: Pointer): Pointer; cdecl;
  g_hash_table_insert: function(table, key, value: Pointer): LongInt; cdecl;
  g_hash_table_unref: procedure(table: Pointer); cdecl;
  g_error_free: procedure(error: Pointer); cdecl;
  g_str_hash, g_str_equal: Pointer;

function KeyringAvailable: Boolean;
var
  s, g: TLibHandle;
  ok: Boolean;

  function P(lib: TLibHandle; const name: string): Pointer;
  begin
    Result := GetProcedureAddress(lib, name);
    if Result = nil then ok := False;
  end;

begin
  if not Tried then
  begin
    Tried := True;
    s := LoadLibrary('libsecret-1.so.0');
    g := LoadLibrary('libglib-2.0.so.0');
    ok := (s <> NilHandle) and (g <> NilHandle);
    if ok then
    begin
      Pointer(secret_store) := P(s, 'secret_password_storev_sync');
      Pointer(secret_lookup) := P(s, 'secret_password_lookupv_sync');
      Pointer(secret_clear) := P(s, 'secret_password_clearv_sync');
      Pointer(secret_free) := P(s, 'secret_password_free');
      Pointer(g_hash_table_new) := P(g, 'g_hash_table_new');
      Pointer(g_hash_table_insert) := P(g, 'g_hash_table_insert');
      Pointer(g_hash_table_unref) := P(g, 'g_hash_table_unref');
      Pointer(g_error_free) := P(g, 'g_error_free');
      g_str_hash := P(g, 'g_str_hash');
      g_str_equal := P(g, 'g_str_equal');
    end;
    if ok then
    begin
      FillChar(Schema, SizeOf(Schema), 0);
      Schema.Name := 'org.mythicalkingdom.mkcalc.Database';
      Schema.Attributes[0].Name := 'account';
    end;
    Ready := ok;
  end;
  Result := Ready;
end;

function Attributes(const account: AnsiString): Pointer;
begin
  Result := g_hash_table_new(g_str_hash, g_str_equal);
  g_hash_table_insert(Result, PAnsiChar('account'), PAnsiChar(account));      { account lives as long as the table }
end;

function KeyringLookup(const account: string): string;
var
  t, err: Pointer;
  p: PAnsiChar;
  key: AnsiString;
begin
  Result := '';
  if not KeyringAvailable then exit;
  key := account;
  t := Attributes(key);
  err := nil;
  p := secret_lookup(@Schema, t, nil, @err);
  if p <> nil then
  begin
    Result := StrPas(p);
    secret_free(p);
  end;
  if err <> nil then g_error_free(err);
  g_hash_table_unref(t);
end;

type
  PGError = ^TGError;
  TGError = record
    Domain: LongWord;
    Code: LongInt;
    Message: PAnsiChar;
  end;

function KeyringStore(const account, labelText, password: string; out why: string): Boolean;
var
  t, err: Pointer;
  key: AnsiString;
begin
  Result := False;
  why := 'libsecret is not installed';
  if not KeyringAvailable then exit;
  why := '';
  key := account;
  t := Attributes(key);
  err := nil;
  Result := (secret_store(@Schema, t, nil, PAnsiChar(AnsiString(labelText)), PAnsiChar(AnsiString(password)), nil, @err) <> 0) and (err = nil);
  if err <> nil then
  begin
    why := StrPas(PGError(err)^.Message);
    g_error_free(err);
  end;
  g_hash_table_unref(t);
end;

procedure KeyringForget(const account: string);
var
  t, err: Pointer;
  key: AnsiString;
begin
  if not KeyringAvailable then exit;
  key := account;
  t := Attributes(key);
  err := nil;
  secret_clear(@Schema, t, nil, @err);
  if err <> nil then g_error_free(err);
  g_hash_table_unref(t);
end;

{$ELSE}

function KeyringAvailable: Boolean;
begin
  Result := False;
end;

function KeyringLookup(const account: string): string;
begin
  Result := '';
end;

function KeyringStore(const account, labelText, password: string; out why: string): Boolean;
begin
  why := 'there is no keyring on this system yet';
  Result := False;
end;

procedure KeyringForget(const account: string);
begin
end;

{$ENDIF}

end.

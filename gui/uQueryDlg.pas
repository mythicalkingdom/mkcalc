unit uQueryDlg;
{$mode objfpc}{$H+}
{ Database queries: the window of the connections and the window of a query (SQL, parameter cells, preview). }

interface

uses
  Classes, SysUtils, Math, Forms, Controls, StdCtrls, ExtCtrls, Grids, Dialogs, LCLType, uTheme, uFlat,
  uSheet, uWorkbook, uStyles, uCellHelper, uQuery, uCatalog, uQueryBuild, uDbConn, ComCtrls, BCButton;

type
  { the program runs a query for the preview: '' and the result, or why not }
  TPreviewEvent = function(const q: TQueryDef; out res: TQueryResult): string of object;

type
  { told before and after the database is at work, so that the program can hold its window still }
  TBusyEvent = procedure(busy: Boolean) of object;

{ runs the query with the password from this session or the keyring, asking for it when the server wants one.
  A typed password that works is kept for the session, and in the keyring unless the connection says to ask. }
function RunWithPassword(Owner: TComponent; const conn: TDbConn; const sql: string; const values: TQueryValues;
  limit: Integer; cancel: TCancelCheck; busy: TBusyEvent; ownSql: Boolean = False): TQueryResult;

{ a password for as long as the program runs, as if it had been typed and had worked }
procedure KeepForSession(const account, password: string);

{ the user's connections; suggest is the name of one that a workbook asks for and does not exist yet, kind
  and database what it says about it }
procedure ConnectionsDialog(Owner: TComponent; const dir: string; const suggest: string = '';
  const kind: string = ''; const database: string = '');

{ q is the query to start with; True with q changed when OK was pressed }
function QueryDialog(Owner: TComponent; const dir: string; var q: TQueryDef; preview: TPreviewEvent): Boolean;

var
  QueryTablesOpen: Boolean = False;      { the list was open the last time: it opens again }
  QueryPreviewOnOpen: Boolean = False;      { the self test: the dialog opens with its preview filled }

implementation

uses uLimits, uKeyring, LazUTF8, uBuildDlg;

type
  TConnForm = class(TForm)
  public
    Dir: string;
    List, Was: TDbConnArray;     { as it is in the dialog, and as it was read }
    Forgotten: TDbConnArray;     { removed connections: their passwords go when OK is pressed }
    Cur: Integer;
    LB: TListBox;
    EName, EPath, EHost, EPort, EDatabase, EUser: TEdit;
    CKind, CSsl, CSave: TFlatCombo;
    PFile, PServer: TPanel;
    Msg: TLabel;
    procedure KindChanged(Sender: TObject);
    procedure Test(Sender: TObject);
    procedure ShowList;
    function Store: Boolean;
    procedure Pick(Sender: TObject);
    procedure AddNew(Sender: TObject);
    procedure RemoveIt(Sender: TObject);
    procedure Browse(Sender: TObject);
    procedure Done(Sender: TObject);
  end;

const
  SslModes: array[0..4] of string = ('', 'require', 'verify-ca', 'verify-full', 'disable');
  Kinds: array[0..2] of string = ('sqlite', 'postgresql', 'mysql');

var
  SessionPasswords: TStringList = nil;       { account=password, kept while the program runs }

type
  TPasswordForm = class(TForm)
    procedure Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
  end;

procedure TPasswordForm.Keys(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key = VK_RETURN then ModalResult := mrOk
  else if Key = VK_ESCAPE then ModalResult := mrCancel
  else exit;
  Key := 0;
end;

function AskForPassword(Owner: TComponent; const conn: TDbConn; var password: string): Boolean;
var
  f: TPasswordForm;
  e: TEdit;
begin
  f := TPasswordForm.CreateNew(Owner);
  try
    f.KeyPreview := True;
    f.OnKeyDown := @f.Keys;
    f.Scaled := False;
    f.Caption := 'Database Password';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(440);
    f.ClientHeight := S_(160);
    ThemeDialog(f);
    FlatLabel(f, 'Password of ' + conn.User + ' for "' + conn.Name + '"', S_(20), S_(18));
    e := FlatField(f, S_(20), S_(50), S_(400));
    e.PasswordChar := '*';
    FlatButton(f, 'OK', S_(230), S_(110), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(330), S_(110), S_(90), False, mrCancel);
    f.ActiveControl := e;
    Result := f.ShowModal = mrOk;
    if Result then password := e.Text;
  finally
    f.Free;
  end;
end;

function RunWithPassword(Owner: TComponent; const conn: TDbConn; const sql: string; const values: TQueryValues;
  limit: Integer; cancel: TCancelCheck; busy: TBusyEvent; ownSql: Boolean): TQueryResult;
var
  account, password, why: string;
  need, typed: Boolean;
  tries: Integer;
begin
  account := AccountOf(conn);
  password := '';
  if account <> '' then
  begin
    password := SessionPasswords.Values[account];
    if (password = '') and not conn.AskPassword then
    begin
      { the keyring can take its time, to be unlocked for one: the dialog before this must not stay painted }
      Application.ProcessMessages;
      password := PasswordOf(conn);
    end;
  end;
  typed := False;
  tries := 0;
  repeat
    if Assigned(busy) then busy(True);
    try
      Result := RunOnConnection(conn, sql, values, limit, cancel, password, need, ownSql);
    finally
      if Assigned(busy) then busy(False);
    end;
    if not need or (account = '') then break;
    Inc(tries);
    if tries > 3 then break;
    if not AskForPassword(Owner, conn, password) then
    begin
      Result.Error := '';
      Result.Cancelled := True;
      exit;
    end;
    typed := True;
  until False;
  if (account <> '') and Result.Ok and typed then
  begin
    SessionPasswords.Values[account] := password;
    if not conn.AskPassword and not KeepPassword(conn, 'mkcalc: ' + conn.Name, password, why) then
      MessageDlg('Database Password', 'The password could not be put into the keyring (' + why +
        '). It is kept until mkcalc is closed.', mtInformation, [mbOK], 0);
  end;
end;

procedure KeepForSession(const account, password: string);
begin
  SessionPasswords.Values[account] := password;
end;

procedure TConnForm.KindChanged(Sender: TObject);
begin
  PFile.Visible := CKind.ItemIndex = 0;
  PServer.Visible := CKind.ItemIndex > 0;
end;

procedure TConnForm.ShowList;
var
  i: Integer;
  d: TDbConn;
begin
  LB.Items.Clear;
  for i := 0 to High(List) do LB.Items.Add(List[i].Name);
  if Cur > High(List) then Cur := High(List);
  LB.ItemIndex := Cur;
  d := Default(TDbConn);
  d.Kind := 'sqlite';
  if Cur >= 0 then d := List[Cur];
  EName.Text := d.Name;
  EPath.Text := d.Path;
  EHost.Text := d.Host;
  if d.Port > 0 then EPort.Text := IntToStr(d.Port) else EPort.Text := '';
  EDatabase.Text := d.Database;
  EUser.Text := d.User;
  CKind.ItemIndex := 0;
  for i := 1 to High(Kinds) do
    if Kinds[i] = d.Kind then CKind.ItemIndex := i;
  CSsl.ItemIndex := 0;
  for i := 0 to High(SslModes) do
    if SslModes[i] = d.SslMode then CSsl.ItemIndex := i;
  CSave.ItemIndex := Ord(d.AskPassword or not KeyringAvailable);
  KindChanged(nil);
end;

procedure TConnForm.Test(Sender: TObject);
var
  res: TQueryResult;
  none: TQueryValues;
begin
  if (Cur < 0) or not Store then exit;
  Msg.Caption := 'Trying...';
  Application.ProcessMessages;
  none := nil;
  res := RunWithPassword(Self, List[Cur], 'select 1', none, 1, nil, nil);
  if res.Ok then Msg.Caption := 'It works.'
  else if res.Cancelled then Msg.Caption := ''
  else
  begin
    Msg.Caption := '';
    MessageDlg('Database Connections', res.Error, mtError, [mbOK], 0);
  end;
end;

{ what the fields hold goes into the list; False (with a message) when it cannot }
function TConnForm.Store: Boolean;
var
  nm: string;
  k: Integer;
begin
  Result := True;
  Msg.Caption := '';
  if Cur < 0 then exit;
  nm := Trim(EName.Text);
  k := FindConnection(List, nm);
  if (nm = '') or (Pos(']', nm) > 0) or (Pos('[', nm) > 0) then Msg.Caption := 'The connection needs a name without [ or ]'
  else if (k >= 0) and (k <> Cur) then Msg.Caption := 'There is already a connection of that name';
  if Msg.Caption <> '' then exit(False);
  if (Trim(EPort.Text) <> '') and ((StrToIntDef(Trim(EPort.Text), 0) < 1) or (StrToIntDef(Trim(EPort.Text), 0) > 65535)) then
  begin
    Msg.Caption := 'The port is a number, or empty';
    exit(False);
  end;
  List[Cur].Name := nm;
  List[Cur].Kind := Kinds[Max(0, CKind.ItemIndex)];
  List[Cur].Path := Trim(EPath.Text);
  List[Cur].Host := Trim(EHost.Text);
  List[Cur].Port := StrToIntDef(Trim(EPort.Text), 0);
  List[Cur].Database := Trim(EDatabase.Text);
  List[Cur].User := Trim(EUser.Text);
  List[Cur].SslMode := SslModes[Max(0, CSsl.ItemIndex)];
  List[Cur].AskPassword := CSave.ItemIndex = 1;
end;

procedure TConnForm.Pick(Sender: TObject);
var
  want: Integer;
begin
  want := LB.ItemIndex;
  if (want = Cur) or (want < 0) then exit;
  if Store then Cur := want;
  ShowList;
end;

procedure TConnForm.AddNew(Sender: TObject);
var
  i: Integer;
  nm: string;
begin
  if not Store then exit;
  i := 1;
  repeat
    nm := 'database';
    if i > 1 then nm := nm + IntToStr(i);
    Inc(i);
  until FindConnection(List, nm) < 0;
  SetLength(List, Length(List) + 1);
  List[High(List)] := Default(TDbConn);
  List[High(List)].Name := nm;
  List[High(List)].Kind := 'postgresql';
  Cur := High(List);
  ShowList;
end;

procedure TConnForm.RemoveIt(Sender: TObject);
var
  k: Integer;
begin
  if Cur < 0 then exit;
  if AccountOf(List[Cur]) <> '' then Insert(List[Cur], Forgotten, Length(Forgotten));
  for k := Cur to High(List) - 1 do List[k] := List[k + 1];
  SetLength(List, Length(List) - 1);
  ShowList;
end;

procedure TConnForm.Browse(Sender: TObject);
var
  d: TOpenDialog;
begin
  d := TOpenDialog.Create(Self);
  try
    d.Title := 'SQLite database file';
    d.Filter := 'SQLite databases|*.db;*.sqlite;*.sqlite3|All files|*';
    if d.Execute then EPath.Text := d.FileName;
  finally
    d.Free;
  end;
end;

procedure TConnForm.Done(Sender: TObject);
var
  i, k: Integer;
  used: Boolean;
  all: TDbConnArray;
begin
  if not Store then exit;
  SaveChanged(Dir, Was, List);
  all := LoadConnections(Dir);
  for k := 0 to High(Forgotten) do
  begin
    used := False;
    for i := 0 to High(all) do
      if AccountOf(all[i]) = AccountOf(Forgotten[k]) then used := True;
    if not used then DropPassword(Forgotten[k]);
  end;
  ModalResult := mrOk;
end;

procedure ConnectionsDialog(Owner: TComponent; const dir: string; const suggest: string;
  const kind: string; const database: string);
var
  f: TConnForm;

  function Field(parent: TWinControl; const cap: string; y, w: Integer): TEdit;
  begin
    FlatLabel(parent, cap, 0, S_(y + 6));
    Result := FlatField(parent, S_(110), S_(y), S_(w));
  end;

  function Combo(parent: TWinControl; x, y, w: Integer; const items: array of string): TFlatCombo;
  var
    i: Integer;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := parent;
    Result.SetBounds(S_(x), S_(y), S_(w), S_(32));
    for i := 0 to High(items) do Result.Items.Add(items[i]);
  end;

  function Part: TPanel;
  begin
    Result := TPanel.Create(f);
    Result.Parent := f;
    Result.BevelOuter := bvNone;
    Result.Color := f.Color;
    Result.SetBounds(S_(220), S_(108), S_(420), S_(276));
  end;

begin
  f := TConnForm.CreateNew(Owner);
  try
    f.Dir := dir;
    f.List := LoadConnections(dir);
    f.Was := Copy(f.List);
    f.Scaled := False;
    f.Caption := 'Database Connections';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(660);
    f.ClientHeight := S_(470);
    ThemeDialog(f);
    f.LB := TListBox.Create(f);
    f.LB.Parent := f;
    f.LB.SetBounds(S_(20), S_(20), S_(180), S_(360));
    f.LB.Font.Height := -S_(15);
    f.LB.OnClick := @f.Pick;
    FlatButton(f, 'Add', S_(20), S_(390), S_(85), False).OnClick := @f.AddNew;
    FlatButton(f, 'Remove', S_(115), S_(390), S_(85), False).OnClick := @f.RemoveIt;
    FlatLabel(f, 'Name', S_(220), S_(26));
    f.EName := FlatField(f, S_(330), S_(20), S_(310));
    FlatLabel(f, 'Type', S_(220), S_(70));
    f.CKind := Combo(f, 330, 64, 200, ['SQLite (a file)', 'PostgreSQL', 'MariaDB or MySQL']);
    f.CKind.OnSelect := @f.KindChanged;
    f.PFile := Part;
    f.EPath := Field(f.PFile, 'File', 4, 230);
    FlatButton(f.PFile, 'Browse', S_(350), S_(4), S_(70), False).OnClick := @f.Browse;
    f.PServer := Part;
    f.EHost := Field(f.PServer, 'Server', 4, 310);
    f.EPort := Field(f.PServer, 'Port', 44, 90);
    f.EDatabase := Field(f.PServer, 'Database', 84, 310);
    f.EUser := Field(f.PServer, 'User', 124, 310);
    FlatLabel(f.PServer, 'Password', 0, S_(170));
    f.CSave := Combo(f.PServer, 110, 164, 310, ['Keep it in the keyring', 'Ask each time mkcalc starts']);
    FlatLabel(f.PServer, 'Encryption', 0, S_(214));
    f.CSsl := Combo(f.PServer, 110, 208, 310, ['When the server offers it', 'Required', 'Required, certificate checked', 'Required and verified', 'Off']);
    f.Msg := FlatLabel(f, '', S_(220), S_(398));
    FlatLabel(f, 'mkdata has this list too', S_(20), S_(434));
    FlatButton(f, 'Test', S_(220), S_(424), S_(90), False).OnClick := @f.Test;
    FlatButton(f, 'OK', S_(450), S_(424), S_(90), True).OnClick := @f.Done;
    FlatButton(f, 'Cancel', S_(550), S_(424), S_(90), False, mrCancel);
    f.Cur := FindConnection(f.List, suggest);
    if (f.Cur < 0) and (suggest <> '') then
    begin
      SetLength(f.List, Length(f.List) + 1);
      f.List[High(f.List)] := Default(TDbConn);
      f.List[High(f.List)].Name := suggest;
      f.List[High(f.List)].Kind := kind;
      if kind = '' then f.List[High(f.List)].Kind := 'postgresql';
      f.List[High(f.List)].Database := database;
      f.Cur := High(f.List);
    end;
    if (f.Cur < 0) and (Length(f.List) > 0) then f.Cur := 0;
    f.ShowList;
    f.ShowModal;
    CloseFlatPopups;
  finally
    f.Free;
  end;
end;

type
  TParamRow = record
    Name: string;
    Panel: TPanel;
    Cell: TEdit;
    Nul: TCheckBox;
  end;

  TQueryForm = class(TForm)
  public
    Dir: string;
    Q: TQueryDef;
    Conns: TDbConnArray;
    Preview: TPreviewEvent;
    EName, EAnchor: TEdit;
    CConn: TFlatCombo;
    MSql: TMemo;
    Box: TScrollBox;
    Rows: array of TParamRow;
    Gone: array of TQueryParam;       { what was chosen for names the SQL no longer shows, in case they come back }
    Grid: TStringGrid;
    Msg: TLabel;
    Timer: TTimer;
    { the list of tables, to the right of the rest }
    BTables: TBCButton;
    Browser: TPanel;
    EFind: TEdit;
    Tree: TTreeView;
    TreeMsg: TLabel;
    Tables: TDbTables;
    TablesOf: string;                { the connection they are of; '' none read }
    { the builder: its choices and the SQL they gave go with the query.  SQL that differs is edited by hand,
      and the builder is then not to be used over it }
    Made, MadeSql: string;
    BBuild, BBack: TBCButton;
    BuildNote: TLabel;
    function ByHand: Boolean;
    procedure ShowBuildState;
    procedure BackToBuilt(Sender: TObject);
    procedure Build(Sender: TObject);
    function OwnQuery(const conn: TDbConn; const sql: string; out res: TQueryResult): Boolean;
    function LoadCatalog: Boolean;
    procedure ToggleTables(Sender: TObject);
    procedure Opened(Sender: TObject);
    procedure ReadTables;
    procedure ShowTree(Sender: TObject);
    procedure TreeInsert(Sender: TObject);
    procedure TreeKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure ConnPicked(Sender: TObject);
    procedure FillConns(const pick: string);
    function Dialect: TSqlDialect;
    procedure SqlChanged(Sender: TObject);
    procedure ShowParams(Sender: TObject);
    function Collect: Boolean;
    procedure DoPreview(Sender: TObject);
    procedure Connections(Sender: TObject);
    procedure Done(Sender: TObject);
  end;

procedure TQueryForm.FillConns(const pick: string);
var
  i: Integer;
begin
  Conns := LoadConnections(Dir);
  CConn.Items.Clear;
  for i := 0 to High(Conns) do CConn.Items.Add(Conns[i].Name);
  i := FindConnection(Conns, pick);
  if (i < 0) and (pick = '') and (Length(Conns) > 0) then i := 0;
  CConn.ItemIndex := i;
end;

function TQueryForm.Dialect: TSqlDialect;
begin
  if (CConn.ItemIndex >= 0) and (CConn.ItemIndex <= High(Conns)) then Result := DialectOf(Conns[CConn.ItemIndex].Kind)
  else Result := DialectOf(Q.Kind);
end;

{ the parameters are looked for again a little after the typing stops }
procedure TQueryForm.SqlChanged(Sender: TObject);
begin
  Timer.Enabled := False;
  Timer.Enabled := True;
  ShowBuildState;
end;

function TQueryForm.ByHand: Boolean;
begin
  Result := (Trim(MSql.Text) <> '') and ((Made = '') or not SameSql(MSql.Text, MadeSql));
end;

procedure TQueryForm.ShowBuildState;
var
  hand: Boolean;
begin
  hand := ByHand;
  BBuild.Enabled := not hand;
  BBack.Visible := hand and (Made <> '');
  if not hand then BuildNote.Caption := ''
  else if Made <> '' then BuildNote.Caption := 'SQL edited by hand: the builder is off'
  else BuildNote.Caption := 'SQL written by hand: clear it to use the builder';
end;

procedure TQueryForm.BackToBuilt(Sender: TObject);
begin
  if MessageDlg('Database Query', 'Drop what was changed by hand and go back to the SQL the builder made?',
    mtConfirmation, [mbYes, mbNo], 0) <> mrYes then exit;
  MSql.Text := MadeSql;
  ShowParams(nil);
  ShowBuildState;
end;

procedure TQueryForm.ShowParams(Sender: TObject);
var
  names: TStringList;
  native, err: string;
  i, k, j, w: Integer;
  row: TParamRow;
  old: array of TQueryParam;

  procedure Keep(const name, source: string; nul: Boolean);
  var
    n: Integer;
  begin
    for n := 0 to High(Gone) do
      if SameText(Gone[n].Name, name) then
      begin
        Gone[n].Source := source;
        Gone[n].EmptyNull := nul;
        exit;
      end;
    SetLength(Gone, Length(Gone) + 1);
    Gone[High(Gone)].Name := name;
    Gone[High(Gone)].Source := source;
    Gone[High(Gone)].EmptyNull := nul;
  end;

begin
  Timer.Enabled := False;
  names := TStringList.Create;
  try
    if not PrepareSql(MSql.Text, Dialect, native, names, err) then exit;       { half typed: leave the rows }
    k := 0;
    if names.Count = Length(Rows) then
      while (k < names.Count) and SameText(names[k], Rows[k].Name) do Inc(k);
    if (names.Count = Length(Rows)) and (k = names.Count) then exit;
    for i := 0 to High(Rows) do
    begin
      Keep(Rows[i].Name, Rows[i].Cell.Text, Rows[i].Nul.Checked);
      Rows[i].Panel.Free;
    end;
    SetLength(Rows, names.Count);
    w := Box.Width;
    for i := 0 to names.Count - 1 do
    begin
      row.Name := names[i];
      row.Panel := TPanel.Create(Box);
      row.Panel.Parent := Box;
      row.Panel.BevelOuter := bvNone;
      row.Panel.Color := Color;
      row.Panel.SetBounds(0, i * S_(36), w - S_(20), S_(36));
      FlatLabel(row.Panel, ':' + names[i], 0, S_(8));
      FlatLabel(row.Panel, 'cell', S_(150), S_(8));
      row.Cell := FlatField(row.Panel, S_(190), S_(2), S_(130));
      row.Nul := TCheckBox.Create(row.Panel);
      row.Nul.Parent := row.Panel;
      row.Nul.Caption := 'Empty cell means NULL';
      row.Nul.Font.Height := -S_(14);
      row.Nul.SetBounds(S_(340), S_(6), S_(240), S_(24));
      for j := 0 to High(Gone) do
        if SameText(Gone[j].Name, names[i]) then
        begin
          row.Cell.Text := Gone[j].Source;
          row.Nul.Checked := Gone[j].EmptyNull;
        end;
      Rows[i] := row;
    end;
  finally
    names.Free;
  end;
end;

{ the fields into Q; False (with a message) when something is missing }
function TQueryForm.Collect: Boolean;
var
  g: TRange;
  i: Integer;
  native, err, at: string;
  names: TStringList;
  sh: TSheet;
begin
  Result := False;
  Msg.Caption := '';
  ShowParams(nil);
  if (CConn.ItemIndex < 0) or (CConn.ItemIndex > High(Conns)) then
  begin
    Msg.Caption := 'Choose a connection (Connections... sets one up)';
    exit;
  end;
  names := TStringList.Create;
  try
    if not PrepareSql(MSql.Text, Dialect, native, names, err) then begin Msg.Caption := err; exit; end;
  finally
    names.Free;
  end;
  at := Trim(EAnchor.Text);
  sh := TSheet.Create;
  try
    if not ParseRangeText(sh, at, g) then
    begin
      Msg.Caption := 'The first cell must be written like A1';
      exit;
    end;
  finally
    sh.Free;
  end;
  Q.Name := Trim(EName.Text);
  if Q.Name = '' then begin Msg.Caption := 'Give the query a name'; exit; end;
  Q.Conn := Conns[CConn.ItemIndex].Name;
  Q.Kind := Conns[CConn.ItemIndex].Kind;
  Q.Database := Conns[CConn.ItemIndex].Database;
  Q.Sql := TrimRight(StringReplace(MSql.Text, #13, '', [rfReplaceAll]));
  Q.R := g.R1;
  Q.C := g.C1;
  Q.Built := Made;
  Q.BuiltSql := MadeSql;
  SetLength(Q.Params, Length(Rows));
  for i := 0 to High(Rows) do
  begin
    Q.Params[i].Name := Rows[i].Name;
    Q.Params[i].Source := Trim(Rows[i].Cell.Text);
    Q.Params[i].EmptyNull := Rows[i].Nul.Checked;
  end;
  Result := True;
end;

procedure TQueryForm.DoPreview(Sender: TObject);
const
  Shown = 100;
var
  res: TQueryResult;
  why: string;
  i, j, n: Integer;
  v: THelperValue;
begin
  if not Collect then exit;
  why := Preview(Q, res);
  Grid.RowCount := 1;
  Grid.ColCount := 1;
  Grid.Cells[0, 0] := '';
  if why <> '' then begin Msg.Caption := why; exit; end;
  n := Length(res.Rows);
  if n > Shown then n := Shown;
  Grid.ColCount := Length(res.Columns);
  if Grid.ColCount = 0 then exit;
  Grid.RowCount := n + 1;
  Grid.FixedRows := 0;
  for j := 0 to High(res.Columns) do Grid.Cells[j, 0] := res.Columns[j];
  if Grid.RowCount > 1 then Grid.FixedRows := 1;
  for i := 0 to n - 1 do
    for j := 0 to High(res.Columns) do
    begin
      v := res.Rows[i][j];
      case v.Kind of
        hvEmpty: Grid.Cells[j, i + 1] := '';
        hvNumber, hvBool: Grid.Cells[j, i + 1] := FloatToStr(v.Num);
      else
        Grid.Cells[j, i + 1] := v.Text;
      end;
    end;
  if res.Truncated then Msg.Caption := 'More rows than the limit of ' + IntToStr(DefaultRowLimit)
  else if Length(res.Rows) > Shown then Msg.Caption := IntToStr(Length(res.Rows)) + ' rows (the first ' + IntToStr(Shown) + ' shown)'
  else Msg.Caption := IntToStr(Length(res.Rows)) + ' rows';
end;

procedure TQueryForm.Connections(Sender: TObject);
var
  was: string;
begin
  was := '';
  if (CConn.ItemIndex >= 0) and (CConn.ItemIndex <= High(Conns)) then was := Conns[CConn.ItemIndex].Name;
  ConnectionsDialog(Self, Dir);
  FillConns(was);
  TablesOf := '';
  if Browser.Visible then ReadTables;
end;

const
  WideBy = 320;

{ the button: the window grows to the right for the list, or gives the room back }
procedure TQueryForm.ToggleTables(Sender: TObject);
begin
  Browser.Visible := not Browser.Visible;
  QueryTablesOpen := Browser.Visible;
  if Browser.Visible then
  begin
    ClientWidth := ClientWidth + S_(WideBy);
    if Left - S_(WideBy) div 2 > 0 then Left := Left - S_(WideBy) div 2;
    ReadTables;
    if Tree.CanFocus then Tree.SetFocus;
  end
  else
  begin
    ClientWidth := ClientWidth - S_(WideBy);
    Left := Left + S_(WideBy) div 2;
  end;
end;

{ a window that opens with the list reads it once it can be seen }
procedure TQueryForm.Opened(Sender: TObject);
begin
  if Browser.Visible and (TablesOf = '') then ReadTables;
end;

procedure TQueryForm.ConnPicked(Sender: TObject);
begin
  if Browser.Visible then ReadTables;
end;

{ one of the program's own statements, on the connection; False when it did not work, which has been said }
function TQueryForm.OwnQuery(const conn: TDbConn; const sql: string; out res: TQueryResult): Boolean;
var
  none: TQueryValues;
begin
  none := nil;
  Screen.Cursor := crHourGlass;
  try
    res := RunWithPassword(Self, conn, sql, none, CatalogLimit, nil, nil, True);
  finally
    Screen.Cursor := crDefault;
  end;
  if not res.Ok and not res.Cancelled then MessageDlg('Tables', res.Error, mtError, [mbOK], 0);
  Result := res.Ok;
end;

{ the tables of the chosen connection, read once }
function TQueryForm.LoadCatalog: Boolean;
var
  res: TQueryResult;
  conn: TDbConn;
begin
  Result := False;
  if (CConn.ItemIndex < 0) or (CConn.ItemIndex > High(Conns)) then exit;
  conn := Conns[CConn.ItemIndex];
  if TablesOf = conn.Name then exit(True);
  Tables := nil;
  TablesOf := '';
  Application.ProcessMessages;
  if not OwnQuery(conn, CatalogSql(DialectOf(conn.Kind)), res) then exit;
  Tables := CatalogTables(res);
  TablesOf := conn.Name;
  Result := True;
end;

procedure TQueryForm.ReadTables;
begin
  Tree.Items.Clear;
  if (CConn.ItemIndex < 0) or (CConn.ItemIndex > High(Conns)) then
  begin
    TreeMsg.Caption := 'Choose a connection first';
    exit;
  end;
  TreeMsg.Caption := 'Reading...';
  if LoadCatalog then ShowTree(nil) else TreeMsg.Caption := '';
end;

procedure TQueryForm.Build(Sender: TObject);
var
  res: TQueryResult;
  keys: TDbKeys;
  params: TQueryParams;
  sql: string;
  i: Integer;
  conn: TDbConn;
  u: TBuildUnion;
  cells: array of TQueryParam;
  why: string;
begin
  Msg.Caption := '';
  if (CConn.ItemIndex < 0) or (CConn.ItemIndex > High(Conns)) then
  begin
    Msg.Caption := 'Choose a connection (Connections... sets one up)';
    exit;
  end;
  conn := Conns[CConn.ItemIndex];
  if not LoadCatalog then exit;
  if Length(Tables) = 0 then
  begin
    Msg.Caption := 'There are no tables this login can read';
    exit;
  end;
  if ByHand then exit;
  if not OwnQuery(conn, KeysSql(DialectOf(conn.Kind)), res) then exit;
  keys := CatalogKeys(res, Tables);
  u := Default(TBuildUnion);
  if Made <> '' then
  begin
    why := BuildFromText(Made, Tables, u);
    if why <> '' then
    begin
      if MessageDlg('Query Builder', why + LineEnding + 'Start the builder afresh? What it makes will replace the SQL.',
        mtConfirmation, [mbYes, mbNo], 0) <> mrYes then exit;
    end
    else
    begin
      { a cell changed in this window since stays changed }
      SetLength(cells, Length(Rows));
      for i := 0 to High(Rows) do
      begin
        cells[i] := Default(TQueryParam);
        cells[i].Name := Rows[i].Name;
        cells[i].Source := Rows[i].Cell.Text;
      end;
      TakeCells(DialectOf(conn.Kind), Tables, u, cells);
    end;
  end;
  if not BuildDialog(Self, DialectOf(conn.Kind), Tables, keys, u, sql, params) then exit;
  Made := BuildToText(Tables, u);
  MadeSql := sql;
  { the parameter rows are made again, with the cells chosen in the builder }
  for i := 0 to High(Rows) do Rows[i].Panel.Free;
  Rows := nil;
  SetLength(Gone, Length(params));
  for i := 0 to High(params) do Gone[i] := params[i];
  MSql.Text := sql;
  ShowParams(nil);
  ShowBuildState;
  if MSql.CanFocus then MSql.SetFocus;
end;

{ tables with their columns; with something in the search field, those whose name or a column's holds it }
procedure TQueryForm.ShowTree(Sender: TObject);
var
  i, j, shown: Integer;
  want, title: string;
  whole, some: Boolean;
  node, child: TTreeNode;
begin
  want := LowerCase(Trim(EFind.Text));
  shown := 0;
  Tree.Items.BeginUpdate;
  try
    Tree.Items.Clear;
    for i := 0 to High(Tables) do
    begin
      title := Tables[i].Name;
      if (Tables[i].Schema <> '') and not Tables[i].Current then title := Tables[i].Schema + '.' + title;
      whole := (want = '') or (Pos(want, LowerCase(title)) > 0);
      some := False;
      for j := 0 to High(Tables[i].Columns) do
        if Pos(want, LowerCase(Tables[i].Columns[j].Name)) > 0 then some := True;
      if not (whole or some) then continue;
      Inc(shown);
      node := Tree.Items.AddChild(nil, title);
      node.Data := Pointer(PtrInt(i + 1));
      for j := 0 to High(Tables[i].Columns) do
        if whole or (Pos(want, LowerCase(Tables[i].Columns[j].Name)) > 0) then
        begin
          child := Tree.Items.AddChild(node, Tables[i].Columns[j].Name + '   ' + Tables[i].Columns[j].TypeName);
          child.Data := Pointer(PtrInt(j + 1));
        end;
      if not whole then node.Expand(False);
    end;
  finally
    Tree.Items.EndUpdate;
  end;
  if Length(Tables) = 0 then TreeMsg.Caption := 'There are no tables this login can read'
  else if shown = 0 then TreeMsg.Caption := 'Nothing found'
  else TreeMsg.Caption := 'Double-click puts a name into the SQL';
end;

{ a table or column name goes into the SQL where the cursor is; a table into empty SQL becomes a query }
procedure TQueryForm.TreeInsert(Sender: TObject);
var
  node: TTreeNode;
  t: Integer;
  s, before: string;
begin
  node := Tree.Selected;
  if (node = nil) or (TablesOf = '') then exit;
  if node.Parent = nil then
  begin
    t := PtrInt(node.Data) - 1;
    s := TableRef(Dialect, Tables[t]);
    if Trim(MSql.Text) = '' then s := 'select * from ' + s;
  end
  else
  begin
    t := PtrInt(node.Parent.Data) - 1;
    s := SqlName(Dialect, Tables[t].Columns[PtrInt(node.Data) - 1].Name);
  end;
  { kept apart from a word in front of it }
  before := UTF8Copy(MSql.Text, MSql.SelStart, 1);
  if (before <> '') and (before[1] in ['A'..'Z', 'a'..'z', '0'..'9', '_', '"', '`', '*', ')', ',', '=']) then s := ' ' + s;
  MSql.SelText := s;
  if MSql.CanFocus then MSql.SetFocus;        { typing goes on in the SQL }
  SqlChanged(nil);
end;

procedure TQueryForm.TreeKey(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if Key <> VK_RETURN then exit;
  Key := 0;
  TreeInsert(nil);
end;

procedure TQueryForm.Done(Sender: TObject);
begin
  if Collect then ModalResult := mrOk;
end;

function QueryDialog(Owner: TComponent; const dir: string; var q: TQueryDef; preview: TPreviewEvent): Boolean;
var
  f: TQueryForm;
  i: Integer;
begin
  Result := False;
  f := TQueryForm.CreateNew(Owner);
  try
    f.Dir := dir;
    f.Q := q;
    f.Preview := preview;
    f.Scaled := False;
    f.Caption := 'Database Query';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(720);
    f.ClientHeight := S_(660);
    ThemeDialog(f);
    FlatLabel(f, 'Name', S_(20), S_(24));
    f.EName := FlatField(f, S_(120), S_(18), S_(200));
    f.EName.Text := q.Name;
    FlatLabel(f, 'First cell', S_(360), S_(24));
    f.EAnchor := FlatField(f, S_(450), S_(18), S_(100));
    f.EAnchor.Text := ColName(q.C) + IntToStr(q.R);
    FlatLabel(f, 'Connection', S_(20), S_(68));
    f.CConn := TFlatCombo.Create(f);
    f.CConn.Parent := f;
    f.CConn.SetBounds(S_(120), S_(62), S_(300), S_(32));
    f.FillConns(q.Conn);
    FlatButton(f, 'Connections...', S_(440), S_(62), S_(130), False).OnClick := @f.Connections;
    FlatLabel(f, 'SQL (write a value from a cell as :name)', S_(20), S_(106));
    f.BBuild := FlatButton(f, 'Build...', S_(470), S_(97), S_(110), False);
    f.BBuild.OnClick := @f.Build;
    f.Made := q.Built;
    f.MadeSql := q.BuiltSql;
    f.BTables := FlatButton(f, 'Tables', S_(590), S_(97), S_(110), False);
    f.BTables.OnClick := @f.ToggleTables;
    f.Browser := TPanel.Create(f);
    f.Browser.Parent := f;
    f.Browser.BevelOuter := bvNone;
    f.Browser.Color := f.Color;
    f.Browser.Visible := False;
    f.Browser.SetBounds(S_(720), S_(18), S_(300), S_(622));
    FlatLabel(f.Browser, 'Find', 0, S_(6));
    f.EFind := FlatField(f.Browser, S_(50), 0, S_(250));
    f.EFind.OnChange := @f.ShowTree;
    f.Tree := TTreeView.Create(f);
    f.Tree.Parent := f.Browser;
    f.Tree.SetBounds(0, S_(44), S_(300), S_(548));
    f.Tree.BorderStyle := bsSingle;
    f.Tree.Color := f.EFind.Color;
    f.Tree.BackgroundColor := f.EFind.Color;
    f.Tree.Font.Height := -S_(15);
    f.Tree.Font.Color := f.EFind.Font.Color;
    f.Tree.ReadOnly := True;
    f.Tree.RowSelect := True;
    f.Tree.ScrollBars := ssAutoVertical;
    f.Tree.DefaultItemHeight := S_(22);
    f.Tree.OnDblClick := @f.TreeInsert;
    f.Tree.OnKeyDown := @f.TreeKey;
    f.TreeMsg := FlatLabel(f.Browser, '', 0, S_(598));
    f.CConn.OnSelect := @f.ConnPicked;
    f.MSql := FlatMemo(f, S_(20), S_(132), S_(680), S_(160));
    f.MSql.Font.Name := 'Monospace';
    f.MSql.ScrollBars := ssAutoVertical;
    f.MSql.Text := q.Sql;
    f.Box := TScrollBox.Create(f);
    f.Box.Parent := f;
    f.Box.BorderStyle := bsNone;
    f.Box.SetBounds(S_(20), S_(302), S_(680), S_(112));
    f.Timer := TTimer.Create(f);
    f.Timer.Enabled := False;
    f.Timer.Interval := 400;
    f.Timer.OnTimer := @f.ShowParams;
    SetLength(f.Gone, Length(q.Params));
    for i := 0 to High(q.Params) do f.Gone[i] := q.Params[i];
    FlatButton(f, 'Preview', S_(20), S_(422), S_(100), False).OnClick := @f.DoPreview;
    f.Msg := FlatLabel(f, '', S_(136), S_(430));
    f.BuildNote := FlatLabel(f, '', S_(20), S_(622));
    f.BuildNote.Font.Color := Theme.Muted;
    f.BBack := FlatButton(f, 'Back to built SQL', S_(330), S_(614), S_(170), False);
    f.BBack.OnClick := @f.BackToBuilt;
    f.Grid := TStringGrid.Create(f);
    f.Grid.Parent := f;
    f.Grid.SetBounds(S_(20), S_(462), S_(680), S_(140));
    f.Grid.FixedCols := 0;
    f.Grid.FixedRows := 0;
    f.Grid.RowCount := 1;
    f.Grid.ColCount := 1;
    f.Grid.DefaultColWidth := S_(120);
    f.Grid.Font.Height := -S_(14);
    f.Grid.Options := f.Grid.Options - [goRangeSelect] + [goColSizing];
    FlatButton(f, 'OK', S_(510), S_(614), S_(90), True).OnClick := @f.Done;
    FlatButton(f, 'Cancel', S_(610), S_(614), S_(90), False, mrCancel);
    f.MSql.OnChange := @f.SqlChanged;
    f.ShowParams(nil);
    f.ShowBuildState;
    f.ActiveControl := f.MSql;
    if QueryPreviewOnOpen then f.DoPreview(nil);
    if QueryTablesOpen then
    begin
      f.Browser.Visible := True;
      f.ClientWidth := f.ClientWidth + S_(WideBy);
    end;
    f.OnShow := @f.Opened;
    if f.ShowModal = mrOk then
    begin
      q := f.Q;
      Result := True;
    end;
    CloseFlatPopups;
  finally
    f.Free;
  end;
end;

initialization
  SessionPasswords := TStringList.Create;

finalization
  SessionPasswords.Free;

end.

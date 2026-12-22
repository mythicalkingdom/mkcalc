unit uBuildDlg;
{$mode objfpc}{$H+}
{ The query builder: tables joined by their keys, the columns of the result, totals, filters and order, chosen
  with the mouse.  It writes SQL and never reads it. }

interface

uses
  Classes, uQuery, uCatalog, uQueryBuild;

{ u holds the choices to start with and, after True, those made; sql and params are what they come to }
function BuildDialog(Owner: TComponent; dialect: TSqlDialect; const tables: TDbTables; const keys: TDbKeys;
  var u: TBuildUnion; out sql: string; out params: TQueryParams): Boolean;

implementation

uses
  SysUtils, Math, LazUTF8, Forms, Controls, StdCtrls, ExtCtrls, CheckLst, LCLType, uTheme, uFlat;

type
  { a table that could be joined: by a key, to table Parent of the query }
  TOffer = record
    Join: TBuildTable;
    Text: string;
  end;

  TFilterRow = record
    Panel: TPanel;
    Column, Op, Kind: TFlatCombo;
    Value: TEdit;
    Skip: TCheckBox;
  end;

  TBuildForm = class(TForm)
  public
    Dialect: TSqlDialect;
    Tables: TDbTables;
    Keys: TDbKeys;
    B: TQueryBuild;                     { the query on show; U.Parts[Cur] is brought up to date from it }
    U: TBuildUnion;
    Cur: Integer;
    CPart: TFlatCombo;
    BDrop: TControl;
    ChSame: TCheckBox;
    LResult: TLabel;
    Sql: string;
    Params: TQueryParams;
    CBase, CTotal, CSort: TFlatCombo;
    LUsed, LRelated, LChosen: TListBox;
    LCols: TCheckListBox;
    ChKeep, ChCount: TCheckBox;
    Box: TScrollBox;
    Msg: TLabel;
    Offers: array of TOffer;
    ColT: array of Integer;             { which table and column each line of LCols is }
    ColIs: array of string;
    Rows: array of TFilterRow;
    Filling: Boolean;                   { the controls are being set by the program }
    function TableName(t: Integer): string;
    function ColumnText(t: Integer; const col: string): string;
    procedure FillTables;
    procedure FillOffers;
    procedure FillColumns;
    procedure FillChosen;
    procedure FillFilters;
    procedure ReadFilters;
    procedure FillAll;
    procedure BasePicked(Sender: TObject);
    procedure UsedPicked(Sender: TObject);
    procedure KeepClicked(Sender: TObject);
    procedure RemoveTable(Sender: TObject);
    procedure AddRelated(Sender: TObject);
    procedure JoinByHand(Sender: TObject);
    procedure ColumnTicked(Sender: TObject);
    procedure ChosenPicked(Sender: TObject);
    procedure MoveUp(Sender: TObject);
    procedure MoveDown(Sender: TObject);
    procedure Move_(by: Integer);
    procedure TotalPicked(Sender: TObject);
    procedure SortPicked(Sender: TObject);
    procedure CountClicked(Sender: TObject);
    procedure AddFilter(Sender: TObject);
    procedure DropFilter(Sender: TObject);
    procedure Done(Sender: TObject);
    procedure StorePart;
    procedure ShowPart(i: Integer);
    procedure PartPicked(Sender: TObject);
    procedure AddPart(Sender: TObject);
    procedure DropPart(Sender: TObject);
    procedure SameClicked(Sender: TObject);
  end;

{ a table's name, with a number when it is in the query more than once }
function TBuildForm.TableName(t: Integer): string;
var
  i, n: Integer;
begin
  Result := Tables[B.Tables[t].Table].Name;
  n := 1;
  for i := 0 to t - 1 do
    if B.Tables[i].Table = B.Tables[t].Table then Inc(n);
  if n > 1 then Result := Result + ' ' + IntToStr(n);
end;

function TBuildForm.ColumnText(t: Integer; const col: string): string;
begin
  Result := TableName(t) + '.' + col;
end;

procedure TBuildForm.FillTables;
var
  i, was: Integer;
  s: string;
begin
  was := LUsed.ItemIndex;
  LUsed.Items.Clear;
  for i := 0 to High(B.Tables) do
  begin
    s := TableName(i);
    if B.Tables[i].Parent >= 0 then
      s := s + '   on ' + TableName(B.Tables[i].Parent) + '.' + B.Tables[i].ParentColumns[0];
    LUsed.Items.Add(s);
  end;
  LUsed.ItemIndex := Min(Max(was, 0), LUsed.Items.Count - 1);
  UsedPicked(nil);
end;

{ what the foreign keys lead to from the tables of the query, in both directions }
procedure TBuildForm.FillOffers;
var
  i, k, j: Integer;

  procedure Offer(parent, table: Integer; const parentCols, cols: array of string);
  var
    o: TOffer;
    n: Integer;
  begin
    { not one that is joined already }
    for n := 1 to High(B.Tables) do
      if (B.Tables[n].Parent = parent) and (B.Tables[n].Table = table) and (B.Tables[n].Columns[0] = cols[0]) and
         (B.Tables[n].ParentColumns[0] = parentCols[0]) then exit;
    { nor the way back to the table this one was joined from }
    n := B.Tables[parent].Parent;
    if (n >= 0) and (B.Tables[n].Table = table) and (B.Tables[parent].ParentColumns[0] = cols[0]) and
       (B.Tables[parent].Columns[0] = parentCols[0]) then exit;
    o := Default(TOffer);
    o.Join.Table := table;
    o.Join.Parent := parent;
    SetLength(o.Join.ParentColumns, Length(parentCols));
    SetLength(o.Join.Columns, Length(cols));
    for n := 0 to High(cols) do
    begin
      o.Join.ParentColumns[n] := parentCols[n];
      o.Join.Columns[n] := cols[n];
    end;
    o.Text := Tables[table].Name + '   (' + Tables[table].Name + '.' + cols[0] + ' = ' + TableName(parent) + '.' + parentCols[0] + ')';
    SetLength(Offers, Length(Offers) + 1);
    Offers[High(Offers)] := o;
  end;

begin
  Offers := nil;
  for i := 0 to High(B.Tables) do
    for k := 0 to High(Keys) do
    begin
      if Keys[k].Table = B.Tables[i].Table then Offer(i, Keys[k].Target, Keys[k].Columns, Keys[k].TargetColumns);
      if Keys[k].Target = B.Tables[i].Table then Offer(i, Keys[k].Table, Keys[k].TargetColumns, Keys[k].Columns);
    end;
  LRelated.Items.Clear;
  for j := 0 to High(Offers) do LRelated.Items.Add(Offers[j].Text);
  if LRelated.Items.Count > 0 then LRelated.ItemIndex := 0;
end;

procedure TBuildForm.FillColumns;
var
  t, j, k, n, first: Integer;
begin
  first := LCols.TopIndex;
  LCols.Items.BeginUpdate;
  LCols.Items.Clear;
  n := 0;
  ColT := nil;
  ColIs := nil;
  for t := 0 to High(B.Tables) do
    with Tables[B.Tables[t].Table] do
      for j := 0 to High(Columns) do
      begin
        SetLength(ColT, n + 1);
        SetLength(ColIs, n + 1);
        ColT[n] := t;
        ColIs[n] := Columns[j].Name;
        LCols.Items.Add(ColumnText(t, Columns[j].Name));
        for k := 0 to High(B.Columns) do
          if (B.Columns[k].T = t) and (B.Columns[k].Name = Columns[j].Name) then LCols.Checked[n] := True;
        Inc(n);
      end;
  LCols.Items.EndUpdate;
  LCols.TopIndex := first;
end;

procedure TBuildForm.FillChosen;
var
  i, was: Integer;
  s: string;
begin
  was := LChosen.ItemIndex;
  LChosen.Items.Clear;
  for i := 0 to High(B.Columns) do
  begin
    s := ColumnText(B.Columns[i].T, B.Columns[i].Name);
    if B.Columns[i].Total <> qtNone then s := TotalNames[B.Columns[i].Total] + ' of ' + s;
    if B.Columns[i].Sort = qsUp then s := s + '   (sorted up)';
    if B.Columns[i].Sort = qsDown then s := s + '   (sorted down)';
    LChosen.Items.Add(s);
  end;
  LChosen.ItemIndex := Min(was, LChosen.Items.Count - 1);
  ChosenPicked(nil);
end;

{ the rows of the filters into B, as they stand }
procedure TBuildForm.ReadFilters;
var
  i, c: Integer;
begin
  for i := 0 to High(Rows) do
  begin
    c := Rows[i].Column.ItemIndex;
    if (c >= 0) and (c <= High(ColT)) then
    begin
      B.Filters[i].T := ColT[c];
      B.Filters[i].Name := ColIs[c];
    end;
    B.Filters[i].Op := TBuildOp(Max(0, Rows[i].Op.ItemIndex));
    B.Filters[i].FromCell := Rows[i].Kind.ItemIndex = 1;
    B.Filters[i].Value := Rows[i].Value.Text;
    B.Filters[i].SkipEmpty := Rows[i].Skip.Checked;
  end;
end;

procedure TBuildForm.FillFilters;
var
  i, j: Integer;
  r: TFilterRow;
  op: TBuildOp;
  x: TControl;

  function Combo(x_, w: Integer): TFlatCombo;
  begin
    Result := TFlatCombo.Create(r.Panel);
    Result.Parent := r.Panel;
    Result.SetBounds(S_(x_), S_(2), S_(w), S_(32));
  end;

begin
  for i := 0 to High(Rows) do
  begin
    Rows[i].Panel.Visible := False;
    Application.ReleaseComponent(Rows[i].Panel);      { one of its buttons may be why we are here }
  end;
  SetLength(Rows, Length(B.Filters));
  for i := 0 to High(B.Filters) do
  begin
    r := Default(TFilterRow);
    r.Panel := TPanel.Create(Self);
    r.Panel.Parent := Box;
    r.Panel.BevelOuter := bvNone;
    r.Panel.Color := Color;
    r.Panel.SetBounds(0, i * S_(38), S_(940), S_(38));
    r.Column := Combo(0, 270);
    for j := 0 to High(ColT) do
    begin
      r.Column.Items.Add(ColumnText(ColT[j], ColIs[j]));
      if (ColT[j] = B.Filters[i].T) and (ColIs[j] = B.Filters[i].Name) then r.Column.ItemIndex := j;
    end;
    r.Op := Combo(280, 150);
    for op := Low(TBuildOp) to High(TBuildOp) do r.Op.Items.Add(OpNames[op]);
    r.Op.ItemIndex := Ord(B.Filters[i].Op);
    r.Kind := Combo(440, 100);
    r.Kind.Items.Add('value');
    r.Kind.Items.Add('cell');
    r.Kind.ItemIndex := Ord(B.Filters[i].FromCell);
    r.Value := FlatField(r.Panel, S_(550), S_(2), S_(170));
    r.Value.Text := B.Filters[i].Value;
    r.Skip := TCheckBox.Create(r.Panel);
    r.Skip.Parent := r.Panel;
    r.Skip.Caption := 'Skip if cell empty';
    r.Skip.Font.Height := -S_(14);
    r.Skip.SetBounds(S_(732), S_(6), S_(160), S_(24));
    r.Skip.Checked := B.Filters[i].SkipEmpty;
    with FlatButton(r.Panel, 'X', S_(896), S_(2), S_(36), False) do
    begin
      Tag := i;
      OnClick := @DropFilter;
    end;
    Rows[i] := r;
  end;
end;

procedure TBuildForm.FillAll;
begin
  Msg.Caption := '';
  FillTables;
  FillOffers;
  FillColumns;
  FillChosen;
  FillFilters;
end;

procedure TBuildForm.BasePicked(Sender: TObject);
begin
  if (CBase.ItemIndex < 0) or ((Length(B.Tables) > 0) and (B.Tables[0].Table = CBase.ItemIndex)) then exit;
  B := Default(TQueryBuild);
  ChCount.Checked := False;
  SetLength(B.Tables, 1);
  B.Tables[0].Table := CBase.ItemIndex;
  B.Tables[0].Parent := -1;
  FillAll;
end;

procedure TBuildForm.UsedPicked(Sender: TObject);
var
  i: Integer;
begin
  i := LUsed.ItemIndex;
  Filling := True;
  ChKeep.Enabled := i > 0;
  ChKeep.Checked := (i > 0) and B.Tables[i].Keep;
  Filling := False;
end;

procedure TBuildForm.KeepClicked(Sender: TObject);
begin
  if not Filling and (LUsed.ItemIndex > 0) then B.Tables[LUsed.ItemIndex].Keep := ChKeep.Checked;
end;

procedure TBuildForm.RemoveTable(Sender: TObject);
begin
  if LUsed.ItemIndex < 0 then exit;
  if LUsed.ItemIndex = 0 then
  begin
    Msg.Caption := 'The first table is chosen at the top';
    exit;
  end;
  ReadFilters;
  RemoveBuildTable(B, LUsed.ItemIndex);
  FillAll;
end;

procedure TBuildForm.AddRelated(Sender: TObject);
var
  i: Integer;
begin
  i := LRelated.ItemIndex;
  if (i < 0) or (i > High(Offers)) then exit;
  ReadFilters;
  SetLength(B.Tables, Length(B.Tables) + 1);
  B.Tables[High(B.Tables)] := Offers[i].Join;
  FillAll;
  LUsed.ItemIndex := High(B.Tables);
  UsedPicked(nil);
end;

type
  { a join the database has no key for }
  THandForm = class(TForm)
  public
    Tables: TDbTables;
    CTable, COwn, COther: TFlatCombo;
    procedure TablePicked(Sender: TObject);
  end;

procedure THandForm.TablePicked(Sender: TObject);
var
  j: Integer;
begin
  COwn.Items.Clear;
  if CTable.ItemIndex < 0 then exit;
  for j := 0 to High(Tables[CTable.ItemIndex].Columns) do COwn.Items.Add(Tables[CTable.ItemIndex].Columns[j].Name);
  COwn.ItemIndex := 0;
  COwn.Invalidate;
end;

procedure TBuildForm.JoinByHand(Sender: TObject);
var
  f: THandForm;
  i, n: Integer;

  function Combo(y: Integer; const cap: string): TFlatCombo;
  begin
    FlatLabel(f, cap, S_(20), S_(y + 6));
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(S_(150), S_(y), S_(290), S_(32));
  end;

begin
  if Length(B.Tables) = 0 then exit;
  f := THandForm.CreateNew(Self);
  try
    f.Tables := Tables;
    f.Scaled := False;
    f.Caption := 'Join by Hand';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(460);
    f.ClientHeight := S_(210);
    ThemeDialog(f);
    f.CTable := Combo(20, 'Table to add');
    f.COwn := Combo(62, 'its column');
    f.COther := Combo(104, 'is equal to');
    for i := 0 to High(Tables) do f.CTable.Items.Add(Tables[i].Name);
    for i := 0 to High(ColT) do f.COther.Items.Add(ColumnText(ColT[i], ColIs[i]));
    f.CTable.OnSelect := @f.TablePicked;
    f.CTable.ItemIndex := 0;
    f.TablePicked(nil);
    f.COther.ItemIndex := 0;
    FlatButton(f, 'Add', S_(250), S_(160), S_(90), True, mrOk);
    FlatButton(f, 'Cancel', S_(350), S_(160), S_(90), False, mrCancel);
    if (f.ShowModal = mrOk) and (f.CTable.ItemIndex >= 0) and (f.COwn.ItemIndex >= 0) and (f.COther.ItemIndex >= 0) then
    begin
      CloseFlatPopups;
      ReadFilters;
      n := Length(B.Tables);
      SetLength(B.Tables, n + 1);
      B.Tables[n] := Default(TBuildTable);
      B.Tables[n].Table := f.CTable.ItemIndex;
      B.Tables[n].Parent := ColT[f.COther.ItemIndex];
      SetLength(B.Tables[n].ParentColumns, 1);
      SetLength(B.Tables[n].Columns, 1);
      B.Tables[n].ParentColumns[0] := ColIs[f.COther.ItemIndex];
      B.Tables[n].Columns[0] := Tables[f.CTable.ItemIndex].Columns[f.COwn.ItemIndex].Name;
      FillAll;
    end;
    CloseFlatPopups;
  finally
    f.Free;
  end;
end;

procedure TBuildForm.ColumnTicked(Sender: TObject);
var
  i, k, n: Integer;
  on_, have: Boolean;
begin
  { the list does not say which line was ticked: the choices are brought in line with all of them }
  for i := 0 to High(ColT) do
  begin
    on_ := LCols.Checked[i];
    have := False;
    for k := High(B.Columns) downto 0 do
      if (B.Columns[k].T = ColT[i]) and (B.Columns[k].Name = ColIs[i]) then
      begin
        have := True;
        if not on_ then
        begin
          for n := k to High(B.Columns) - 1 do B.Columns[n] := B.Columns[n + 1];
          SetLength(B.Columns, Length(B.Columns) - 1);
        end;
      end;
    if on_ and not have then
    begin
      n := Length(B.Columns);
      SetLength(B.Columns, n + 1);
      B.Columns[n] := Default(TBuildColumn);
      B.Columns[n].T := ColT[i];
      B.Columns[n].Name := ColIs[i];
      LChosen.ItemIndex := -1;
      FillChosen;
      LChosen.ItemIndex := n;
    end;
  end;
  Msg.Caption := '';
  FillChosen;
end;

procedure TBuildForm.ChosenPicked(Sender: TObject);
var
  i: Integer;
begin
  i := LChosen.ItemIndex;
  Filling := True;
  if (i >= 0) and (i <= High(B.Columns)) then
  begin
    CTotal.ItemIndex := Ord(B.Columns[i].Total);
    CSort.ItemIndex := Ord(B.Columns[i].Sort);
  end
  else
  begin
    CTotal.ItemIndex := -1;
    CSort.ItemIndex := -1;
  end;
  CTotal.Invalidate;
  CSort.Invalidate;
  Filling := False;
end;

procedure TBuildForm.Move_(by: Integer);
var
  i: Integer;
  c: TBuildColumn;
begin
  i := LChosen.ItemIndex;
  if (i < 0) or (i + by < 0) or (i + by > High(B.Columns)) then exit;
  c := B.Columns[i];
  B.Columns[i] := B.Columns[i + by];
  B.Columns[i + by] := c;
  FillChosen;
  LChosen.ItemIndex := i + by;
  ChosenPicked(nil);
end;

procedure TBuildForm.MoveUp(Sender: TObject);
begin
  Move_(-1);
end;

procedure TBuildForm.MoveDown(Sender: TObject);
begin
  Move_(1);
end;

procedure TBuildForm.TotalPicked(Sender: TObject);
var
  i, j: Integer;
  total: TBuildTotal;
begin
  i := LChosen.ItemIndex;
  if Filling or (i < 0) then exit;
  total := TBuildTotal(Max(0, CTotal.ItemIndex));
  Msg.Caption := '';
  if total in [qtSum, qtAverage] then
    with Tables[B.Tables[B.Columns[i].T].Table] do
      for j := 0 to High(Columns) do
        if (Columns[j].Name = B.Columns[i].Name) and not CanAdd(Dialect, Columns[j].TypeName) then
        begin
          Msg.Caption := Columns[j].Name + ' is not a number: it can be counted, but not added up or averaged';
          ChosenPicked(nil);
          exit;
        end;
  B.Columns[i].Total := total;
  FillChosen;
end;

procedure TBuildForm.SortPicked(Sender: TObject);
begin
  if Filling or (LChosen.ItemIndex < 0) then exit;
  B.Columns[LChosen.ItemIndex].Sort := TBuildSort(Max(0, CSort.ItemIndex));
  FillChosen;
end;

procedure TBuildForm.CountClicked(Sender: TObject);
begin
  B.CountRows := ChCount.Checked;
end;

procedure TBuildForm.AddFilter(Sender: TObject);
var
  n: Integer;
begin
  if Length(ColT) = 0 then exit;
  ReadFilters;
  n := Length(B.Filters);
  SetLength(B.Filters, n + 1);
  B.Filters[n] := Default(TBuildFilter);
  B.Filters[n].T := ColT[0];
  B.Filters[n].Name := ColIs[0];
  FillFilters;
end;

procedure TBuildForm.DropFilter(Sender: TObject);
var
  i, k: Integer;
begin
  ReadFilters;
  i := TComponent(Sender).Tag;
  for k := i to High(B.Filters) - 1 do B.Filters[k] := B.Filters[k + 1];
  SetLength(B.Filters, Length(B.Filters) - 1);
  FillFilters;
end;

{ ---- several queries combined: one is on show at a time ---- }

procedure TBuildForm.StorePart;
begin
  ReadFilters;
  U.Parts[Cur] := CopyBuild(B);
end;

procedure TBuildForm.ShowPart(i: Integer);
var
  k: Integer;
  s: string;
begin
  Cur := i;
  B := CopyBuild(U.Parts[i]);
  CPart.Items.Clear;
  for k := 0 to High(U.Parts) do CPart.Items.Add('Query ' + IntToStr(k + 1) + ' of ' + IntToStr(Length(U.Parts)));
  CPart.ItemIndex := i;
  CPart.Invalidate;
  CPart.Visible := Length(U.Parts) > 1;
  BDrop.Visible := Length(U.Parts) > 1;
  ChSame.Visible := Length(U.Parts) > 1;
  if Length(B.Tables) > 0 then CBase.ItemIndex := B.Tables[0].Table else CBase.ItemIndex := -1;
  CBase.Invalidate;
  ChCount.Checked := B.CountRows;
  { only the first query names the columns and sorts them }
  CSort.Enabled := i = 0;
  if i = 0 then LResult.Caption := 'In the result, in this order (also the order of sorting)'
  else
  begin
    s := '';
    for k := 0 to High(U.Parts[0].Columns) do
    begin
      if s <> '' then s := s + ', ';
      s := s + U.Parts[0].Columns[k].Name;
    end;
    if U.Parts[0].CountRows then
    begin
      if s <> '' then s := s + ', ';
      s := s + 'row count';
    end;
    if UTF8Length(s) > 40 then s := UTF8Copy(s, 1, 38) + '...';
    LResult.Caption := 'To go under query 1''s columns, in order: ' + s;
  end;
  FillAll;
end;

procedure TBuildForm.PartPicked(Sender: TObject);
var
  i: Integer;
begin
  i := CPart.ItemIndex;
  if (i < 0) or (i = Cur) then exit;
  StorePart;
  ShowPart(i);
end;

procedure TBuildForm.AddPart(Sender: TObject);
begin
  if (Length(B.Columns) = 0) and not B.CountRows then
  begin
    Msg.Caption := 'First tick the columns of this query';
    exit;
  end;
  StorePart;
  SetLength(U.Parts, Length(U.Parts) + 1);
  U.Parts[High(U.Parts)] := Default(TQueryBuild);
  ShowPart(High(U.Parts));
end;

procedure TBuildForm.DropPart(Sender: TObject);
var
  k: Integer;
begin
  if Length(U.Parts) < 2 then exit;
  for k := Cur to High(U.Parts) - 1 do U.Parts[k] := U.Parts[k + 1];
  SetLength(U.Parts, Length(U.Parts) - 1);
  ShowPart(Min(Cur, High(U.Parts)));
end;

procedure TBuildForm.SameClicked(Sender: TObject);
begin
  U.KeepSame := ChSame.Checked;
end;

procedure TBuildForm.Done(Sender: TObject);
var
  why: string;
  n: Integer;
begin
  StorePart;
  why := BuildUnionSql(Dialect, Tables, U, Sql, Params);
  if why = '' then begin ModalResult := mrOk; exit; end;
  { show the query the message is about }
  if Copy(why, 1, 6) = 'Query ' then
  begin
    n := StrToIntDef(Copy(why, 7, Pos(':', why) - 7), 0) - 1;
    if (n >= 0) and (n <= High(U.Parts)) and (n <> Cur) then ShowPart(n);
  end;
  Msg.Caption := why;
end;

function BuildDialog(Owner: TComponent; dialect: TSqlDialect; const tables: TDbTables; const keys: TDbKeys;
  var u: TBuildUnion; out sql: string; out params: TQueryParams): Boolean;
var
  f: TBuildForm;
  i: Integer;
  total: TBuildTotal;
  s: string;

  function List(x, y, w, h: Integer): TListBox;
  begin
    Result := TListBox.Create(f);
    Result.Parent := f;
    Result.SetBounds(S_(x), S_(y), S_(w), S_(h));
    Result.Color := Theme.Panel;
    Result.Font.Height := -S_(15);
  end;

  function Combo(x, y, w: Integer): TFlatCombo;
  begin
    Result := TFlatCombo.Create(f);
    Result.Parent := f;
    Result.SetBounds(S_(x), S_(y), S_(w), S_(32));
  end;

  function Check(const cap: string; x, y, w: Integer): TCheckBox;
  begin
    Result := TCheckBox.Create(f);
    Result.Parent := f;
    Result.Caption := cap;
    Result.Font.Height := -S_(14);
    Result.SetBounds(S_(x), S_(y), S_(w), S_(24));
  end;

begin
  sql := '';
  params := nil;
  f := TBuildForm.CreateNew(Owner);
  try
    f.Dialect := dialect;
    f.Tables := tables;
    f.Keys := keys;
    { the choices are changed in place: they must be copies, for Cancel }
    f.U.KeepSame := u.KeepSame;
    SetLength(f.U.Parts, Max(1, Length(u.Parts)));
    for i := 0 to High(u.Parts) do f.U.Parts[i] := CopyBuild(u.Parts[i]);
    f.Scaled := False;
    f.Caption := 'Query Builder';
    f.BorderStyle := bsDialog;
    f.Position := poOwnerFormCenter;
    f.ClientWidth := S_(980);
    f.ClientHeight := S_(670);
    ThemeDialog(f);

    FlatLabel(f, 'Start with table', S_(20), S_(24));
    f.CBase := Combo(160, 18, 300);
    for i := 0 to High(tables) do
    begin
      s := tables[i].Name;
      if (tables[i].Schema <> '') and not tables[i].Current then s := tables[i].Schema + '.' + s;
      f.CBase.Items.Add(s);
    end;

    f.CPart := Combo(478, 18, 144);
    f.CPart.OnSelect := @f.PartPicked;
    FlatButton(f, 'Combine with another', S_(630), S_(18), S_(184), False).OnClick := @f.AddPart;
    f.BDrop := FlatButton(f, 'Remove query', S_(822), S_(18), S_(138), False);
    f.BDrop.OnClick := @f.DropPart;

    FlatLabel(f, 'Tables in the query', S_(20), S_(62));
    f.LUsed := List(20, 86, 400, 104);
    f.LUsed.OnClick := @f.UsedPicked;
    FlatButton(f, 'Remove', S_(20), S_(196), S_(100), False).OnClick := @f.RemoveTable;
    f.ChKeep := Check('Keep rows without a match', 134, 200, 286);
    f.ChKeep.OnChange := @f.KeepClicked;
    FlatLabel(f, 'Related tables', S_(440), S_(62));
    f.LRelated := List(440, 86, 520, 104);
    f.LRelated.OnDblClick := @f.AddRelated;
    FlatButton(f, 'Add', S_(440), S_(196), S_(100), True).OnClick := @f.AddRelated;
    FlatButton(f, 'Join by hand...', S_(550), S_(196), S_(150), False).OnClick := @f.JoinByHand;

    FlatLabel(f, 'Columns (tick to show)', S_(20), S_(240));
    f.LCols := TCheckListBox.Create(f);
    f.LCols.Parent := f;
    f.LCols.SetBounds(S_(20), S_(264), S_(300), S_(208));
    f.LCols.Color := Theme.Panel;
    f.LCols.Font.Height := -S_(15);
    f.LCols.OnClickCheck := @f.ColumnTicked;
    f.LResult := FlatLabel(f, '', S_(340), S_(240));
    f.LChosen := List(340, 264, 440, 208);
    f.LChosen.OnClick := @f.ChosenPicked;
    FlatButton(f, 'Up', S_(800), S_(264), S_(75), False).OnClick := @f.MoveUp;
    FlatButton(f, 'Down', S_(885), S_(264), S_(75), False).OnClick := @f.MoveDown;
    FlatLabel(f, 'Total', S_(800), S_(306));
    f.CTotal := Combo(800, 328, 160);
    for total := Low(TBuildTotal) to High(TBuildTotal) do f.CTotal.Items.Add(TotalNames[total]);
    f.CTotal.OnSelect := @f.TotalPicked;
    FlatLabel(f, 'Sort', S_(800), S_(368));
    f.CSort := Combo(800, 390, 160);
    f.CSort.Items.Add('Not sorted');
    f.CSort.Items.Add('Up');
    f.CSort.Items.Add('Down');
    f.CSort.OnSelect := @f.SortPicked;
    f.ChCount := Check('Count rows', 800, 436, 160);
    f.ChCount.OnChange := @f.CountClicked;

    FlatLabel(f, 'Filters (all must hold)', S_(20), S_(488));
    FlatButton(f, 'Add filter', S_(200), S_(480), S_(110), False).OnClick := @f.AddFilter;
    f.ChSame := Check('Combined result: keep rows that are the same', 340, 486, 420);
    f.ChSame.Checked := f.U.KeepSame;
    f.ChSame.OnChange := @f.SameClicked;
    f.Box := TScrollBox.Create(f);
    f.Box.Parent := f;
    f.Box.BorderStyle := bsNone;
    f.Box.SetBounds(S_(20), S_(516), S_(960), S_(96));

    f.Msg := FlatLabel(f, '', S_(20), S_(632));
    FlatButton(f, 'Use this SQL', S_(720), S_(624), S_(140), True).OnClick := @f.Done;
    FlatButton(f, 'Cancel', S_(870), S_(624), S_(90), False, mrCancel);

    f.ShowPart(0);
    f.CBase.OnSelect := @f.BasePicked;
    Result := f.ShowModal = mrOk;
    CloseFlatPopups;
    if Result then
    begin
      u := f.U;
      sql := f.Sql;
      params := f.Params;
    end;
  finally
    f.Free;
  end;
end;

end.

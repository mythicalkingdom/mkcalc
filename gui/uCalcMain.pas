unit uCalcMain;
{$mode objfpc}{$H+}
{ mkcalc: the main window - menu, tool bar, formula bar, grid, sheet tabs, status. }

interface

uses
  uSpell, uSpellDlg, uConsolidate,
  Classes, SysUtils, Graphics, Controls, Forms, Menus, StdCtrls, ExtCtrls, Dialogs, LCLType, Clipbrd, Math,
  uTheme, uFlat, uStyles, uTabs, uGrid, uSheet, uWorkbook, uCalc, uUndo, uPointing, uArray, uPageSetup, uRecovery, uSheetModel, uChart, uChartDlg, uChartPaint, uAboutDlg, uVersion, uFind, uFindDlg, uAutoSum, uSort, uSortDlg, uFilter, uFilterDlg, uPasteDlg, uNamesDlg, uFmtDlg, uProtect, uComplete, uDataTools, uLinkDlg, LCLIntf, uWhatIf, uFuncDlg, uSheetPdf, uPrintDlg, uPreviewDlg, uCondDlg, uValDlg, uCellHelper, uHelperSetupDlg, uValidate, uQuery, uDbConn, uQueryDlg, uPivot, uPivotDlg, uMacroDlg, uMoveDlg, uTable, uTableDlg, uChooseDlg, uCarry, uExternal, uSafeFile, uJsonExport, uCsv, uImportDlg, uVbaValue, uVbaProj, uVbaRun, uVbaExcel, uFormula, uEditOps, uControls, uControlDlg, uSlicer, uSlicerDlg, BGRABitmap, BGRABitmapTypes;

const
  HelperCmdBase = 1000;      { menu commands of helper actions: base + helper * 100 + action }

const
  UsualSize = -1;

type
  TAreaList = array of TRect;

  TCmd = (cmNone, cmNew, cmNewWindow, cmOpenWindow, cmClose, cmNextBook, cmUpdateLinks, cmMoveSheet, cmOpen, cmImportText, cmPrint, cmPreview, cmPrintArea, cmPrintAreaClear, cmRepeatRows, cmRepeatCols, cmRepeatClear, cmRecent1, cmRecent2, cmRecent3, cmRecent4, cmRecent5, cmRecent6, cmRecent7, cmRecent8, cmRecentMenu, cmSave, cmSaveAs, cmExportJson, cmPassword, cmQuit, cmSlicer, cmControls, cmCtlButton, cmCtlCheck, cmCtlOption, cmCtlDrop, cmCtlList, cmCtlSpin, cmCtlScroll, cmCtlGroup, cmCtlLabel,
          cmUndo, cmRedo, cmNames, cmCondFormat, cmFunction2, cmSort, cmSortAsc, cmSortDesc, cmFilter, cmAutoFilter, cmTableSettings, cmValidation, cmNote, cmChart, cmTable, cmPivot, cmPivotRefresh, cmPivotRemove, cmQuery, cmQueryEdit, cmQueryRefresh, cmQueryRefreshAll, cmQueryRemove, cmDbConnections, cmHelperAgain, cmHelperInput, cmHelpers, cmHelperSep, cmShowAllRows, cmHideRows, cmHideCols, cmUnhide, cmAutoSum, cmFillDown, cmFillRight, cmFillSeries, cmInsertDate, cmInsertTime, cmFind, cmReplace, cmFindNext, cmFindPrev, cmCut, cmCopy, cmPaste, cmPasteSpecial, cmClear, cmSelectAll,
          cmInsertRow, cmInsertCol, cmInsertDown, cmInsertRight, cmDeleteUp, cmDeleteLeft, cmInsertSheet, cmDeleteRow, cmDeleteCol, cmDeleteSheet, cmRenameSheet, cmHideSheet, cmUnhideSheet,
          cmBold, cmItalic, cmUnderline, cmAlignLeft, cmAlignCenter, cmAlignRight,
          cmFmtGeneral, cmFmtNumber, cmFmtThousands, cmFmtPercent, cmFmtDate, cmFmtTime, cmFmtMoney,
          cmZoomIn, cmZoomOut, cmZoom50, cmZoom75, cmZoom100, cmZoom125, cmZoom150, cmZoom200, cmZoomCustom, cmFreeze, cmUnfreeze, cmSplit, cmDark, cmAbout,
          cmFontColor, cmFillColor, cmBorderBox, cmBorderNone, cmBorderMenu, cmWrap, cmFunction, cmRunMacro,
          cmColWidth, cmRowHeight, cmFitCols, cmFitRows, cmContextKey,
          cmInsertAsk, cmDeleteAsk, cmFormatCells, cmStrike, cmMerge, cmUnmerge,
          cmDecMore, cmDecLess, cmRemoveDups, cmTextColumns, cmGoTo, cmShowFormulas, cmPainter,
          cmTabColor, cmProtect, cmUnprotect, cmGroup, cmUngroup, cmHideDetail, cmShowDetail,
          cmClearFormats, cmPasteValues,
          cmGridlines, cmSpill, cmPageBreak, cmNoPageBreak, cmInsertCopied, cmGoalSeek, cmSubtotals,
          cmLink, cmOpenLink, cmRemoveLink, cmTracePrec, cmTraceDeps, cmTraceClear, cmPicture, cmFlashFill, cmSpelling, cmConsolidate, cmDataTable, cmScenarios, cmSparklines, cmRemoveSparklines);

  TAskSpelling = function(const word: string; suggestions: TStrings; out change: string): TSpellAnswer of object;

  { a file that was read for its values only, because a formula names it and it is not open }
  TSourceBook = class
    Path: string;
    Book: TWorkbook;
    Calc: TCalc;
    destructor Destroy; override;
  end;

  { a workbook that is open but not the one shown: what the window holds for the one it shows }
  TDocState = class
    Book: TWorkbook;
    Calc: TCalc;
    Undo: TUndoStack;
    Models: TList;
    Sources: TList;           { the closed files read for this workbook (TSourceBook) }
    FileName, LeftOut: string;
    Modified: Boolean;
    Current, Row, Col: Integer;
    View: TGridView;          { where the grid was scrolled to, both panes of a split view }
    RecoveryNo: Integer;      { the number of its recovery copy; 0 none yet }
    { macros that run by themselves: 0 none or not asked yet, 1 allowed, 2 not to run }
    Events: Integer;
    Handlers: TStringList;    { "module.procedure" of each event macro the workbook has }
    destructor Destroy; override;
  end;

  TMacroEvent = (meOpen, meActivate, meChange, meSelect);
  TPendingEvent = record
    Kind: TMacroEvent;
    SheetId: Integer;
    Area: TRange;
  end;

  { a formula of another workbook that moved with cells of the one being changed }
  TFollowed = record
    Doc: TDocState;
    SheetId, R, C: Integer;
    Before, After: string;
  end;
  TFollowStep = class
    Id: Integer;
    Items: array of TFollowed;
  end;

  TMainForm = class(TForm)
  private
    FSteps: TList;              { one TFollowStep for each undoable change that other workbooks followed }
    FPending: TFollowStep;
    FDocs: TList;               { one TDocState for each open workbook, in tab order }
    FDoc: Integer;              { the one shown: its state is in FBook, FCalc ... and not in the list }
    FStyleNames: array of string;
    FStyles: array of TCsvStyle;
    FDropsAgreed: array of string;    { files, with what they lose, that saving has been agreed to for }
    FBooks: TFlatTabs;          { the workbook tabs, there when two or more are open }
    FSingle: Boolean;
    FCloseAnswer: TModalResult;
    FMenu: TFlatMenuBar;
    FBar, FFormulaBar: TPanel;
    FName, FFx: TEdit;
    FContext: TFlatContextMenu;
    FShowFormulas: Boolean;
    FSpill: Boolean;
    FPainting: Boolean;              { the format painter is waiting for where to paint }
    FPaint: array of array of TCellStyle;
    FTyped: string;                  { what was in the cell editor at the last look, for completing from the column }
    FComplete: TCompleter;
    FCompleteFor: TCustomEdit;
    FFontBox, FSizeBox: TFlatCombo;
    FGrid: TFlatGrid;
    FTabs: TFlatTabs;
    FStatus: TFlatStatus;
    FBtnB, FBtnI, FBtnU, FBtnFont, FBtnFill: TFlatTool;
    FCtx: TPanel;                 { the strip that changes with the menu or the mode }
    FCtxGroup, FMenuGroup: Integer;
    FPalette: TFlatPalette;
    FPaletteFor: TCmd;
    FPrintSetup: TSheetPageSetup;
    FBorderList: TFlatList;
    FAutoList: TFlatList;
    FAutoItems: TStringList;
    FAutoCol: Integer;
    FHelpers: array of THelperInfo;
    FHelperCmds, FHelperKeys: TStringList;    { the helpers file: command lines, and 'combo|helper/action' }
    FHelperBusy: Boolean;                     { a helper is running: nothing else is taken from the keys or menus }
    FHelperNoAsk: Boolean;
    FRecovery: TRecovery;
    FAutoTimer: TTimer;
    FEdits, FKept: Integer;                    { changes made, and how many the recovery copies hold }
    FRecoveryNos: Integer;
    FQueryNoAsk: Boolean;          { the self test: no questions before a query runs or replaces cells }
    FControlMenu: TPopupMenu;     { the entries of a drop-down control }
    FSlicerChoice: TStringList;   { what a click on a slicer asks for, until it is done }
    FControlAt: Integer;
    FPasswordAnswer: string;       { the self test: what is typed when a password is asked for }
    FLeftOut: string;              { what the Excel file just opened holds that was not read }
    FQueryCancel: Boolean;
    FQueryStart: QWord;
    FQueryWait: TForm;
    FQueryError: string;
    FAutoArea: TFilterArea;
    FListCell: Boolean;      { the pop-up list under the cursor is the list of a validation rule, not an AutoFilter }
    FBorderItems: TStringList;
    FFuncs: TStringList;
    FUndo: TUndoStack;
    FMacroError: string;       { what the last macro stopped with, '' when it ran }
    FEditR, FEditC: Integer;
    FPtStart, FPtLen: Integer;       { the address that pointing put into the formula: where, how long (-1 none) }
    FPtText: string;                 { the text as pointing left it: when it differs, the user typed }
    FPtOld: TRefSpan;
    FPtOldUsed: Boolean;
    FFxBook: TDocState;       { the workbook that formula belongs to, when another one is shown to point into; nil none }
    FLinking: Boolean;
    FSources: TList;           { the closed files read for the workbook shown }
    FFxSheet, FFxR, FFxC: Integer;   { a formula typed for a cell of another sheet than the one shown (pointing across sheets): -1 none }
    FInEnd: Boolean;
    FNoRemember: Boolean;
    FSortRange: TRange;
    FFindForm: TFindForm;
    FBook: TWorkbook;
    { the cell whose arrows are showing, and how many steps out they go }
    FSpeller: TSpeller;
    FConsRefs: string;
    FConsFunc: TConsFunc;
    FConsTop, FConsLeft: Boolean;
    FPicClip: TKeptItem;       { the picture copied last, when it was a picture and not a chart (Xml '' : none) }
    FTraceSheet: TSheet;
    FTraceR, FTraceC, FTraceDepth: Integer;
    FTraceBack: Boolean;
    FCalc: TCalc;
    FModels: TList;
    FCurrent: Integer;
    FFile: string;
    FModified: Boolean;
    FSettingFx: Boolean;
    FClipSheet: TSheet;          { what was copied: formulas are shifted from here when it is pasted }
    FClipRange: TRange;
    FClipText: string;
    FClipCut: Boolean;
    FClipShown: array of Integer;     { the rows of FClipRange that were copied: a filter leaves some behind }
    FClipRows, FClipCols: Boolean;    { whole rows or columns were what was copied }
    FClipDoc: TObject;           { the workbook (TDocState) it was copied in }
    FChartClip: TChartDef;       { a copied chart }
    FHasChartClip: Boolean;
    FChartBook: TWorkbook;        { the workbook the chart was copied in (only compared, never read) }
    FChartData: TChartCopy;       { and its figures, for pasting into another }
    procedure ParkDocument;
    procedure FetchDocument(i: Integer);
    procedure ShowDocument;
    procedure UpdateBooks;
    procedure AddDocumentSlot;
    function Untouched: Boolean;
    procedure BookSelected(Sender: TObject; Index: Integer);
    procedure BookClosed(Sender: TObject; Index: Integer);
    procedure BookMoved(Sender: TObject; From, To_: Integer);
    function DocCaption(i: Integer): string;
    { the sheet tabs of the workbook shown, from its models }
    procedure FillTabs;
    { brings what formulas read from the other open workbooks up to date }
    procedure RefreshLinks;
    procedure RefsMoved(sh: TSheet; m: TRefMapper);
    procedure SheetWasRenamed(const oldName, newName: string);
    procedure FollowIn(i: Integer; sheetName: string; m: TRefMapper; const newName: string);
    procedure KeepFollowed;
    procedure Unfollow(id: Integer; redo: Boolean);
    procedure RefreshDoc(i, depth: Integer);
    function Pointing: Boolean;
    function ReadBook(const fn: string; out note: string; import: PTextImport = nil): TWorkbook;
    procedure LoadProtected(book: TWorkbook; const fn: string; skipped: TStrings);
    function LinkFile(e: TExternalSheet): string;
    function OpenDocOf(const fn: string): Integer;
    function ReadSource(const fn: string): Boolean;
    function SourceOf(const fn: string): TObject;
    procedure DropSources(const fn: string);
    procedure ReadTyped;
    procedure UpdateLinks;
    procedure MoveSheetCommand;
    function ClosedSourceNote: string;
    procedure BuildMenus;
    procedure BuildBars;
    function AddButton(host: TWinControl; const Cap, Tip: string; Cmd: TCmd; x, w: Integer; Style: TFontStyles = []): TFlatTool;
    procedure ShowGroup(g: Integer);
    procedure MenuOpened(Sender: TObject; Index: Integer);
    procedure EditState(Sender: TObject);
    procedure FxEnterExit(Sender: TObject);
    procedure PalettePicked(Sender: TObject);
    procedure ShowPalette(Cmd: TCmd; Anchor: TControl);
    procedure InsertFunction(i: Integer);
    procedure ApplyColor(Cmd: TCmd; rgb: Integer);
    procedure BorderPicked(Sender: TObject);
    procedure AutoPicked(Sender: TObject);
    procedure GridCellButton(Sender: TObject; r, c: Integer);
    procedure DoAutoFilter;
    procedure DoValidation;
    procedure HelperWait;
    function CallHelper(const info: THelperInfo; const request, id: string; out res: TCellReply): Boolean;
    procedure ShowHelperBlock(r, c: Integer; const res: TCellReply);
    function HelperBlockAtCursor(out idx: Integer): Boolean;
    procedure DoHelperInput;
    procedure ManageHelpers;
    function HelperKeyCheck(const Combo, Who: string): string;
    procedure DoNote;
    procedure DoInsertChart;
    procedure DoMakeTable;
    procedure DoTableSettings;
    procedure Filtered(before: TSheetSnap; sorted: Boolean);
    procedure SortFiltered(descending: Boolean);
    procedure FilterColumn(const criterion: string; on_: Boolean);
    procedure ChoiceLists(values, ticked: TStrings);
    procedure ShowChosen(values, ticked: TStrings);
    procedure ChooseSeveral;
    procedure RememberTableChange(const what: string);
    procedure EditChart(Sender: TObject; Index: Integer);
    procedure DeleteChart(Sender: TObject; Index: Integer);
    function ChartFormat: TClipboardFormat;
    procedure CopyOneChart(Index: Integer; Cut: Boolean);
    procedure PasteChart;
    procedure BeforeChartMove(Sender: TObject);
    function EntryRefused(const Rule: TValRule; const Msg: string): Boolean;
    procedure ToggleWrap;
    procedure UpdateMode;
    procedure Refuse(Sender: TObject);
    procedure ClearFormats;
    procedure Folded(Sender: TObject);
    procedure NotProtected;
  public
    procedure SheetMoved(Sender: TObject; From, To_: Integer);
    procedure SetProtection(on_: Boolean; const password: string);
    procedure GroupLines(deeper: Boolean);
    procedure FoldDetail(fold: Boolean);
  private
    procedure Remember(const what: string; r1, c1, r2, c2: Integer);
    procedure RememberSel(const what: string);
    function SelAreas(least: Integer = 1): TAreaList;
    function AreasTooBig(const areas: TAreaList; most: Int64): Boolean;
    function OneAreaOnly(const what: string): Boolean;
    function Trimmed(const sel: TRect; least: Integer = 0): TRect;
    procedure RememberAll(const what: string);
    procedure DoRunMacro;
    procedure ButtonPressed(Sender: TObject; index: Integer);
    procedure SlicerPressed(Sender: TObject; index: Integer);
    procedure RunSlicer(index: PtrInt);
    procedure ControlEntry(Sender: TObject);
    procedure ChooseControl;
    procedure ControlKindPicked(Sender: TObject);
    procedure EditControl(index: Integer);
    procedure RunButton(index: PtrInt);
    procedure ShowMacroSheet(Sender: TObject);
  public
    procedure RunMacroNamed(host: TGuiMacroHost; runner: TVbaRunner; const full, title: string);
    { a table of the selection, or of the block of data around the cursor; '' or why not }
    function MakeTableHere(hasHeader: Boolean): string;
    function TableCells(out g: TRange): Boolean;
    { the table under the cursor: its settings, giving it new ones ('' or why not), and making it plain cells }
    function TableHere(out s: TTableSettings): Integer;
    function ApplyTableSettings(const s: TTableSettings): string;
    procedure ConvertTableHere;
    procedure ChooseAt(r, c: Integer; const picked: array of string);
  private
    procedure BeforeCellEdit(Sender: TObject);
    procedure DoUndo(redo: Boolean);
    function PointEditor: TCustomEdit;
    procedure GridQueryPoint(Sender: TObject; var Allow: Boolean);
    procedure GridPoint(Sender: TObject; r1, c1, r2, c2: Integer; Final: Boolean);
    procedure EditorKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure FormulaChanged(Sender: TObject);
    procedure UpdateHighlights(ed: TCustomEdit);
    procedure PointKeys(ed: TCustomEdit; var Key: Word);
    function OriginSheet: Integer;
    function SheetRefName(i: Integer): string;
    procedure EndForeign(commit: Boolean);
    procedure RebuildSheets(index: Integer);
    procedure OpenFind(replaceMode: Boolean);
    procedure DoAutoSum;
    procedure DoSort(cmd: TCmd);
    procedure DoFilter(cmd: TCmd);
    procedure DoNames;
    procedure DoCondFormat;
    procedure DoPrint;
    procedure DoOpenWindow;
    function PrintRange(selection: Boolean): TRect;
    { the paper's choices with the sheet's print area and repeated titles }
    function SheetSetup(const Ps: TSheetPageSetup; Selection: Boolean): TSheetPageSetup;
    function CurrentPage: TSheetPageSetup;
    procedure PrintSetting(Cmd: TCmd);
    function PrintTitle: string;
    procedure PreviewSetup(const Ps: TSheetPageSetup; Selection: Boolean);
    procedure DoPreview;
    procedure DoExportJson;
    procedure SaveClicked(Sender: TObject);
    function PrintCount(const Ps: TSheetPageSetup; Selection: Boolean): Integer;
    procedure RecentMenu;
    procedure DoFunctionWizard;
    procedure FxLabelClick(Sender: TObject);
    procedure SortLabels(HasHeader: Boolean; Names: TStrings);
    procedure DoFill(cmd: TCmd);
    procedure GridZoom(Sender: TObject);
    procedure GridFill(Sender: TObject; const Src, Dst: TRect);
    procedure DragFill(const Src, Dst: TRect);
    procedure InsertNow(isDate: Boolean);
    procedure FillSelectionWithEntry;
    procedure AutoTick(Sender: TObject);
    procedure DropRecovery(d: TDocState);
    procedure OfferRecovery(Data: PtrInt);
    procedure EnterArray(const typed: string);
    procedure ArrayPartRefused(Sender: TObject);
    procedure WrapIfBroken;
    procedure FindAction(Act: TFindAction; const Find, Repl: string; const Opt: TFindOptions);
    function GoFind(back: Boolean; const Opt: TFindOptions; after: Boolean): Boolean;
    procedure DoReplace(const Opt: TFindOptions; const Repl: string);
    procedure DoReplaceAll(Opt: TFindOptions; const Repl: string);
    procedure ClearBlock(sh: TSheet; const g: TRange);
    procedure TabClosed(Sender: TObject; Index: Integer);
    procedure SizeBegin(Sender: TObject);
    procedure TabContext(Sender: TObject; Index: Integer);
    procedure TabRename(Sender: TObject; Index: Integer);
    procedure TabAdd(Sender: TObject);
    procedure ContextAtCell;
    procedure PasteWidths;
    procedure GridPicked(Sender: TObject);
    procedure StartPainting;
    procedure CompleteFromColumn;
    procedure AskShift(deleting: Boolean);
    procedure FillFontList;
    procedure FontPicked(Sender: TObject);
    procedure SizePicked(Sender: TObject);
    procedure AskFormat;
    procedure ToggleStrike;
    procedure DoRemoveDuplicates;
    procedure DoTextColumns;
    procedure LookComplete(data: PtrInt);
    procedure CompleteAccepted(Sender: TObject);
    procedure ShiftDecimals(delta: Integer);
    procedure AskSize(columns: Boolean);
    procedure FitSizes(columns: Boolean);
    procedure ButtonClick(Sender: TObject);
    procedure FormKey(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure MenuCommand(Cmd: Integer);
    procedure NewDocument;
    procedure SetDocument(book: TWorkbook; const fileName: string);
    procedure FillSheets;
    function Model: TSheetModel;
    function ActiveSheet: TSheet;
    procedure TabSelected(Sender: TObject; Index: Integer);
    procedure GridSelect(Sender: TObject);
    procedure GridClear(Sender: TObject);
    procedure SheetEdited(Sender: TObject);
    procedure FxKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure NameKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure UpdateBar;
    procedure UpdateStatus;
    procedure Touch;
    procedure UpdateTitle;
    function Confirm: Boolean;
    function SaveDoc(asNew: Boolean): Boolean;
    procedure DoOpen;
    procedure CloseQuery(Sender: TObject; var CanClose: Boolean);
    procedure CopySelection(cut: Boolean);
    procedure PasteClipboard;
    function FillShown(const g: TRange): string;
    procedure CarryShown(r, c: Integer; transposed: Boolean; carry: TCarry);
    function ClipGaps: Boolean;
    procedure PasteInternal;
    procedure InsertCopied;
    procedure DoGoalSeek;
    procedure DoDataTable;
    procedure DoScenarios;
    procedure DoTrace(precedents: Boolean);
    procedure ClearTrace;
    procedure DoInsertPicture;
    procedure DoFlashFill;
    procedure DoSpelling;
    procedure DoConsolidate;
    procedure DoSparklines;
    procedure DoRemoveSparklines;
    procedure CopyPicture(n: Integer);
    procedure PasteKeptPicture;
    procedure AddPicture(const k: TKeptItem; const what: string);
    function LinkHere: Integer;
    procedure EditLink;
    function GoToPlace(const place: string): Boolean;
    procedure GridMouseUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
    procedure DoSubtotals;
    procedure PasteTiles(h, w: Integer; out r, c, down, across: Integer);
    procedure GiveTexts(const texts: TNewTexts);
    function ClipBook(out book: TWorkbook; out fileName: string): Boolean;
    function ClipElsewhere: Boolean;
    function PasteAcross(const what: string; r, c: Integer; asValues, formats, contents, transposed: Boolean): Integer;
    procedure PasteSpecial;
    procedure ClearSelection;
    procedure ApplyStyle(Cmd: TCmd);
    procedure ApplyNumberFormat(const code: string);
    procedure InsertDelete(Cmd: TCmd);
    procedure RememberReferring(const what: string; sh: TSheet);
    function ParseAddress(const s: string; out r, c: Integer): Boolean;
    function QueryCancelCheck: Boolean;
    procedure QueryCancelClick(Sender: TObject);
    procedure QueryBusy(busy: Boolean);
    procedure TakeKeyboardBack;
    function FetchQuery(const q: TQueryDef; const conn: TDbConn; out res: TQueryResult; out used: string): string;
    function PreviewQuery(const q: TQueryDef; out res: TQueryResult): string;
    function QueryConnection(const q: TQueryDef; out conn: TDbConn): Boolean;
    function QueryAtCursor(out idx: Integer): Boolean;
    procedure DoQueryNew;
    procedure DoQueryEdit;
    procedure DoQueryRemove;
    procedure DoPivot;
    procedure DoPivotRefresh;
    procedure DoPivotRemove;
    function PivotHere(out idx: Integer): Boolean;
    procedure FigureEntered(r, c: Integer);
    function ApplyPivot(idx: Integer; const def: TPivotDef; const what: string; keepUndo: Boolean = True): Boolean;
    procedure DoQueryRefresh;
    procedure DoQueryRefreshAll;
    function QueryNotes(sheetNo, idx: Integer): string;
  public
    { reads the helpers file again and fills the Helpers menu; runs an action of a helper on the selection }
    procedure LoadHelpers;
    procedure RunHelperAction(HelperIdx, ActionIdx: Integer);
    { runs again what filled block idx of the sheet; False when nothing was changed }
    function RunHelperAgain(sheetNo, idx: Integer): Boolean;
    function HelperBlockOf(sheetNo, col: Integer): Integer;       { for a test: the block holding row 1 of column col (from 0), or -1 }
    { the cells a block's helper reads from now on; '' or why not }
    function SetHelperInput(sheetNo, idx: Integer; const area: string): string;
    { set by a test: do not ask before a helper's block replaces cells }
    property HelperNoAsk: Boolean read FHelperNoAsk write FHelperNoAsk;
    { runs q and puts the result on a sheet: idx is the query it replaces, -1 a new one.  True when cells were filled;
      otherwise LastQueryError says why ('' when the user said no) }
    function ApplyQuery(sheetNo, idx: Integer; const q: TQueryDef; const what: string; var firstUndo: Boolean): Boolean;
    function RefreshQuery(sheetNo, idx: Integer; var firstUndo: Boolean): Boolean;
    function QueryDir: string;
    property QueryNoAsk: Boolean read FQueryNoAsk write FQueryNoAsk;
    property PasswordAnswer: string read FPasswordAnswer write FPasswordAnswer;
    { File > Password: what protects the workbook when it is saved as an Excel file; '' takes it off }
    procedure DoPassword;
    { form controls: gives one a value (writing its cell), or puts a new one at the selection }
    procedure UseControl(index, value: Integer);
    { slicers: shows the items chosen; makes new ones for the table or pivot table at the cursor }
    procedure ChooseInSlicer(index: Integer; chosen: TStrings);
    procedure DoInsertSlicer;
    procedure AddSlicers(picked: TStrings);
    procedure DeleteObject(index: Integer);
    procedure DoInsertControl(kind: Integer);
    property LeftOutNote: string read FLeftOut;
    property LastQueryError: string read FQueryError;
    procedure StartWindow(const fn: string);
    function DocCount: Integer;
    property DocIndex: Integer read FDoc;
    procedure SelectDocument(i: Integer);
    { asks about unsaved changes; the last workbook gives way to a new one }
    procedure CloseDocument(i: Integer);
    { New and Open replace the workbook shown instead of adding a tab (the older checks of the self test) }
    property SingleDocument: Boolean read FSingle write FSingle;
    { what to answer to "Save changes first?" without asking; mrNone asks }
    property CloseAnswer: TModalResult read FCloseAnswer write FCloseAnswer;
    function PrintToPdf(const fn: string; const Ps: TSheetPageSetup; Selection: Boolean): Integer;
    { the sheet (or the selected cells) as JSON; the number of objects written }
    function ExportJsonTo(const fn: string; headings, onlySelection: Boolean): Integer;
    function JsonRange(onlySelection: Boolean; out r1, c1, r2, c2: Integer): Boolean;
    procedure KeepPage(const chosen: TSheetPageSetup);
    function PageNow: TSheetPageSetup;
    procedure RecentAdd(const fn: string);
    procedure RecentOpen(i: Integer);
    procedure InsertText(const s: string);
    function StatusLeft: string;
    procedure NameEnter(const s: string);
    procedure ApplyBorders(opt: Integer);
    procedure PasteSpecialWith(what: TPasteWhat; tr: Boolean);
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure Run(Cmd: TCmd);
    { size in characters for columns, points for rows; 0 hides; UsualSize takes the sheet's default again }
    procedure SetSizes(columns: Boolean; size: Double);
    { puts onto the selection what differs between the two styles; the rest of each cell's style stays }
    procedure ApplyChanged(const was, now: TCellStyle);
    procedure GridMove(Sender: TObject; const Src: TRect; toR, toC: Integer; copying: Boolean);
    procedure PaintSelection;
    { merge: merges the selection and centres it (unmerges instead when it has merged cells already); asks before contents
      would be lost, when ask }
    procedure MergeCells(merge, ask: Boolean);
    { '' when the picture of the file is now on the sheet, else why not }
    function FlashFillColumn: string;
  public
    { set by tests in place of the window }
    OnAskSpelling: TAskSpelling;
    { set by tests: a button's macro runs without windows }
    FQuietMacros: Boolean;
    FPendingEvents: array of TPendingEvent;
    FEventsQueued, FInEvent: Boolean;
    FLastSelect: TRect;
    FLastSelectSheet: Integer;
    FEventAnswer: Boolean;        { what the tests answer to the question about event macros }
  public
    procedure QueueEvent(kind: TMacroEvent; const area: TRect; sheetId: Integer = 0);
    procedure RunEvents(Data: PtrInt);
    procedure AskEvents;
    function HasHandler(const module, proc: string): Boolean;
    { runs one event macro; True when it asked for the action to be cancelled (the argument cancelArg) }
    function BookModule: string;
    function AutoModule(const proc: string): string;
    function FireEvent(const module, proc: string; kind: Integer; sh: TSheet; const area: TRange; cancelArg: Integer = -1): Boolean;
    function EventBeforeSave(asNew: Boolean): Boolean;
    function EventBeforeClose: Boolean;
    function CheckSpelling: string;
    { the selection made a data table; '' when made, else why not }
    function MakeDataTable(const rowCell, colCell: string): string;
    { scenarios: the selected cells as they are now, under a name ('' when added, else why not); put one's values in }
    function AddScenario(const title: string): string;
    function ShowScenario(i: Integer): string;
    procedure DeleteScenario(i: Integer);
    function AddSparklines(const data, at: string; kind: Integer; ends, negative: Boolean): string;
    function Consolidated(const refs: string; func: TConsFunc; byTop, byLeft: Boolean): string;
    function InsertPictureFile(const fn: string): string;
    function GoalSeek(const setCell, target, changeCell: string): string;
    { the address of the link on the cell of the cursor ('#...' a place in this workbook); '' none }
    function LinkAddress: string;
    procedure SetLink(address: string; const words: string);
    procedure RemoveLink;
    procedure FollowLink;
    function SubtotalBlock: TRange;
    function Subtotals(g: TRange; key, func: Integer; const cols: array of Integer): string;
    procedure RemoveDuplicatesIn(const g: TRange; const cols: array of Integer; header: Boolean);
    procedure SplitIn(const g: TRange; const seps: string; together: Boolean);
    procedure GridContext(Sender: TObject; Area: TGridArea; const AtScreen: TPoint);
    procedure SelectSheet(i: Integer);
    { a hidden sheet the user is going to is shown again }
    procedure ShowSheet(i: Integer);
    function WholeSelection: Integer;
    procedure CopyFromAbove(value: Boolean);
    function SheetKeys(Key: Word; Shift: TShiftState): Boolean;
    property SheetIndex: Integer read FCurrent;
    procedure HideSheet;
    procedure UnhideSheet;
    { the sheet nearest to i that is not hidden }
    function ShownNear(i: Integer): Integer;
    function WriteFile(const fn0: string): Boolean;
    procedure SayLeftOut(data: PtrInt);
    { what a .csv or .tsv of this workbook would not hold, in words; '' nothing }
    function TextFileDrops: string;
    function SaveSurvivesRecentMenu: Boolean;
    function RecentShown: Integer;
    { asked: File > Import Text File, which shows its window whatever the setting }
    procedure OpenUser(const fn: string; asked: Boolean = False);
    procedure DoImportText;
    procedure WidenImported;
    { how each text file that is open was written, to write it so again }
    function TextStyleFor(const fn: string; out style: TCsvStyle): Boolean;
    procedure KeepTextStyle(const fn: string; const style: TCsvStyle);
    procedure OpenArgument(data: PtrInt);
    procedure ClickTab(i: Integer);
    { what the sheet commands do once their questions are answered }
    procedure DeleteSheetAt(i: Integer; ask: Boolean = True);
    procedure RenameSheetTo(const newName: string);
    { the sheet shown, moved or copied: dest an open workbook or -1 a new one, before its sheet "at".
      Returns what could not come along, or why nothing was done; '' all is as it was }
    function MoveSheetTo(dest, at: Integer; copying: Boolean): string;
    { a zoom typed by hand, with or without %; what is not a number changes nothing }
    procedure SetZoomText(const s: string);
    procedure TestReplace(const find, repl: string; all, allSheets: Boolean);
    property FindDialog: TFindForm read FFindForm;
    procedure FormulaKey(k: Word; shift: TShiftState = []);
    function FormulaText: string;
    procedure SetFormulaText(const s: string);
    procedure AutoSave;                        { write the recovery copies now }
    { opens what programs that are gone left unsaved; answer mrNone asks }
    function Recover(answer: TModalResult = mrNone): Integer;
    function CurrentSheet: Integer;
    property Grid: TFlatGrid read FGrid;
    property ContextMenu: TFlatContextMenu read FContext;
    property Completer: TCompleter read FComplete;
    property ContextGroup: Integer read FCtxGroup;       { 0..5 the menus, 6 the functions while a formula is typed }
    procedure ShowMenuGroup(i: Integer);
    property Workbook: TWorkbook read FBook;
    property Calculator: TCalc read FCalc;
    property MacroError: string read FMacroError;
    property Modified: Boolean read FModified;
    property FileName: string read FFile;
  end;

implementation

uses Process, uTrace, uPictures, uFlash, StrUtils, uFill, uLimits, uOds, uXlsx, uNumFmt, uOfficeCrypt;

const
  FontSizes: array[0..15] of Integer = (8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72);



function CellAddress(r, c: Integer): string; forward;
procedure FreeSources(l: TList); forward;

const
  AppName_ = 'mkcalc';

constructor TMainForm.Create(AOwner: TComponent);
var
  i: Integer;
begin
  inherited CreateNew(AOwner);
  Scaled := False;
  InitScale;
  ApplyThemeColors(GetSetting('dark', '0') = '1');
  Caption := AppName_;
  Width := S_(1200);
  Height := S_(800);
  Position := poScreenCenter;
  KeyPreview := True;
  OnKeyDown := @FormKey;
  OnCloseQuery := @CloseQuery;
  Color := Theme.Bg;
  FModels := TList.Create;
  FSources := TList.Create;
  FDocs := TList.Create;
  FSteps := TList.Create;
  uEditOps.RefsMoved := @RefsMoved;
  FDocs.Add(TDocState.Create);
  FMenu := TFlatMenuBar.Create(Self);
  FMenu.Parent := Self;
  FMenu.Align := alTop;
  FMenu.Height := S_(28);
  FMenu.OnCommand := @MenuCommand;
  FMenu.OnSave := @SaveClicked;
  BuildBars;
  FBooks := TFlatTabs.Create(Self);
  FBooks.Parent := Self;
  FBooks.Align := alTop;
  FBooks.Height := S_(32);
  FBooks.Top := 10000;               { under the bars }
  FBooks.Visible := False;
  FBooks.OnSelect := @BookSelected;
  FBooks.OnClose := @BookClosed;
  FBooks.OnMoved := @BookMoved;
  FStatus := TFlatStatus.Create(Self);
  FStatus.Parent := Self;
  FStatus.Align := alBottom;
  FStatus.Height := S_(26);
  FTabs := TFlatTabs.Create(Self);
  FTabs.Parent := Self;
  FTabs.Align := alBottom;
  FTabs.Height := S_(34);
  FTabs.OnSelect := @TabSelected;
  FTabs.OnMoved := @SheetMoved;
  FTabs.OnClose := @TabClosed;
  FTabs.OnContext := @TabContext;
  FTabs.OnRename := @TabRename;
  FTabs.ShowAdd := True;
  FTabs.OnAdd := @TabAdd;
  FStatus.Top := 10000;
  FTabs.Top := 9000;
  FGrid := TFlatGrid.Create(Self);
  FGrid.Parent := Self;
  FGrid.Align := alClient;
  FGrid.ScrollBarWidth := 16;             { scrolling is much of the work in a sheet }
  FGrid.OnSelect := @GridSelect;
  FGrid.OnMouseUp := @GridMouseUp;
  FGrid.OnClear := @GridClear;
  FGrid.OnEditState := @EditState;
  FGrid.OnSizeBegin := @SizeBegin;
  FGrid.OnContext := @GridContext;
  FGrid.OnMove := @GridMove;
  FGrid.OnPicked := @GridPicked;
  FContext := TFlatContextMenu.Create(Self);
  FContext.OnCommand := @MenuCommand;
  FGrid.FillHandle := True;
  FGrid.Zoom := StrToIntDef(GetSetting('zoom', '100'), 100);
  FGrid.OnZoom := @GridZoom;
  FGrid.OnFill := @GridFill;
  FGrid.OnCellButton := @GridCellButton;
  FGrid.OnObjectDblClick := @EditChart;
  FGrid.OnObjectDelete := @DeleteChart;
  FGrid.OnQueryPoint := @GridQueryPoint;
  FGrid.OnPoint := @GridPoint;
  FGrid.OnEditorKey := @EditorKey;
  FGrid.OnEditChange := @FormulaChanged;
  FFx.OnChange := @FormulaChanged;
  FComplete := TCompleter.Create(Self);
  FComplete.OnAccept := @CompleteAccepted;
  FPtLen := -1;
  FFxSheet := -1;
  FMenu.OnMenuOpen := @MenuOpened;
  FPalette := TFlatPalette.Create(Self);
  FPalette.Parent := Self;
  FPalette.Visible := False;
  FPalette.OnPick := @PalettePicked;
  FPrintSetup := DefaultSheetPageSetup;
  FBorderItems := TStringList.Create;
  FBorderItems.Add('Bottom Border');
  FBorderItems.Add('Top Border');
  FBorderItems.Add('Left Border');
  FBorderItems.Add('Right Border');
  FBorderItems.Add('No Border');
  FBorderItems.Add('All Borders');
  FBorderItems.Add('Outside Borders');
  FBorderItems.Add('Thick Outside Borders');
  FBorderItems.Add('Top and Bottom Borders');
  FBorderItems.Add('Double Bottom Border');
  FBorderList := TFlatList.Create(Self);
  FBorderList.Parent := Self;
  FBorderList.Visible := False;
  FBorderList.OnPick := @BorderPicked;
  FAutoItems := TStringList.Create;
  FAutoList := TFlatList.Create(Self);
  FAutoList.Parent := Self;
  FAutoList.Visible := False;
  FAutoList.OnPick := @AutoPicked;
  FFuncs := TStringList.Create;
  FFuncs.CommaText := 'SUM,AVERAGE,COUNT,MIN,MAX,IF,ROUND,CONCATENATE,VLOOKUP,TODAY';
  FMenuGroup := 1;
  FCtxGroup := -1;
  ShowGroup(1);
  BuildMenus;
  FHelperCmds := TStringList.Create;
  FHelperKeys := TStringList.Create;
  LoadHelpers;
  NewDocument;
  { recovery copies; the setting autosave is the seconds between them, 0 none }
  FSpill := GetSetting('spill', '1') = '1';
  FMenu.SetChecked(Ord(cmSpill), FSpill);
  for i := 0 to FModels.Count - 1 do TSheetModel(FModels[i]).Spill := FSpill;
  i := StrToIntDef(GetSetting('autosave', '60'), 60);
  if i > 0 then
  begin
    try
      FRecovery := TRecovery.Create(QueryDir + PathDelim + 'recovery');
    except
      FRecovery := nil;                  { a settings folder that cannot be written: without }
    end;
    FAutoTimer := TTimer.Create(Self);
    FAutoTimer.Interval := i * 1000;
    FAutoTimer.OnTimer := @AutoTick;
  end;
  if (ParamCount >= 1) and FileExists(ParamStr(1)) then
    case LowerCase(ExtractFileExt(ParamStr(1))) of
      '.ods', '.xlsx', '.xlsm': OpenUser(ParamStr(1));
    else
      Application.QueueAsyncCall(@OpenArgument, 0);
    end;
  if (ParamCount = 0) or (Copy(ParamStr(1), 1, 2) <> '--') then Application.QueueAsyncCall(@OfferRecovery, 0);
  ActiveControl := FGrid;
end;

destructor TMainForm.Destroy;
var
  i: Integer;
begin
  FHelperCmds.Free;
  FHelperKeys.Free;
  FreeAndNil(FAutoTimer);
  FreeAndNil(FRecovery);              { a normal end: nothing left to recover }
  ParkDocument;                       { before the model goes: that resets the grid's cursor }
  FGrid.Model := nil;
  for i := 0 to FDocs.Count - 1 do
    with TDocState(FDocs[i]) do
    begin
      while (Models <> nil) and (Models.Count > 0) do begin TObject(Models[0]).Free; Models.Delete(0); end;
      Models.Free;
      FreeSources(Sources);
      Undo.Free;
      Calc.Free;
      Book.Free;
      Free;
    end;
  FDocs.Free;
  uEditOps.RefsMoved := nil;
  for i := 0 to FSteps.Count - 1 do TObject(FSteps[i]).Free;
  FSteps.Free;
  FSpeller.Free;
  FPending.Free;
  FFuncs.Free;
  inherited Destroy;
end;

{ ---------------------------------------------------------------- the window }

function TMainForm.AddButton(host: TWinControl; const Cap, Tip: string; Cmd: TCmd; x, w: Integer; Style: TFontStyles): TFlatTool;
begin
  Result := TFlatTool.Create(Self);
  Result.Parent := host;
  Result.SetBounds(x, S_(3), w, S_(26));
  Result.Text := Cap;
  Result.Hint := Tip;
  Result.ShowHint := True;
  Result.FontStyle := Style;
  Result.Tag := Ord(Cmd);
  Result.ControlStyle := Result.ControlStyle + [csNoFocus];       { a click does not take the focus from the cell or the formula }
  Result.OnClick := @ButtonClick;
end;

procedure TMainForm.BuildBars;
var
  lbl: TLabel;
  k: Integer;
begin
  FBar := TPanel.Create(Self);
  FBar.Parent := Self;
  FBar.Align := alTop;
  FBar.Height := S_(32);
  FBar.BevelOuter := bvNone;
  FBar.Color := Theme.Panel;
  AddButton(FBar, 'Paint', 'Format painter: select what looks right, click here, then select what should look like it', cmPainter, S_(1042), S_(52));
  AddButton(FBar, 'Merge', 'Merge and centre the selected cells, or unmerge', cmMerge, S_(886), S_(60));
  AddButton(FBar, '.0+', 'One decimal place more', cmDecMore, S_(952), S_(40));
  AddButton(FBar, '.0-', 'One decimal place fewer', cmDecLess, S_(996), S_(40));
  FFontBox := TFlatCombo.Create(Self);
  FFontBox.Parent := FBar;
  FFontBox.SetBounds(S_(8), S_(2), S_(166), S_(28));
  FFontBox.OnSelect := @FontPicked;
  FSizeBox := TFlatCombo.Create(Self);
  FSizeBox.Parent := FBar;
  FSizeBox.SetBounds(S_(178), S_(2), S_(66), S_(28));
  for k := 0 to High(FontSizes) do FSizeBox.Items.Add(IntToStr(FontSizes[k]));
  FSizeBox.Editable := True;
  FSizeBox.OnSelect := @SizePicked;
  FillFontList;
  FBtnB := AddButton(FBar, 'B', 'Bold (Ctrl+B)', cmBold, S_(252), S_(32), [fsBold]);
  FBtnI := AddButton(FBar, 'I', 'Italic (Ctrl+I)', cmItalic, S_(288), S_(32), [fsItalic]);
  FBtnU := AddButton(FBar, 'U', 'Underline (Ctrl+U)', cmUnderline, S_(324), S_(32), [fsUnderline]);
  FBtnFont := AddButton(FBar, 'A', 'Text colour', cmFontColor, S_(364), S_(32));
  FBtnFont.Bar := $CC0000;
  FBtnFill := AddButton(FBar, 'Fill', 'Background colour', cmFillColor, S_(400), S_(44));
  FBtnFill.Bar := $FFE680;
  AddButton(FBar, '', 'Align left', cmAlignLeft, S_(456), S_(32)).Glyph := tgLeft;
  AddButton(FBar, '', 'Centre', cmAlignCenter, S_(492), S_(32)).Glyph := tgCenter;
  AddButton(FBar, '', 'Align right', cmAlignRight, S_(528), S_(32)).Glyph := tgRight;
  AddButton(FBar, '', 'Wrap text', cmWrap, S_(564), S_(32)).Glyph := tgWrap;
  AddButton(FBar, '', 'Borders: a list of the ways to draw or remove them', cmBorderMenu, S_(602), S_(52)).Glyph := tgBorder;
  AddButton(FBar, '%', 'Percent', cmFmtPercent, S_(662), S_(32));
  AddButton(FBar, '0.00', 'Number with two decimals', cmFmtNumber, S_(698), S_(50));
  AddButton(FBar, '1,000', 'Thousands separator', cmFmtThousands, S_(752), S_(52));
  AddButton(FBar, 'General', 'General number format', cmFmtGeneral, S_(808), S_(70));
  FCtx := TPanel.Create(Self);
  FCtx.Parent := Self;
  FCtx.Align := alTop;
  FCtx.Height := S_(32);
  FCtx.BevelOuter := bvNone;
  FCtx.Color := Theme.Bg;
  FCtx.Top := FMenu.Height;
  FBar.Top := FMenu.Height + FCtx.Height;
  FFormulaBar := TPanel.Create(Self);
  FFormulaBar.Parent := Self;
  FFormulaBar.Align := alTop;
  FFormulaBar.Height := S_(34);
  FFormulaBar.BevelOuter := bvNone;
  FFormulaBar.Color := Theme.Bg;
  FFormulaBar.Top := FMenu.Height + FCtx.Height + FBar.Height;
  FName := TEdit.Create(Self);
  FName.Parent := FFormulaBar;
  FName.AutoSize := False;
  FName.SetBounds(S_(8), S_(5), S_(90), S_(24));
  FName.Font.Name := Theme.SansName;
  FName.Font.Height := -S_(12);
  FName.OnKeyDown := @NameKeyDown;
  lbl := TLabel.Create(Self);
  lbl.Parent := FFormulaBar;
  lbl.SetBounds(S_(108), S_(8), S_(20), S_(20));
  lbl.Caption := 'fx';
  lbl.Cursor := crHandPoint;
  lbl.Hint := 'Insert a function (Shift+F3)';
  lbl.ShowHint := True;
  lbl.OnClick := @FxLabelClick;
  lbl.Font.Name := Theme.SansName;
  lbl.Font.Color := Theme.Muted;
  FFx := TEdit.Create(Self);
  FFx.Parent := FFormulaBar;
  FFx.Anchors := [akLeft, akTop, akRight];
  FFx.AutoSize := False;
  FFx.SetBounds(S_(132), S_(5), Width - S_(132) - S_(12), S_(24));
  FFx.Font.Name := Theme.SansName;
  FFx.Font.Height := -S_(13);
  FFx.OnKeyDown := @FxKeyDown;
  FFx.OnEnter := @FxEnterExit;
  FFx.OnExit := @FxEnterExit;
end;

procedure TMainForm.BuildMenus;

  procedure Item(const Cap: string; Cmd: TCmd; Key: Word = 0; Shift: TShiftState = []);
  begin
    FMenu.AddItem(Cap, Ord(Cmd), Key, Shift);
  end;

begin
  FMenu.AddMenu('File', 'F');
  Item('New', cmNew, VK_N, [ssCtrl]);
  Item('New Window', cmNewWindow, VK_N, [ssCtrl, ssShift]);
  Item('Open...', cmOpen, VK_O, [ssCtrl]);
  Item('Open in New Window...', cmOpenWindow, VK_O, [ssCtrl, ssShift]);
  FMenu.AddSubMenu('Open Recent', Ord(cmRecentMenu));      { filled as the File menu opens }
  FMenu.EndSubMenu;
  Item('Import Text File...', cmImportText);
  Item('Save', cmSave, VK_S, [ssCtrl]);
  Item('Save As...', cmSaveAs, VK_S, [ssCtrl, ssShift]);
  Item('Export JSON...', cmExportJson);
  Item('Password...', cmPassword);
  FMenu.AddSep;
  FMenu.AddSubMenu('Print');
  Item('Print Preview...', cmPreview);
  Item('Print...', cmPrint, VK_P, [ssCtrl]);
  Item('Set Print Area', cmPrintArea);
  Item('Clear Print Area', cmPrintAreaClear);
  Item('Repeat Selected Rows on Each Page', cmRepeatRows);
  Item('Repeat Selected Columns on Each Page', cmRepeatCols);
  Item('Stop Repeating', cmRepeatClear);
  FMenu.EndSubMenu;
  FMenu.AddSep;
  Item('Close', cmClose, VK_W, [ssCtrl]);
  Item('Next Workbook', cmNextBook, VK_TAB, [ssCtrl]);
  Item('Quit', cmQuit, VK_Q, [ssCtrl]);
  FMenu.AddMenu('Edit', 'E');
  Item('Undo', cmUndo, VK_Z, [ssCtrl]);
  Item('Redo', cmRedo, VK_Y, [ssCtrl]);
  FMenu.AddSep;
  Item('Go To...', cmGoTo, VK_G, [ssCtrl]);
  Item('Find...', cmFind, VK_F, [ssCtrl]);
  Item('Find Next', cmFindNext, VK_F3, []);
  Item('Find Previous', cmFindPrev, VK_F3, [ssShift]);
  Item('Replace...', cmReplace, VK_H, [ssCtrl]);
  FMenu.AddSep;
  Item('Cut', cmCut, VK_X, [ssCtrl]);
  Item('Copy', cmCopy, VK_C, [ssCtrl]);
  Item('Paste', cmPaste, VK_V, [ssCtrl]);
  Item('Paste Special...', cmPasteSpecial, VK_V, [ssCtrl, ssShift]);
  Item('Clear', cmClear, VK_DELETE);
  Item('Clear Formats', cmClearFormats);
  FMenu.AddSep;
  Item('Select All', cmSelectAll, VK_A, [ssCtrl]);
  FMenu.AddSep;
  Item('Fill Down', cmFillDown, VK_D, [ssCtrl]);
  Item('Fill Right', cmFillRight, VK_R, [ssCtrl]);
  Item('Fill Series', cmFillSeries);
  FMenu.AddMenu('Insert', 'I');
  FMenu.AddSubMenu('Cells');
    Item('Row Above', cmInsertRow);
    Item('Column Left', cmInsertCol);
    Item('Cells, Shifting Down', cmInsertDown);
    Item('Cells, Shifting Right', cmInsertRight);
    Item('Copied Cells', cmInsertCopied);
  FMenu.EndSubMenu;
  Item('Sheet', cmInsertSheet);
  FMenu.AddSep;
  Item('Chart...', cmChart);
  Item('Pivot Table...', cmPivot);
  Item('Table', cmTable, VK_T, [ssCtrl]);
  Item('Picture...', cmPicture);
  FMenu.AddSubMenu('Sparklines');
    Item('Sparklines...', cmSparklines);
    Item('Remove Sparklines', cmRemoveSparklines);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Controls');
    Item('Slicer...', cmSlicer);
    Item('Form Control...', cmControls);
  FMenu.EndSubMenu;
  Item('Page Break', cmPageBreak);
  Item('Remove Page Break', cmNoPageBreak);
  FMenu.AddSep;
  Item('AutoSum', cmAutoSum, VK_OEM_PLUS, [ssAlt]);
  Item('Date', cmInsertDate, VK_OEM_1, [ssCtrl]);
  Item('Time', cmInsertTime, VK_OEM_1, [ssCtrl, ssShift]);
  FMenu.AddSep;
  Item('Function...', cmFunction2, VK_F3, [ssShift]);
  Item('Link...', cmLink, VK_K, [ssCtrl]);
  Item('Note...', cmNote, VK_F2, [ssShift]);
  Item('Names...', cmNames, VK_F3, [ssCtrl]);
  FMenu.AddMenu('Delete', 'D');
  Item('Rows', cmDeleteRow);
  Item('Columns', cmDeleteCol);
  Item('Cells, Shifting Up', cmDeleteUp);
  Item('Cells, Shifting Left', cmDeleteLeft);
  Item('Sheet', cmDeleteSheet);
  FMenu.AddMenu('Format', 'o');
  FMenu.AddSubMenu('Text');
  Item('Bold', cmBold, VK_B, [ssCtrl]);
  Item('Italic', cmItalic, VK_I, [ssCtrl]);
  Item('Underline', cmUnderline, VK_U, [ssCtrl]);
  Item('Strikethrough', cmStrike, VK_5, [ssCtrl]);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Number Format');
  Item('General', cmFmtGeneral);
  Item('Number 0.00', cmFmtNumber);
  Item('Thousands 1,234.00', cmFmtThousands);
  Item('Percent', cmFmtPercent);
  Item('Currency', cmFmtMoney);
  Item('Date', cmFmtDate);
  Item('Time', cmFmtTime);
  FMenu.AddSep;
  Item('More Decimal Places', cmDecMore);
  Item('Fewer Decimal Places', cmDecLess);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Alignment');
  Item('Align Left', cmAlignLeft);
  Item('Centre', cmAlignCenter);
  Item('Align Right', cmAlignRight);
  FMenu.AddSep;
  Item('Wrap Text', cmWrap);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Merge Cells');
  Item('Merge and Centre', cmMerge);
  Item('Unmerge Cells', cmUnmerge);
  FMenu.EndSubMenu;
  FMenu.AddSep;
  Item('Cells...', cmFormatCells, VK_1, [ssCtrl]);
  Item('Copy Format (Painter)', cmPainter);
  Item('Conditional Formatting...', cmCondFormat);
  FMenu.AddSep;
  FMenu.AddSubMenu('Rows');
  Item('Row Height...', cmRowHeight);
  Item('Fit Row Height', cmFitRows);
    FMenu.AddSep;
    Item('Hide Rows', cmHideRows);
    Item('Unhide', cmUnhide);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Columns');
  Item('Column Width...', cmColWidth);
  Item('Fit Column Width', cmFitCols);
    FMenu.AddSep;
    Item('Hide Columns', cmHideCols);
    Item('Unhide', cmUnhide);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Sheet');
  Item('Rename Sheet...', cmRenameSheet);
  Item('Move or Copy Sheet...', cmMoveSheet);
  Item('Hide Sheet', cmHideSheet);
  Item('Unhide Sheet...', cmUnhideSheet);
  FMenu.EndSubMenu;
  FMenu.AddMenu('View', 'V');
  Item('Zoom In', cmZoomIn, VK_OEM_PLUS, [ssCtrl]);
  Item('Zoom Out', cmZoomOut, VK_OEM_MINUS, [ssCtrl]);
  Item('50%', cmZoom50);
  Item('75%', cmZoom75);
  Item('100%', cmZoom100, VK_0, [ssCtrl]);
  Item('125%', cmZoom125);
  Item('150%', cmZoom150);
  Item('200%', cmZoom200);
  Item('Custom Zoom...', cmZoomCustom);
  FMenu.AddSep;
  Item('Freeze Rows and Columns Above and Left', cmFreeze);
  Item('Unfreeze', cmUnfreeze);
  Item('Split Panes, or Remove the Split', cmSplit);
  FMenu.AddSep;
  Item('Show Formulas', cmShowFormulas, VK_OEM_3, [ssCtrl]);
  Item('Gridlines', cmGridlines);
  FMenu.AddCheck('Spill Array Results', Ord(cmSpill));
  Item('Dark Mode', cmDark);
  FMenu.AddMenu('Data', 'a');
  FMenu.AddSubMenu('Sort');
    Item('Sort...', cmSort);
    Item('Sort A to Z', cmSortAsc);
    Item('Sort Z to A', cmSortDesc);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Filter');
    Item('AutoFilter', cmAutoFilter, VK_L, [ssCtrl, ssShift]);
    Item('Filter...', cmFilter);
    Item('Show All Rows', cmShowAllRows);
  FMenu.EndSubMenu;
  Item('Validation...', cmValidation);
  FMenu.AddSubMenu('Data Tools');
    Item('Text to Columns...', cmTextColumns);
    Item('Flash Fill', cmFlashFill, VK_E, [ssCtrl]);
    Item('Remove Duplicates...', cmRemoveDups);
    Item('Spelling...', cmSpelling, VK_F7);
  FMenu.EndSubMenu;
  FMenu.AddSep;
  FMenu.AddSubMenu('What-If');
    Item('Goal Seek...', cmGoalSeek);
    Item('Scenarios...', cmScenarios);
    Item('Data Table...', cmDataTable);
  FMenu.EndSubMenu;
  Item('Consolidate...', cmConsolidate);
  FMenu.AddSubMenu('Group and Outline');
    Item('Group', cmGroup, VK_RIGHT, [ssAlt, ssShift]);
    Item('Ungroup', cmUngroup, VK_LEFT, [ssAlt, ssShift]);
    Item('Hide Detail', cmHideDetail);
    Item('Show Detail', cmShowDetail);
    Item('Subtotals...', cmSubtotals);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Trace');
    Item('Trace Precedents', cmTracePrec, VK_OEM_4, [ssCtrl]);
    Item('Trace Dependents', cmTraceDeps, VK_OEM_6, [ssCtrl]);
    Item('Remove Arrows', cmTraceClear);
  FMenu.EndSubMenu;
  FMenu.AddSep;
  Item('Table Settings...', cmTableSettings);
  FMenu.AddSubMenu('Pivot Table');
    Item('Pivot Table...', cmPivot);
    Item('Refresh Pivot Table', cmPivotRefresh);
    Item('Remove Pivot Table', cmPivotRemove);
  FMenu.EndSubMenu;
  FMenu.AddSubMenu('Database');
    Item('Database Query...', cmQuery);
    Item('Edit Query...', cmQueryEdit);
    Item('Refresh Query', cmQueryRefresh);
    Item('Refresh All Queries', cmQueryRefreshAll);
    Item('Remove Query', cmQueryRemove);
    Item('Database Connections...', cmDbConnections);
  FMenu.EndSubMenu;
  Item('Update Links', cmUpdateLinks);
  FMenu.AddSep;
  Item('Protect Sheet...', cmProtect);
  Item('Unprotect Sheet...', cmUnprotect);
  FMenu.AddMenu('Helpers', 'P');
  Item('Run Macro...', cmRunMacro, VK_F8, [ssAlt]);
  FMenu.AddSep;
  Item('Run Again', cmHelperAgain);
  Item('Input Cells...', cmHelperInput);
  Item('Helper Programs...', cmHelpers);
  FMenu.AddMenu('Help', 'H');
  Item('About mkcalc', cmAbout);
end;

procedure TMainForm.FormKey(Sender: TObject; var Key: Word; Shift: TShiftState);
var
  cmd: Integer;
begin
  if (Key = VK_ESCAPE) and FlatPopupOpen then begin CloseFlatPopups; Key := 0; Exit; end;
  if (Key = VK_ESCAPE) and FPainting then
  begin
    FPainting := False;
    FStatus.RightText := '';
    Key := 0;
    Exit;
  end;
  if FContext.Visible and FContext.HandleKey(Key) then begin Key := 0; Exit; end;
  if (ActiveControl = FGrid) and not FGrid.Editing and SheetKeys(Key, Shift) then begin Key := 0; Exit; end;
  { the menu key, or Shift+F10: the right-click menu of the cell }
  if (ActiveControl = FGrid) and ((Key = VK_APPS) or ((Key = VK_F10) and (ssShift in Shift))) then
  begin
    Key := 0;
    Run(cmContextKey);
    Exit;
  end;
  if FMenu.HandleKey(Key, Shift) then begin Key := 0; Exit; end;
  { in the formula bar, in the name box and in the cell editor the keys are the field's }
  if ((ActiveControl is TCustomEdit) or FGrid.Editing) and ((not (ssCtrl in Shift)) or (Key in [VK_C, VK_X, VK_V, VK_Z, VK_Y, VK_A])) then Exit;
  if (ActiveControl = FGrid) and (Key = VK_DELETE) then Exit;
  if FMenu.FindShortcut(Key, Shift, cmd) then
  begin
    Key := 0;
    MenuCommand(cmd);
  end;
end;

{ 1 when whole rows are selected, 2 when whole columns, else 0 }
function TMainForm.WholeSelection: Integer;
var
  sel: TRect;
  all: Boolean;
begin
  sel := FGrid.Selection;
  Result := 0;
  all := (sel.Left = 0) and (sel.Right >= Model.ColCount - 1);
  if (sel.Top = 0) and (sel.Bottom >= Model.RowCount - 1) then
  begin
    if not all then Result := 2;
  end
  else if all then Result := 1;
end;

{ Ctrl+' opens the cell with what the one above holds, Ctrl+Shift+' with the value it shows }
procedure TMainForm.CopyFromAbove(value: Boolean);
var
  r, c: Integer;
begin
  r := FGrid.Row;
  c := FGrid.Col;
  if r <= 0 then Exit;
  if value then FGrid.BeginEdit(Model.CellText(r - 1, c), True)
  else FGrid.BeginEdit(Model.EditText(r - 1, c), True);
end;

{ Ctrl+PgUp and Ctrl+PgDn go to the sheet before and after; Ctrl+Space takes whole columns, Shift+Space whole rows }
function TMainForm.SheetKeys(Key: Word; Shift: TShiftState): Boolean;
var
  i, d: Integer;
  sel: TRect;
begin
  Result := True;
  if (Shift = [ssCtrl]) and ((Key = VK_PRIOR) or (Key = VK_NEXT)) then
  begin
    if Key = VK_PRIOR then d := -1 else d := 1;
    i := FCurrent + d;
    while (i >= 0) and (i < FBook.Count) and (FBook[i].Layout.Visibility <> svShown) do Inc(i, d);
    if (i >= 0) and (i < FBook.Count) then ShowSheet(i);
  end
  else if (Key = VK_SPACE) and (Shift = [ssCtrl]) then
  begin
    sel := FGrid.Selection;
    FGrid.SelectCols(sel.Left, sel.Right);
  end
  else if (Key = VK_SPACE) and (Shift = [ssShift]) then
  begin
    sel := FGrid.Selection;
    FGrid.SelectRows(sel.Top, sel.Bottom);
  end
  else if (Shift = [ssCtrl, ssShift]) and (Key = VK_1) then ApplyNumberFormat('#,##0.00')
  else if (Shift = [ssCtrl, ssShift]) and (Key = VK_4) then ApplyNumberFormat('$#,##0.00')
  else if (Shift = [ssCtrl, ssShift]) and (Key = VK_5) then ApplyNumberFormat('0%')
  { (here, before the grid takes the arrows) }
  else if (Shift = [ssAlt, ssShift]) and (Key = VK_RIGHT) then Run(cmGroup)
  else if (Shift = [ssAlt, ssShift]) and (Key = VK_LEFT) then Run(cmUngroup)
  else if (Shift = []) and (Key = VK_F12) then Run(cmSaveAs)
  else if (Shift = [ssShift]) and (Key = VK_F11) then Run(cmInsertSheet)
  else if (Shift = [ssCtrl]) and (Key = VK_9) then Run(cmHideRows)
  else if (Shift = [ssCtrl, ssShift]) and (Key = VK_9) then Run(cmUnhide)
  { as in Excel: whole rows or columns selected are inserted or deleted; Ctrl+Shift+Plus asks about a block }
  else if ((Shift = [ssCtrl, ssShift]) and ((Key = VK_OEM_PLUS) or (Key = VK_ADD))) or
          ((Shift = [ssCtrl]) and (Key in [VK_ADD, VK_OEM_PLUS]) and (WholeSelection <> 0)) then
  begin
    case WholeSelection of
      1: Run(cmInsertRow);
      2: Run(cmInsertCol);
    else
      if Shift = [ssCtrl, ssShift] then Run(cmInsertAsk) else Result := False;
    end;
  end
  else if (Shift = [ssCtrl]) and ((Key = VK_OEM_MINUS) or (Key = VK_SUBTRACT)) and (WholeSelection <> 0) then
  begin
    if WholeSelection = 1 then Run(cmDeleteRow) else Run(cmDeleteCol);
  end
  else if (Shift = [ssCtrl]) and (Key = VK_OEM_7) then CopyFromAbove(False)
  else if (Shift = [ssCtrl, ssShift]) and (Key = VK_OEM_7) then CopyFromAbove(True)
  else
    Result := False;
end;

procedure TMainForm.ButtonClick(Sender: TObject);
var
  code: Integer;
begin
  code := (Sender as TControl).Tag;
  if code >= 1000 then InsertFunction(code - 1000)
  else if TCmd(code) = cmBorderMenu then
    FBorderList.Popup(Self, (Sender as TControl).ClientToScreen(Point(0, (Sender as TControl).Height)), S_(240), FBorderItems, -1)
  else if TCmd(code) in [cmFontColor, cmFillColor] then ShowPalette(TCmd(code), Sender as TControl)
  else Run(TCmd(code));
end;

{ ---------------------------------------------------------------- the strip that follows the menu and the mode }

type
  TCtxItem = record
    Cap, Tip: string;
    Cmd: TCmd;
    W: Integer;
  end;

const
  GroupNames: array[0..7] of string = ('File', 'Edit', 'Insert', 'Delete', 'Format', 'View', 'Functions', 'Data');

function Ctx(const cap, tip: string; cmd: TCmd; w: Integer): TCtxItem;
begin
  Result.Cap := cap; Result.Tip := tip; Result.Cmd := cmd; Result.W := w;
end;

procedure TMainForm.ShowGroup(g: Integer);
var
  items: array of TCtxItem;
  i, x: Integer;
  b: TFlatTool;
  lbl: TLabel;

  procedure Add(const it: TCtxItem);
  begin
    SetLength(items, Length(items) + 1);
    items[High(items)] := it;
  end;

begin
  if g = FCtxGroup then Exit;
  FCtxGroup := g;
  while FCtx.ControlCount > 0 do FCtx.Controls[0].Free;
  SetLength(items, 0);
  case g of
    0:
      begin
        Add(Ctx('New', 'New (Ctrl+N)', cmNew, 56));
        Add(Ctx('Open', 'Open (Ctrl+O)', cmOpen, 64));
        Add(Ctx('Print', 'Print or save as PDF (Ctrl+P)', cmPrint, 60));
        Add(Ctx('Save', 'Save (Ctrl+S)', cmSave, 62));
        Add(Ctx('Save As', 'Save as (Ctrl+Shift+S)', cmSaveAs, 78));
      end;
    1:
      begin
        Add(Ctx('Undo', 'Undo (Ctrl+Z)', cmUndo, 58));
        Add(Ctx('Redo', 'Redo (Ctrl+Y)', cmRedo, 58));
        Add(Ctx('Find', 'Find (Ctrl+F)', cmFind, 52));
        Add(Ctx('Replace', 'Find and replace (Ctrl+H)', cmReplace, 66));
        Add(Ctx('Cut', 'Cut (Ctrl+X)', cmCut, 52));
        Add(Ctx('Copy', 'Copy (Ctrl+C)', cmCopy, 60));
        Add(Ctx('Paste', 'Paste (Ctrl+V)', cmPaste, 62));
        Add(Ctx('Paste Special', 'Paste values, formulas or looks only, or transposed (Ctrl+Shift+V)', cmPasteSpecial, 106));
        Add(Ctx('Clear', 'Clear the cells (Delete)', cmClear, 58));
        Add(Ctx('Select All', 'Select all (Ctrl+A)', cmSelectAll, 90));
        Add(Ctx('Fill Down', 'Copy the top row over the selection (Ctrl+D)', cmFillDown, 70));
        Add(Ctx('Fill Right', 'Copy the first column over the selection (Ctrl+R)', cmFillRight, 76));
        Add(Ctx('Series', 'Continue numbers, months, days and numbered text over the selection', cmFillSeries, 56));
      end;
    2:
      begin
        Add(Ctx('Row', 'Insert rows above the selection', cmInsertRow, 56));
        Add(Ctx('Column', 'Insert columns left of the selection', cmInsertCol, 74));
        Add(Ctx('Sheet', 'Insert a sheet', cmInsertSheet, 62));
        Add(Ctx('Chart', 'A chart of the selected cells', cmChart, 62));
        Add(Ctx('Date', 'Enter today''s date (Ctrl+;)', cmInsertDate, 50));
        Add(Ctx('Time', 'Enter the time (Ctrl+Shift+;)', cmInsertTime, 50));
        Add(Ctx('AutoSum', 'Add up the numbers above or to the left (Alt+=)', cmAutoSum, 76));
      end;
    3:
      begin
        Add(Ctx('Rows', 'Delete the rows of the selection', cmDeleteRow, 62));
        Add(Ctx('Columns', 'Delete the columns of the selection', cmDeleteCol, 80));
        Add(Ctx('Sheet', 'Delete this sheet', cmDeleteSheet, 62));
      end;
    4:
      begin
        Add(Ctx('General', 'General', cmFmtGeneral, 74));
        Add(Ctx('Number', '0.00', cmFmtNumber, 70));
        Add(Ctx('Thousands', '#,##0.00', cmFmtThousands, 90));
        Add(Ctx('Percent', '0.0%', cmFmtPercent, 74));
        Add(Ctx('Currency', '#,##0.00', cmFmtMoney, 80));
        Add(Ctx('Date', 'yyyy-mm-dd', cmFmtDate, 56));
        Add(Ctx('Time', 'hh:mm:ss', cmFmtTime, 56));
        Add(Ctx('Rename Sheet', 'Rename this sheet', cmRenameSheet, 110));
      end;
    5:
      begin
        Add(Ctx('Zoom In', 'Larger (Ctrl+plus, or Ctrl and the wheel)', cmZoomIn, 74));
        Add(Ctx('Zoom Out', 'Smaller (Ctrl+minus)', cmZoomOut, 82));
        Add(Ctx('100%', 'Normal size (Ctrl+0)', cmZoom100, 56));
        Add(Ctx('Freeze', 'Freeze the rows above and the columns left of the cell', cmFreeze, 70));
        Add(Ctx('Unfreeze', 'Unfreeze', cmUnfreeze, 78));
        Add(Ctx('Dark', 'Dark colours (from the next start)', cmDark, 56));
      end;
    7:
      begin
        Add(Ctx('Sort', 'Sort by several columns', cmSort, 52));
        Add(Ctx('A to Z', 'Sort by the column of the cell, smallest first', cmSortAsc, 62));
        Add(Ctx('Z to A', 'Sort by the column of the cell, largest first', cmSortDesc, 62));
        Add(Ctx('Filter', 'Show only the rows that meet a condition', cmFilter, 56));
        Add(Ctx('Show All', 'Show all the rows again', cmShowAllRows, 66));
        Add(Ctx('Hide Rows', 'Hide the selected rows', cmHideRows, 80));
        Add(Ctx('Hide Columns', 'Hide the selected columns', cmHideCols, 100));
        Add(Ctx('Unhide', 'Show the hidden rows and columns in and around the selection', cmUnhide, 66));
      end;
  end;
  x := S_(8);
  lbl := TLabel.Create(FCtx);
  lbl.Parent := FCtx;
  lbl.Font.Name := Theme.SansName;
  lbl.Font.Color := Theme.Muted;
  lbl.Font.Height := -S_(11);
  lbl.Caption := UpperCase(GroupNames[g]);
  lbl.SetBounds(x, S_(9), S_(90), S_(16));
  Inc(x, S_(96));
  if g = 6 then
  begin
    for i := 0 to FFuncs.Count - 1 do
    begin
      b := AddButton(FCtx, FFuncs[i], 'Put ' + FFuncs[i] + '( into the formula', cmFunction, x, S_(22 + 11 * Length(FFuncs[i])));
      b.Tag := 1000 + i;
      Inc(x, b.Width + S_(4));
    end;
  end
  else
    for i := 0 to High(items) do
    begin
      b := AddButton(FCtx, items[i].Cap, items[i].Tip, items[i].Cmd, x, S_(items[i].W));
      Inc(x, b.Width + S_(4));
    end;
  FCtx.Invalidate;
end;

procedure TMainForm.ShowMenuGroup(i: Integer);
begin
  MenuOpened(Self, i);
end;

const RecentKept = 8;

{ the list of recent files: newest first, kept in the settings, shown in the File menu as it opens }
procedure TMainForm.RecentAdd(const fn: string);
var
  l: TStringList;
  i: Integer;
begin
  l := TStringList.Create;
  try
    l.Delimiter := '|';
    l.StrictDelimiter := True;
    l.DelimitedText := GetSetting('recent', '');
    i := l.IndexOf(fn);
    if i >= 0 then l.Delete(i);
    l.Insert(0, fn);
    while l.Count > RecentKept do l.Delete(l.Count - 1);
    PutSetting('recent', l.DelimitedText);
  finally
    l.Free;
  end;
end;

procedure TMainForm.RecentMenu;
var
  l: TStringList;
  i: Integer;
begin
  l := TStringList.Create;
  try
    l.Delimiter := '|';
    l.StrictDelimiter := True;
    l.DelimitedText := GetSetting('recent', '');
    FMenu.ClearSubMenu(Ord(cmRecentMenu));
    if l.Count = 0 then FMenu.AddItem('(no recent files yet)', Ord(cmRecent1));
    for i := 0 to Min(l.Count, RecentKept) - 1 do
      FMenu.AddItem(IntToStr(i + 1) + '  ' + ExtractFileName(l[i]), Ord(cmRecent1) + i);
    FMenu.EndSubMenu;
  finally
    l.Free;
  end;
end;

function TMainForm.RecentShown: Integer;
begin
  RecentMenu;
  Result := FMenu.SubMenuCount(Ord(cmRecentMenu));
end;

{ the File menu is rebuilt as it opens; Save and its Ctrl+S must still be there after }
function TMainForm.SaveSurvivesRecentMenu: Boolean;
var
  cmd: Integer;
begin
  RecentMenu;
  RecentMenu;
  Result := FMenu.FindShortcut(VK_S, [ssCtrl], cmd) and (cmd = Ord(cmSave));
end;

procedure TMainForm.RecentOpen(i: Integer);
var
  l: TStringList;
begin
  l := TStringList.Create;
  try
    l.Delimiter := '|';
    l.StrictDelimiter := True;
    l.DelimitedText := GetSetting('recent', '');
    if (i < 0) or (i >= l.Count) then Exit;
    if FSingle and not (EventBeforeClose and Confirm) then Exit;
    if not FileExists(l[i]) then
    begin
      MessageDlg('Open Recent', l[i] + ' is not there any more.', mtInformation, [mbOK], 0);
      l.Delete(i);
      PutSetting('recent', l.DelimitedText);
      Exit;
    end;
    OpenUser(l[i]);
  finally
    l.Free;
  end;
end;

procedure TMainForm.MenuOpened(Sender: TObject; Index: Integer);
begin
  if Index = 0 then RecentMenu;
  if Index <= 5 then FMenuGroup := Index       { Helpers and Help have no strip of its own: the last one stays }
  else if Index = 6 then FMenuGroup := 7;
  UpdateMode;
end;

procedure TMainForm.UpdateMode;
begin
  if FGrid.Editing or (ActiveControl = FFx) then ShowGroup(6) else ShowGroup(FMenuGroup);
end;

procedure TMainForm.EditState(Sender: TObject);
begin
  UpdateMode;
end;

{ without the braces that show an array formula }
function Unbraced(const s: string): string;
begin
  if (Length(s) > 3) and (Copy(s, 1, 2) = '{=') and (s[Length(s)] = '}') then Result := Copy(s, 2, Length(s) - 2)
  else Result := s;
end;

{ Ctrl+Shift+Enter: what is typed becomes an array formula, filling the selection (or the block it was typed into) }
procedure TMainForm.EnterArray(const typed: string);
var
  raw, fmt, expr: string;
  r, c: Integer;
  sel: TRect;
  a: TArrayPlace;
  f: TFormula;
  pos: Integer;
begin
  raw := EntryToRaw(TypedEntry(Unbraced(typed)), True, True, fmt);
  if (Copy(raw, 1, 1) <> '=') or not CompileFormula('=ARRAYFORMULA(' + Copy(raw, 2, MaxInt) + ')', f, pos) then
  begin
    FStatus.RightText := 'Ctrl+Shift+Enter needs a formula';
    Exit;
  end;
  f.Free;
  expr := Copy(raw, 2, MaxInt);
  r := FGrid.Row;
  c := FGrid.Col;
  sel := FGrid.Selection;
  if ArrayOf(ActiveSheet.Find(r + 1, c + 1), a) and ((a.Rows > 1) or (a.Cols > 1)) and ArrayWhole(ActiveSheet, r + 1, c + 1, a) then
    sel := Rect(c - a.Col, r - a.Row, c - a.Col + a.Cols - 1, r - a.Row + a.Rows - 1);
  if Int64(sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) > 100000 then
  begin
    FStatus.RightText := 'That is too many cells for one array formula';
    Exit;
  end;
  if FGrid.Editing then FGrid.CancelEdit;
  FGrid.SelectCell(sel.Top, sel.Left);
  FGrid.SelectCell(sel.Bottom, sel.Right, True);
  RememberSel('Array formula');
  PutArray(ActiveSheet, sel.Top + 1, sel.Left + 1, sel.Bottom - sel.Top + 1, sel.Right - sel.Left + 1, expr);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  FGrid.SetFocus;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.ArrayPartRefused(Sender: TObject);
begin
  FStatus.RightText := 'That cell is part of an array formula - Ctrl+Shift+Enter changes the whole of it';
  UpdateBar;
end;

procedure TMainForm.FxEnterExit(Sender: TObject);
begin
  if (FFxSheet >= 0) and not FFx.Focused and not FInEnd then
  begin
    FInEnd := True;
    try
      EndForeign(True);
    finally
      FInEnd := False;
    end;
  end;
  if FFx.Focused and (Unbraced(FFx.Text) <> FFx.Text) then
  begin
    FSettingFx := True;
    FFx.Text := Unbraced(FFx.Text);
    FSettingFx := False;
  end;
  if not FFx.Focused then begin FPtLen := -1; FGrid.EndPoint; if not FGrid.Editing then FGrid.SetHighlights([]); end;
  UpdateMode;
end;

procedure TMainForm.InsertFunction(i: Integer);
begin
  InsertText(FFuncs[i] + '(');
end;

{ text into the formula being typed, or a new formula in the cell }
procedure TMainForm.InsertText(const s: string);
var
  ed: TCustomEdit;
begin
  if FGrid.Editing then ed := FGrid.Editor
  else if ActiveControl = FFx then ed := FFx
  else
  begin
    { not editing: start with the function in the cell }
    FGrid.BeginEdit('', True);
    if not FGrid.Editing then Exit;
    ed := FGrid.Editor;
  end;
  if ed.Text = '' then ed.Text := '=';
  ed.SelStart := Length(ed.Text);
  ed.SelText := s;
  if not ed.Focused then ed.SetFocus;
end;

{ ---------------------------------------------------------------- colours and borders }

procedure TMainForm.ShowPalette(Cmd: TCmd; Anchor: TControl);
begin
  FPaletteFor := Cmd;
  if Cmd = cmTabColor then FPalette.Popup(Self, Mouse.CursorPos, 'No colour')
  else if Cmd = cmFontColor then FPalette.Popup(Self, Anchor.ClientToScreen(Point(0, Anchor.Height)), 'Automatic')
  else FPalette.Popup(Self, Anchor.ClientToScreen(Point(0, Anchor.Height)), 'No fill');
end;

procedure TMainForm.PalettePicked(Sender: TObject);
var
  c: Integer;
  d: TColorDialog;
begin
  case FPalette.Kind of
    pkNone: c := -1;
    pkColor, pkTheme: c := FPalette.Color and $FFFFFF;
    pkMore:
      begin
        d := TColorDialog.Create(Self);
        try
          if not d.Execute then Exit;
          c := ColorToRGB(d.Color);
          c := ((c and $FF) shl 16) or (c and $FF00) or ((c shr 16) and $FF);
        finally
          d.Free;
        end;
      end;
  else
    Exit;
  end;
  ApplyColor(FPaletteFor, c);
end;

procedure TMainForm.ApplyColor(Cmd: TCmd; rgb: Integer);
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st: TCellStyle;
begin
  if Cmd = cmTabColor then
  begin
    NotProtected;
    FUndo.RememberAll('Tab Colour', ActiveSheet);
    ActiveSheet.Layout.TabColor := rgb;
    ActiveSheet.Layout.TabColorXml := '';
    FTabs.SetColor(FCurrent, rgb);
    Touch;
    Exit;
  end;
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then Exit;
  RememberSel('Colour');
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        if Cmd = cmFontColor then st.FontColor := rgb else st.BackColor := rgb;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  if Cmd = cmFontColor then begin if rgb >= 0 then FBtnFont.Bar := rgb else FBtnFont.Bar := $333333; end
  else begin if rgb >= 0 then FBtnFill.Bar := rgb else FBtnFill.Bar := $FFFFFF; end;
  Model.Changed;
  Touch;
  FGrid.SetFocus;
end;

{ the choices of the border list; 0 bottom, 1 top, 2 left, 3 right, 4 none, 5 all, 6 outside, 7 thick outside, 8 top and bottom, 9 double bottom }
procedure TMainForm.BorderPicked(Sender: TObject);
begin
  if FBorderList.Picked >= 0 then ApplyBorders(FBorderList.Picked);
  FGrid.SetFocus;
end;

procedure TMainForm.ApplyBorders(opt: Integer);
var
  sel: TRect;
  areas: TAreaList;
  r, c, k: Integer;
  st: TCellStyle;

  procedure Edge(i: Integer; kind: TBorderKind);
  begin
    st.Borders[i].Kind := kind;
    st.Borders[i].Color := -1;
  end;

begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then Exit;
  RememberSel('Borders');
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        case opt of
          0: if r = sel.Bottom then Edge(3, bkThin);
          1: if r = sel.Top then Edge(2, bkThin);
          2: if c = sel.Left then Edge(0, bkThin);
          3: if c = sel.Right then Edge(1, bkThin);
          4: for k := 0 to 3 do st.Borders[k].Kind := bkNone;
          5: for k := 0 to 3 do Edge(k, bkThin);
          6, 7:
            begin
              if c = sel.Left then Edge(0, TBorderKind(IfThen(opt = 7, Ord(bkThick), Ord(bkThin))));
              if c = sel.Right then Edge(1, TBorderKind(IfThen(opt = 7, Ord(bkThick), Ord(bkThin))));
              if r = sel.Top then Edge(2, TBorderKind(IfThen(opt = 7, Ord(bkThick), Ord(bkThin))));
              if r = sel.Bottom then Edge(3, TBorderKind(IfThen(opt = 7, Ord(bkThick), Ord(bkThin))));
            end;
          8:
            begin
              if r = sel.Top then Edge(2, bkThin);
              if r = sel.Bottom then Edge(3, bkThin);
            end;
          9: if r = sel.Bottom then Edge(3, bkDouble);
        end;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  Model.Changed;
  Touch;
end;

procedure TMainForm.ToggleWrap;
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st: TCellStyle;
  want: Boolean;
begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then Exit;
  RememberSel('Wrap');
  want := not ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1).Wrap;
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        st.Wrap := want;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  Model.Changed;
  Touch;
end;

procedure TMainForm.MenuCommand(Cmd: Integer);
begin
  if FHelperBusy then Exit;
  if Cmd >= HelperCmdBase then
  begin
    RunHelperAction((Cmd - HelperCmdBase) div 100, (Cmd - HelperCmdBase) mod 100);
    Exit;
  end;
  Run(TCmd(Cmd));
end;

{ ---------------------------------------------------------------- the document }

function TMainForm.Model: TSheetModel;
begin
  if (FCurrent >= 0) and (FCurrent < FModels.Count) then Result := TSheetModel(FModels[FCurrent]) else Result := nil;
end;

function TMainForm.ActiveSheet: TSheet;
begin
  Result := FBook[FCurrent];
end;

{ ---------------------------------------------------------------- several workbooks }

function TMainForm.DocCount: Integer;
begin
  Result := FDocs.Count;
end;

procedure TMainForm.ParkDocument;
var
  d: TDocState;
begin
  d := TDocState(FDocs[FDoc]);
  d.Book := FBook;
  d.Calc := FCalc;
  d.Undo := FUndo;
  d.Models := FModels;
  d.Sources := FSources;
  d.FileName := FFile;
  d.LeftOut := FLeftOut;
  d.Modified := FModified;
  d.Current := FCurrent;
  d.Row := FGrid.Row;
  d.Col := FGrid.Col;
  d.View := FGrid.View;
end;

procedure TMainForm.FetchDocument(i: Integer);
var
  d: TDocState;
begin
  FDoc := i;
  d := TDocState(FDocs[i]);
  FBook := d.Book;
  FCalc := d.Calc;
  FUndo := d.Undo;
  FModels := d.Models;
  FSources := d.Sources;
  FFile := d.FileName;
  FLeftOut := d.LeftOut;
  FModified := d.Modified;
  FCurrent := d.Current;
end;

{ the window after FetchDocument }
procedure TMainForm.ShowDocument;
var
  d: TDocState;
  sheet: Integer;
begin
  d := TDocState(FDocs[FDoc]);
  FBook.Activate;
  RefreshLinks;
  FHasChartClip := False;
  sheet := FCurrent;
  FillTabs;
  FCurrent := -1;
  SelectSheet(ShownNear(sheet));
  FGrid.SelectCell(d.Row, d.Col);
  FGrid.View := d.View;
  UpdateTitle;
  UpdateBar;
  UpdateStatus;
end;

{ ---- formulas that read another workbook ---- }

destructor TSourceBook.Destroy;
begin
  Calc.Free;
  Book.Free;
  inherited Destroy;
end;

procedure FreeSources(l: TList);
var
  i: Integer;
begin
  if l = nil then Exit;
  for i := 0 to l.Count - 1 do TObject(l[i]).Free;
  l.Free;
end;

function TMainForm.OpenDocOf(const fn: string): Integer;
var
  i: Integer;
  have: string;
begin
  for i := 0 to FDocs.Count - 1 do
  begin
    if i = FDoc then have := FFile else have := TDocState(FDocs[i]).FileName;
    if (have <> '') and (ExpandFileName(have) = ExpandFileName(fn)) then Exit(i);
  end;
  Result := -1;
end;

{ where the file a link names is: at its own path, else beside the workbook that reads it; '' nowhere }
function TMainForm.LinkFile(e: TExternalSheet): string;
begin
  if (e.Path <> '') and FileExists(e.Path) then Exit(e.Path);
  if (FFile <> '') and FileExists(ExtractFilePath(ExpandFileName(FFile)) + e.Book) then
    Exit(ExtractFilePath(ExpandFileName(FFile)) + e.Book);
  Result := '';
end;

{ a closed file read for its values: nothing of it is run or shown.  The workbook shown is the active one again after }
function TMainForm.ReadSource(const fn: string): Boolean;
var
  s: TSourceBook;
  note: string;
begin
  Result := False;
  DropSources(fn);
  try
    try
      s := TSourceBook.Create;
      s.Path := ExpandFileName(fn);
      try
        s.Book := ReadBook(fn, note);
        s.Calc := TCalc.CreateBook(s.Book);
        s.Calc.Recalc;
      except
        s.Free;
        raise;
      end;
      FSources.Add(s);
      Result := True;
    except
      on E: Exception do FStatus.RightText := ExtractFileName(fn) + ' could not be read: ' + E.Message;
    end;
  finally
    FBook.Activate;
  end;
end;

{ what was read of a file is out of date once it is opened, saved or closed }
procedure TMainForm.DropSources(const fn: string);
var
  i: Integer;
  l: TList;

  procedure Drop(list: TList);
  var
    k: Integer;
  begin
    if list = nil then Exit;
    for k := list.Count - 1 downto 0 do
      if TSourceBook(list[k]).Path = ExpandFileName(fn) then
      begin
        TObject(list[k]).Free;
        list.Delete(k);
      end;
  end;

begin
  if fn = '' then Exit;
  l := FSources;
  Drop(l);
  for i := 0 to FDocs.Count - 1 do
    if i <> FDoc then Drop(TDocState(FDocs[i]).Sources);
end;

{ a formula just typed that names a file which is not open: the file is read for it }
procedure TMainForm.ReadTyped;
var
  cell: TCell;
  i: Integer;
  fn: string;
  done: TStringList;
begin
  if FBook.ExternalCount = 0 then Exit;
  cell := ActiveSheet.Find(Model.EditedR + 1, Model.EditedC + 1);
  if (cell = nil) or (cell.Formula = nil) then Exit;
  done := TStringList.Create;
  try
    for i := 0 to FBook.ExternalCount - 1 do
    begin
      if Pos('[' + LowerCase(FBook.Externals[i].Book) + ']', LowerCase(cell.Raw)) = 0 then Continue;
      fn := LinkFile(FBook.Externals[i]);
      if (fn = '') or (OpenDocOf(fn) >= 0) or (done.IndexOf(fn) >= 0) then Continue;
      done.Add(fn);
      ReadSource(fn);
    end;
  finally
    done.Free;
  end;
end;

{ Data > Update Links: every file that is read and is not open is read again }
procedure TMainForm.UpdateLinks;
var
  i: Integer;
  fn, missing: string;
  done: TStringList;
  count: Integer;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  done := TStringList.Create;
  count := 0;
  missing := '';
  try
    for i := 0 to FBook.ExternalCount - 1 do
    begin
      if not ReadsFile(FBook, FBook.Externals[i].Book) then Continue;
      fn := LinkFile(FBook.Externals[i]);
      if fn = '' then
      begin
        if Pos(FBook.Externals[i].Book, missing) = 0 then
        begin
          if missing <> '' then missing := missing + ', ';
          missing := missing + FBook.Externals[i].Book;
        end;
        Continue;
      end;
      if done.IndexOf(fn) >= 0 then Continue;
      done.Add(fn);
      if (OpenDocOf(fn) >= 0) or ReadSource(fn) then Inc(count);
    end;
    { Touch brings the values in and marks the workbook when they differ }
    RefreshLinks;
    UpdateTitle;
    if missing <> '' then FStatus.RightText := 'Not found: ' + missing
    else if done.Count = 0 then FStatus.RightText := 'This workbook reads no other files'
    else if count = 1 then FStatus.RightText := 'Read 1 linked file'
    else if count > 1 then FStatus.RightText := 'Read ' + IntToStr(count) + ' linked files';
  finally
    done.Free;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.RefreshDoc(i, depth: Integer);
var
  j: Integer;
  book, source: TWorkbook;
  fn: string;
  calc: TCalc;
  moved: Boolean;
  read: TList;
  src: TSourceBook;
begin
  if i = FDoc then begin book := FBook; calc := FCalc; end
  else begin book := TDocState(FDocs[i]).Book; calc := TDocState(FDocs[i]).Calc; end;
  if (book = nil) or (book.ExternalCount = 0) then Exit;
  moved := False;
  for j := 0 to FDocs.Count - 1 do
  begin
    if j = i then Continue;
    if j = FDoc then begin source := FBook; fn := FFile; end
    else begin source := TDocState(FDocs[j]).Book; fn := TDocState(FDocs[j]).FileName; end;
    if (source = nil) or (fn = '') or not ReadsFile(book, fn) then Continue;
    { a source that reads yet another file is brought up to date first }
    if depth < 4 then RefreshDoc(j, depth + 1);
    book.Activate;
    if RefreshExternals(book, source, fn) then moved := True;
  end;
  { then what was read from files that are not open }
  if i = FDoc then read := FSources else read := TDocState(FDocs[i]).Sources;
  if read <> nil then
    for j := 0 to read.Count - 1 do
    begin
      { no "with" here: its Book would hide the workbook being refreshed, as case does not tell them apart }
      src := TSourceBook(read[j]);
      if OpenDocOf(src.Path) >= 0 then Continue;
      book.Activate;
      if RefreshExternals(book, src.Book, src.Path) then moved := True;
    end;
  if not moved then Exit;
  book.Activate;
  calc.Recalc;
  if i = FDoc then
  begin
    FModified := True;
    if Model <> nil then Model.Changed;
  end
  else TDocState(FDocs[i]).Modified := True;
end;

procedure TMainForm.RefreshLinks;
var
  i: Integer;
begin
  if FLinking or (FBook = nil) then Exit;
  FLinking := True;
  try
    for i := 0 to FDocs.Count - 1 do RefreshDoc(i, 0);
  finally
    FBook.Activate;
    FLinking := False;
  end;
end;

{ cells of a sheet shown here moved: the open workbooks that read them follow, as Excel does }
procedure TMainForm.RefsMoved(sh: TSheet; m: TRefMapper);
var
  i: Integer;
begin
  if (FFile = '') or (FBook.IndexOf(sh) < 0) then Exit;
  for i := 0 to FDocs.Count - 1 do
    if i <> FDoc then FollowIn(i, FBook.Names[FBook.IndexOf(sh)], m, '');
  FBook.Activate;
end;

procedure TMainForm.SheetWasRenamed(const oldName, newName: string);
var
  i: Integer;
begin
  if (FFile = '') or SameText(oldName, newName) then Exit;
  for i := 0 to FDocs.Count - 1 do
    if i <> FDoc then FollowIn(i, oldName, nil, newName);
  FBook.Activate;
end;

procedure CollectFormulaList(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then TList(data).Add(cell);
end;

procedure TMainForm.FollowIn(i: Integer; sheetName: string; m: TRefMapper; const newName: string);
var
  d: TDocState;
  k, s, n: Integer;
  e: TExternalSheet;
  list: TList;
  was: array of TFollowed;
  cell: TCell;
begin
  d := TDocState(FDocs[i]);
  for k := 0 to d.Book.ExternalCount - 1 do
  begin
    e := d.Book.Externals[k];
    if not SameText(e.Book, ExtractFileName(FFile)) or not SameText(e.Sheet, sheetName) then Continue;
    if (e.Path <> '') and not SameText(e.Path, ExpandFileName(FFile)) and FileExists(e.Path) then Continue;
    d.Book.Activate;
    was := nil;
    list := TList.Create;
    try
      for s := 0 to d.Book.Count - 1 do
      begin
        list.Clear;
        d.Book[s].EachCell(@CollectFormulaList, list);
        for n := 0 to list.Count - 1 do
        begin
          cell := TCell(list[n]);
          SetLength(was, Length(was) + 1);
          with was[High(was)] do
          begin
            Doc := d;
            SheetId := d.Book[s].SheetId;
            R := cell.Row;
            C := cell.Col;
            Before := cell.Raw;
          end;
        end;
      end;
    finally
      list.Free;
    end;
    if m <> nil then FollowExternal(d.Book, e.Id, m) else d.Book.RenameExternal(e, newName);
    for n := 0 to High(was) do
    begin
      cell := d.Book.ById(was[n].SheetId).Find(was[n].R, was[n].C);
      if (cell = nil) or (cell.Raw = was[n].Before) then Continue;
      was[n].After := cell.Raw;
      if FPending = nil then FPending := TFollowStep.Create;
      SetLength(FPending.Items, Length(FPending.Items) + 1);
      FPending.Items[High(FPending.Items)] := was[n];
      d.Modified := True;
    end;
    d.Calc.Recalc;
    Exit;
  end;
end;

{ ties what was followed to the step that Undo will take back }
procedure TMainForm.KeepFollowed;
begin
  if (FPending = nil) or (FUndo = nil) then Exit;
  FPending.Id := FSteps.Count + 1;
  FSteps.Add(FPending);
  FUndo.LinkTop(FPending.Id);
  FPending := nil;
end;

procedure TMainForm.Unfollow(id: Integer; redo: Boolean);
var
  n: Integer;
  step: TFollowStep;
  sh: TSheet;
  cell: TCell;
  have, want: string;
begin
  if (id < 1) or (id > FSteps.Count) then Exit;
  step := TFollowStep(FSteps[id - 1]);
  for n := 0 to High(step.Items) do
    with step.Items[n] do
    begin
      if FDocs.IndexOf(Doc) < 0 then Continue;            { that workbook is closed }
      if redo then begin have := Before; want := After; end
      else begin have := After; want := Before; end;
      Doc.Book.Activate;
      sh := Doc.Book.ById(SheetId);
      if sh = nil then Continue;
      cell := sh.Find(R, C);
      { only what has not been edited since }
      if (cell = nil) or ((cell.Raw <> have) and (redo or (Pos('#REF!', cell.Raw) = 0))) then Continue;
      sh.Put(R, C, want).Fmt := cell.Fmt;
      Doc.Calc.Recalc;
      Doc.Modified := True;
    end;
  FBook.Activate;
end;

{ a word for a formula that reads a workbook of which nothing is known }
function TMainForm.ClosedSourceNote: string;
var
  i: Integer;
  e: TExternalSheet;
  fn: string;
begin
  Result := '';
  for i := 0 to FBook.ExternalCount - 1 do
  begin
    e := FBook.Externals[i];
    if (e.Data <> nil) or not ReadsFile(FBook, e.Book) then Continue;
    fn := LinkFile(e);
    if fn = '' then Exit(e.Book + ' was not found: its values show once it is opened');
    { a file that has been read, or is open, and gave nothing has no such sheet }
    if (OpenDocOf(fn) >= 0) or (SourceOf(fn) <> nil) then Exit(e.Book + ' has no sheet called ' + e.Sheet);
    Exit('Data > Update Links reads ' + e.Book);
  end;
end;

{ what has been read of a closed file for the workbook shown }
function TMainForm.SourceOf(const fn: string): TObject;
var
  i: Integer;
begin
  for i := 0 to FSources.Count - 1 do
    if TSourceBook(FSources[i]).Path = ExpandFileName(fn) then Exit(TObject(FSources[i]));
  Result := nil;
end;

function TMainForm.Pointing: Boolean;
var
  ed: TCustomEdit;
begin
  if FFxSheet >= 0 then Exit(True);
  ed := PointEditor;
  Result := (ed <> nil) and CanPoint(ed.Text, ed.SelStart + 1);
end;

{ what is half done belongs to the workbook it was begun in }
procedure TMainForm.SelectDocument(i: Integer);
begin
  if (i < 0) or (i >= FDocs.Count) or (i = FDoc) or FHelperBusy then
  begin
    UpdateBooks;
    Exit;
  end;
  CloseFlatPopups;
  FPalette.Visible := False;
  if Pointing and ((FFxBook <> nil) or (FFile <> '')) then
  begin
    { a formula is being typed and may take an address: the other workbook is looked at, the typing goes on in the
      formula bar.  Only a file that has been saved can be named }
    if (Pointer(FFxBook) <> FDocs[i]) and (TDocState(FDocs[i]).FileName = '') then
    begin
      FStatus.RightText := 'Save that workbook first to link to it';
      UpdateBooks;
      FFx.SetFocus;
      Exit;
    end;
    FInEnd := True;                   { the formula bar losing the focus for a moment does not end it }
    try
      if FFxSheet < 0 then
      begin
        FFxSheet := FCurrent;
        FFxR := FGrid.Row;
        FFxC := FGrid.Col;
        if FGrid.Editing then
        begin
          FFx.Text := FGrid.Editor.Text;
          FGrid.CancelEdit;
        end;
      end;
      if FFxBook = nil then FFxBook := TDocState(FDocs[FDoc]);
      FPtLen := -1;
      FGrid.EndPoint;
      FGrid.SetHighlights([]);
      ParkDocument;
      FGrid.Model := nil;
      FetchDocument(i);
      ShowDocument;
      if Pointer(FFxBook) = FDocs[FDoc] then FFxBook := nil;
      FSettingFx := True;
      FFx.SetFocus;
      FFx.SelStart := Length(FFx.Text);
      FSettingFx := False;
      UpdateHighlights(FFx);
    finally
      FInEnd := False;
    end;
    Exit;
  end;
  if FFxSheet >= 0 then EndForeign(True);
  if FGrid.Editing then FGrid.CommitEdit;
  ParkDocument;                       { before the model goes: that resets the grid's cursor }
  FGrid.Model := nil;
  FetchDocument(i);
  ShowDocument;
  if Visible then FGrid.SetFocus;
end;

function TMainForm.DocCaption(i: Integer): string;
var
  j, n: Integer;
  fn: string;
begin
  if i = FDoc then fn := FFile else fn := TDocState(FDocs[i]).FileName;
  if fn <> '' then Exit(ExtractFileName(fn));
  n := 1;
  for j := 0 to i - 1 do
  begin
    if j = FDoc then begin if FFile = '' then Inc(n); end
    else if TDocState(FDocs[j]).FileName = '' then Inc(n);
  end;
  if n = 1 then Result := 'Untitled' else Result := 'Untitled ' + IntToStr(n);
end;

procedure TMainForm.UpdateBooks;
var
  i: Integer;
  dirty: Boolean;
begin
  if FBooks = nil then Exit;
  while FBooks.Count > FDocs.Count do FBooks.Delete(FBooks.Count - 1);
  for i := 0 to FDocs.Count - 1 do
  begin
    if i = FDoc then dirty := FModified else dirty := TDocState(FDocs[i]).Modified;
    if i >= FBooks.Count then FBooks.Add(DocCaption(i), dirty) else FBooks.SetTab(i, DocCaption(i), dirty);
  end;
  FBooks.Index := FDoc;
  FBooks.Visible := FDocs.Count > 1;
end;

{ a new, empty place for a workbook, which becomes the one shown; SetDocument fills it }
procedure TMainForm.AddDocumentSlot;
var
  d: TDocState;
begin
  if FFxSheet >= 0 then EndForeign(True);
  if FGrid.Editing then FGrid.CommitEdit;
  CloseFlatPopups;
  ParkDocument;                       { before the model goes: that resets the grid's cursor }
  FGrid.Model := nil;
  d := TDocState.Create;
  d.Models := TList.Create;
  d.Sources := TList.Create;
  FDocs.Add(d);
  FetchDocument(FDocs.Count - 1);
end;

{ a new workbook that nothing was done in: what is opened takes its place }
function TMainForm.Untouched: Boolean;
begin
  Result := (FFile = '') and not FModified;
end;

procedure TMainForm.CloseDocument(i: Integer);
var
  d: TDocState;
  n, k: Integer;
  d_name: string;
begin
  if (i < 0) or (i >= FDocs.Count) or FHelperBusy then Exit;
  if FFxSheet >= 0 then EndForeign(False);
  if FGrid.Editing then FGrid.CancelEdit;
  SelectDocument(i);
  if not EventBeforeClose then Exit;
  if not Confirm then Exit;
  if FClipDoc = TObject(FDocs[i]) then FClipSheet := nil;      { what was copied goes with its workbook }
  if FDocs.Count = 1 then
  begin
    NewDocument;
    Exit;
  end;
  FFxSheet := -1;
  ParkDocument;                       { before the model goes: that resets the grid's cursor }
  FGrid.Model := nil;
  d := TDocState(FDocs[FDoc]);
  while d.Models.Count > 0 do begin TObject(d.Models[0]).Free; d.Models.Delete(0); end;
  d.Models.Free;
  FreeSources(d.Sources);
  d.Undo.Free;
  d.Calc.Free;
  if FChartBook = d.Book then FChartBook := nil;
  d.Book.Free;
  d_name := d.FileName;
  DropRecovery(d);
  d.Free;
  { steps must not reach into a workbook that is gone, or another made at the same address }
  for n := 0 to FSteps.Count - 1 do
    with TFollowStep(FSteps[n]) do
      for k := 0 to High(Items) do
        if Pointer(Items[k].Doc) = FDocs[FDoc] then Items[k].SheetId := -1;
  FDocs.Delete(FDoc);
  FetchDocument(Min(FDoc, FDocs.Count - 1));
  DropSources(d_name);
  ShowDocument;
end;

procedure TMainForm.BookSelected(Sender: TObject; Index: Integer);
begin
  SelectDocument(Index);
end;

procedure TMainForm.BookClosed(Sender: TObject; Index: Integer);
begin
  CloseDocument(Index);
end;

procedure TMainForm.BookMoved(Sender: TObject; From, To_: Integer);
begin
  FDocs.Move(From, To_);
  if FDoc = From then FDoc := To_
  else if (From < FDoc) and (To_ >= FDoc) then Dec(FDoc)
  else if (From > FDoc) and (To_ <= FDoc) then Inc(FDoc);
end;

function HoldsForExcel(book: TWorkbook): Boolean; forward;

procedure TMainForm.DropRecovery(d: TDocState);
begin
  if d.RecoveryNo > 0 then FRecovery.Discard(d.RecoveryNo);
end;

procedure TMainForm.AutoSave;
var
  i: Integer;
  d: TDocState;
  book: TWorkbook;
  fn, ext, path: string;
  dirty: Boolean;
  ok: Boolean;
begin
  if (FRecovery = nil) or FHelperBusy or (FFxSheet >= 0) then Exit;
  dirty := FEdits <> FKept;
  ok := True;
  for i := 0 to FDocs.Count - 1 do
  begin
    d := TDocState(FDocs[i]);
    if i = FDoc then begin d.Book := FBook; d.FileName := FFile; d.Modified := FModified; end;
    if not d.Modified then
    begin
      DropRecovery(d);
      d.RecoveryNo := 0;
    end
    else if dirty or (d.RecoveryNo = 0) then
    begin
      book := d.Book;
      fn := d.FileName;
      ext := LowerCase(ExtractFileExt(fn));
      { the kind of file that keeps the most of it }
      { (only an Excel file can be protected, so a protected workbook's copy is one) }
      if (book.Macros <> '') then ext := '.xlsm'
      else if (ext = '.xlsx') or (ext = '.xlsm') or (book.FilePassword <> '') or HoldsForExcel(book) then ext := '.xlsx'
      else ext := '.ods';
      try
        if d.RecoveryNo = 0 then begin Inc(FRecoveryNos); d.RecoveryNo := FRecoveryNos; end;
        path := FRecovery.CopyPath(d.RecoveryNo, ext);
        book.Activate;
        if ext = '.ods' then SaveOds(book, path) else SaveXlsx(book, path);
        FRecovery.Note(d.RecoveryNo, fn);
      except
        on E: Exception do
        begin
          ok := False;
          FStatus.RightText := 'No recovery copy could be written: ' + E.Message;
        end;
      end;
    end;
  end;
  if FBook <> nil then FBook.Activate;
  if ok then FKept := FEdits;
end;

procedure TMainForm.AutoTick(Sender: TObject);
begin
  { not under a window that is asking something }
  if Application.ModalLevel = 0 then AutoSave;
end;

function TMainForm.Recover(answer: TModalResult): Integer;
var
  list: array[0..49] of TRecoveryCopy;
  n, i: Integer;
  names, note, shown: string;
  book: TWorkbook;
  age: TDateTime;
begin
  Result := 0;
  if FRecovery = nil then Exit;
  n := FRecovery.Left(list);
  if n = 0 then Exit;
  if answer = mrNone then
  begin
    names := '';
    for i := 0 to n - 1 do
    begin
      if list[i].Name = '' then shown := 'A workbook never saved' else shown := list[i].Name;
      shown := shown + ', as it was ' + FormatDateTime('d mmm hh:nn', list[i].Saved);
      if (list[i].Name <> '') and FileAge(list[i].Name, age) and (age > list[i].Saved) then
        shown := shown + ' (the file has been saved since)';
      names := names + LineEnding + shown;
    end;
    answer := MessageDlg(AppName_, 'mkcalc did not close normally. There is unsaved work:' + LineEnding + names + LineEnding + LineEnding +
      'Yes opens it (nothing is saved until you save), No throws it away, Cancel asks again next time.',
      mtConfirmation, [mbYes, mbNo, mbCancel], 0);
  end;
  if answer = mrNo then
  begin
    for i := 0 to n - 1 do FRecovery.Remove(list[i]);
    FRecovery.Left(list);              { nothing left of them: their locks go }
  end;
  if answer <> mrYes then Exit;
  if FGrid.Editing then FGrid.CommitEdit;
  for i := 0 to n - 1 do
  begin
    try
      book := ReadBook(list[i].Data, note);
    except
      on E: Exception do
      begin
        FStatus.RightText := 'A recovery copy could not be read and is kept: ' + E.Message;
        continue;
      end;
    end;
    if not FSingle and not Untouched then
    begin
      FBook.Activate;
      AddDocumentSlot;
    end;
    book.Activate;
    SetDocument(book, list[i].Name);
    FModified := True;
    Inc(FEdits);
    RefreshLinks;
    UpdateTitle;
    Inc(Result);
    AutoSave;                            { our own copy first, then theirs goes }
    if TDocState(FDocs[FDoc]).RecoveryNo > 0 then FRecovery.Remove(list[i]);
  end;
  FRecovery.Left(list);
  if Result > 0 then FStatus.RightText := 'Recovered - not saved yet';
end;

procedure TMainForm.OfferRecovery(Data: PtrInt);
begin
  Recover;
end;

procedure TMainForm.NewDocument;
var
  book: TWorkbook;
begin
  book := TWorkbook.Create;
  book.Add('Sheet1');
  SetDocument(book, '');
end;

procedure TMainForm.FillSheets;
var
  cur: Integer;
  i: Integer;
  m: TSheetModel;
begin
  FGrid.Model := nil;
  for i := 0 to FModels.Count - 1 do TObject(FModels[i]).Free;
  FModels.Clear;
  for i := 0 to FBook.Count - 1 do
  begin
    { this program's cells are a little bigger than the engine's, unless the file says what size they are }
    if Abs(FBook[i].Layout.DefaultRowHeight - 12.8) < 0.01 then FBook[i].Layout.DefaultRowHeight := 15;
    if Abs(FBook[i].Layout.DefaultColWidth - 48) < 0.01 then FBook[i].Layout.DefaultColWidth := 56;
    m := TSheetModel.Create(FBook[i], FCalc);
    m.ShowFormulas := FShowFormulas;
    m.Spill := FSpill;
    m.OnEdited := @SheetEdited;
    m.OnFigureEntered := @FigureEntered;
    m.OnBeforeEdit := @BeforeCellEdit;
    m.OnRefused := @Refuse;
    m.OnFolded := @Folded;
    m.OnValidate := @EntryRefused;
    m.OnArrayPart := @ArrayPartRefused;
    m.Book := FBook;
    m.OnBeforeObject := @BeforeChartMove;
    m.OnButton := @ButtonPressed;
    m.OnSlicer := @SlicerPressed;
    FModels.Add(m);
  end;
  FillTabs;
  FCurrent := -1;
  { the sheet the file was saved on }
  cur := 0;
  for i := 0 to FBook.Count - 1 do
    if FBook[i].Layout.ActiveTab then cur := i;
  SelectSheet(ShownNear(cur));
end;

procedure TMainForm.FillTabs;
var
  i: Integer;
begin
  while FTabs.Count > 0 do FTabs.Delete(0);
  for i := 0 to FBook.Count - 1 do
  begin
    FTabs.Add(FBook.Names[i], False);
    FTabs.SetHidden(i, FBook[i].Layout.Visibility <> svShown);
    FTabs.SetColor(i, FBook[i].Layout.TabColor);
  end;
end;

function TMainForm.ShownNear(i: Integer): Integer;
var
  d: Integer;
begin
  for d := 0 to FBook.Count - 1 do
  begin
    if (i + d < FBook.Count) and (i + d >= 0) and (FBook[i + d].Layout.Visibility = svShown) then Exit(i + d);
    if (i - d >= 0) and (i - d < FBook.Count) and (FBook[i - d].Layout.Visibility = svShown) then Exit(i - d);
  end;
  { a file with every sheet hidden: one has to be seen }
  Result := Max(0, Min(i, FBook.Count - 1));
  FBook[Result].Layout.Visibility := svShown;
  FTabs.SetHidden(Result, False);
end;

procedure TMainForm.ShowSheet(i: Integer);
begin
  if (i < 0) or (i >= FBook.Count) then Exit;
  if FBook[i].Layout.Visibility <> svShown then
  begin
    FBook[i].Layout.Visibility := svShown;
    FTabs.SetHidden(i, False);
    Touch;
  end;
  SelectSheet(i);
end;

procedure TMainForm.HideSheet;
var
  i, shown, at: Integer;
begin
  shown := 0;
  for i := 0 to FBook.Count - 1 do
    if FBook[i].Layout.Visibility = svShown then Inc(shown);
  if shown <= 1 then
  begin
    MessageDlg(AppName_, 'A workbook needs one sheet that is not hidden.', mtInformation, [mbOK], 0);
    Exit;
  end;
  if FGrid.Editing then FGrid.CancelEdit;
  if FFxSheet >= 0 then EndForeign(False);
  at := FCurrent;
  FBook[at].Layout.Visibility := svHidden;
  FTabs.SetHidden(at, True);
  SelectSheet(ShownNear(at));
  Touch;
end;

procedure TMainForm.UnhideSheet;
var
  list: TStringList;
  i, k: Integer;
begin
  list := TStringList.Create;
  try
    { one that only a macro may show is not offered, as in Excel }
    for i := 0 to FBook.Count - 1 do
      if FBook[i].Layout.Visibility = svHidden then list.AddObject(FBook.Names[i], TObject(PtrInt(i)));
    if list.Count = 0 then
    begin
      MessageDlg(AppName_, 'No sheet is hidden.', mtInformation, [mbOK], 0);
      Exit;
    end;
    k := PickSheetDialog(Self, list);
    if k >= 0 then ShowSheet(PtrInt(list.Objects[k]));
  finally
    list.Free;
  end;
end;

procedure TMainForm.SetDocument(book: TWorkbook; const fileName: string);
var
  i: Integer;
begin
  if FChartBook = FBook then FChartBook := nil;
  if (FRecovery <> nil) and (FDoc < FDocs.Count) then
  begin
    DropRecovery(TDocState(FDocs[FDoc]));
    TDocState(FDocs[FDoc]).RecoveryNo := 0;
  end;
  FGrid.Model := nil;
  for i := 0 to FModels.Count - 1 do TObject(FModels[i]).Free;
  FModels.Clear;
  FUndo.Free;                  { before the book: it may hold deleted sheets of it }
  FCalc.Free;
  FBook.Free;
  FBook := book;
  if (FDoc < FDocs.Count) and (FClipDoc = TObject(FDocs[FDoc])) then FClipSheet := nil;
  FPendingEvents := nil;
  if FDoc < FDocs.Count then
  begin
    TDocState(FDocs[FDoc]).Events := 0;
    if TDocState(FDocs[FDoc]).Handlers <> nil then TDocState(FDocs[FDoc]).Handlers.Clear;
  end;
  while FSources.Count > 0 do begin TObject(FSources[0]).Free; FSources.Delete(0); end;
  FCalc := TCalc.CreateBook(FBook);
  FCalc.Recalc;
  FUndo := TUndoStack.Create(FBook);
  FFile := fileName;
  FModified := False;
  FillSheets;
  UpdateTitle;
end;

procedure TMainForm.SelectSheet(i: Integer);
begin
  if (i < 0) or (i >= FModels.Count) then Exit;
  if i <> FCurrent then ClearTrace;
  FCurrent := i;
  FGrid.Model := TGridModel(FModels[i]);
  if FTabs.Index <> i then FTabs.Index := i;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.TabSelected(Sender: TObject; Index: Integer);
var
  ed: TCustomEdit;
begin
  if Index <> FCurrent then
  begin
    if (FFxSheet < 0) and (PointEditor = nil) then QueueEvent(meActivate, Rect(0, 0, 0, 0), FBook[Index].SheetId);
    if FFxSheet >= 0 then
    begin
      { already typing a formula for a cell of another sheet: only look at the sheet }
      SelectSheet(Index);
      UpdateHighlights(FFx);
      FFx.SetFocus;
      Exit;
    end;
    ed := PointEditor;
    if (ed <> nil) and CanPoint(ed.Text, ed.SelStart + 1) then
    begin
      { a formula is being typed and may take an address: the sheet is looked at, the typing goes on in the formula bar }
      FFxSheet := FCurrent;
      FFxR := FGrid.Row;
      FFxC := FGrid.Col;
      if FGrid.Editing then
      begin
        FFx.Text := ed.Text;
        FGrid.CancelEdit;
      end;
      FPtLen := -1;
      SelectSheet(Index);
      FSettingFx := True;
      FFx.SetFocus;
      FFx.SelStart := Length(FFx.Text);
      FSettingFx := False;
      UpdateHighlights(FFx);
      Exit;
    end;
    SelectSheet(Index);
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.FormulaKey(k: Word; shift: TShiftState);
begin
  FxKeyDown(FFx, k, shift);
end;

procedure TMainForm.SetFormulaText(const s: string);
begin
  FFx.Text := s;
end;

function TMainForm.FormulaText: string;
begin
  Result := FFx.Text;
end;

function TMainForm.CurrentSheet: Integer;
begin
  Result := FCurrent;
end;

procedure TMainForm.ClickTab(i: Integer);
begin
  TabSelected(FTabs, i);
end;

{ ---------------------------------------------------------------- find and replace }

{ AutoSum: one cell gets the formula for the numbers above or at its left (typed, so Enter accepts it and the range can be
  changed); a block gets a sum under each column, a row one at its end }
procedure TMainForm.DoAutoSum;
var
  sel: TRect;
  cells: TAutoSumCells;
  i: Integer;
  g: TRange;
begin
  sel := FGrid.Selection;
  if not AutoSum(ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), cells) then
  begin
    FStatus.RightText := 'There is nothing to add up here';
    Exit;
  end;
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then
  begin
    FGrid.SetFocus;
    FGrid.TypeText(cells[0].Formula);
    Exit;
  end;
  g := NormRange(cells[0].R, cells[0].C, cells[High(cells)].R, cells[High(cells)].C);
  if FUndo <> nil then FUndo.Remember('AutoSum', ActiveSheet, g);
  for i := 0 to High(cells) do ActiveSheet.Put(cells[i].R, cells[i].C, cells[i].Formula);
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.OpenFind(replaceMode: Boolean);
var
  sel: TRect;
  s: string;
begin
  if FFindForm = nil then
  begin
    FFindForm := TFindForm.Create(Self);
    FFindForm.OnAction := @FindAction;
    FFindForm.PopupParent := Self;
    FFindForm.Left := Left + Width - FFindForm.Width - S_(30);
    FFindForm.Top := Top + S_(150);
  end;
  CloseFlatPopups;
  s := '';
  sel := FGrid.Selection;
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) and (Model <> nil) then
  begin
    s := Model.EditText(FGrid.Row, FGrid.Col);
    if (Length(s) > 60) or (Pos(#10, s) > 0) then s := '';
  end;
  FFindForm.Open(replaceMode, s);
end;

procedure TMainForm.FindAction(Act: TFindAction; const Find, Repl: string; const Opt: TFindOptions);
begin
  case Act of
    faNext: GoFind(False, Opt, True);
    faPrev: GoFind(True, Opt, True);
    faReplace: DoReplace(Opt, Repl);
    faReplaceAll: DoReplaceAll(Opt, Repl);
  end;
end;

{ selects the next (or previous) match; the message goes to the window and the status line }
function TMainForm.GoFind(back: Boolean; const Opt: TFindOptions; after: Boolean): Boolean;
var
  hit: TFindHit;
  msg: string;
begin
  if back then Result := FindPrevious(FBook, ActiveSheet, FGrid.Row + 1, FGrid.Col + 1, Opt, hit)
  else Result := FindNext(FBook, ActiveSheet, FGrid.Row + 1, FGrid.Col + 1, after, Opt, hit);
  if Result then
  begin
    if hit.Sheet <> ActiveSheet then ShowSheet(FBook.IndexOf(hit.Sheet));
    FGrid.SelectCell(hit.R - 1, hit.C - 1);
    FGrid.ShowCell(hit.R - 1, hit.C - 1);
    msg := 'Found ' + CellAddress(hit.R - 1, hit.C - 1);
    if Opt.AllSheets then msg := 'Found ' + FBook.Names[FBook.IndexOf(hit.Sheet)] + '.' + CellAddress(hit.R - 1, hit.C - 1);
  end
  else
    msg := 'Not found';
  if FFindForm <> nil then FFindForm.SetMessage(msg);
end;

procedure TMainForm.TestReplace(const find, repl: string; all, allSheets: Boolean);
var
  o: TFindOptions;
begin
  o := DefaultFindOptions;
  o.Text := find;
  o.AllSheets := allSheets;
  if all then DoReplaceAll(o, repl) else DoReplace(o, repl);
end;

procedure TMainForm.DoReplace(const Opt: TFindOptions; const Repl: string);
var
  r, c: Integer;
  res: string;
  o: TFindOptions;
begin
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  o := Opt;
  o.Formulas := True;
  if ReplacedText(StoredText(ActiveSheet, r, c), o, Repl, res) then
  begin
    if FUndo <> nil then FUndo.Remember('Replace', ActiveSheet, NormRange(r, c, r, c));
    ReplaceCell(ActiveSheet, r, c, o, Repl);
    FCalc.RecalcChanged;
    Model.Changed;
    Touch;
    UpdateBar;
    UpdateStatus;
  end;
  GoFind(False, Opt, True);
end;

procedure TMainForm.DoReplaceAll(Opt: TFindOptions; const Repl: string);
var
  hits: TList;
  sheets: TList;
  i, k, n: Integer;
  h: PFindHit;
  g: TRange;
  sel: TRect;
  sh: TSheet;
  first: Boolean;
begin
  sel := FGrid.Selection;
  if (sel.Left <> sel.Right) or (sel.Top <> sel.Bottom) then
  begin
    Opt.UseArea := True;
    Opt.Area := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
    Opt.AllSheets := False;
  end;
  Opt.Formulas := True;
  hits := TList.Create;
  sheets := TList.Create;
  try
    if FindAll(FBook, ActiveSheet, Opt, hits) = 0 then
    begin
      if FFindForm <> nil then FFindForm.SetMessage('Nothing to replace');
      Exit;
    end;
    { what is remembered: for each sheet the block that holds its matches, as one step }
    first := True;
    for i := 0 to hits.Count - 1 do
      if sheets.IndexOf(PFindHit(hits[i])^.Sheet) < 0 then sheets.Add(PFindHit(hits[i])^.Sheet);
    for k := 0 to sheets.Count - 1 do
    begin
      sh := TSheet(sheets[k]);
      g.R1 := MaxInt; g.C1 := MaxInt; g.R2 := 0; g.C2 := 0;
      for i := 0 to hits.Count - 1 do
      begin
        h := PFindHit(hits[i]);
        if h^.Sheet <> sh then Continue;
        if h^.R < g.R1 then g.R1 := h^.R;
        if h^.R > g.R2 then g.R2 := h^.R;
        if h^.C < g.C1 then g.C1 := h^.C;
        if h^.C > g.C2 then g.C2 := h^.C;
      end;
      if FUndo <> nil then
        if first then FUndo.Remember('Replace All', sh, g) else FUndo.RememberAlso('Replace All', sh, g);
      first := False;
    end;
    n := ReplaceAll(FBook, ActiveSheet, Opt, Repl);
  finally
    for i := 0 to hits.Count - 1 do Dispose(PFindHit(hits[i]));
    hits.Free;
    sheets.Free;
  end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  if FFindForm <> nil then
    if n = 1 then FFindForm.SetMessage('1 cell changed') else FFindForm.SetMessage(IntToStr(n) + ' cells changed');
end;

procedure TMainForm.DeleteSheetAt(i: Integer; ask: Boolean);
var
  k, shown: Integer;
begin
  if (FBook.Count <= 1) or (i < 0) or (i >= FBook.Count) then Exit;
  { the last sheet that shows stays }
  shown := 0;
  for k := 0 to FBook.Count - 1 do
    if (k <> i) and (FBook[k].Layout.Visibility = svShown) then Inc(shown);
  if shown = 0 then
  begin
    if ask then MessageDlg(AppName_, 'A workbook needs one sheet that is not hidden.', mtInformation, [mbOK], 0);
    Exit;
  end;
  if ask and (MessageDlg(AppName_, 'Delete the sheet ' + FBook.Names[i] + '?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes) then Exit;
  FGrid.Model := nil;
  FUndo.DeleteSheet('Delete sheet', FBook[i]);
  RebuildSheets(Min(i, FBook.Count - 1));
  Touch;
end;

procedure TMainForm.RenameSheetTo(const newName: string);
var
  old: string;
begin
  old := FBook.Names[FCurrent];
  if newName = old then Exit;
  if not FBook.Rename(FBook[FCurrent], newName) then
  begin
    MessageDlg(AppName_, 'That name cannot be used.', mtInformation, [mbOK], 0);
    Exit;
  end;
  FUndo.RenamedSheet('Rename sheet', FBook[FCurrent], old);
  SheetWasRenamed(old, newName);
  FTabs.SetTab(FCurrent, newName, False);
  Touch;
  UpdateStatus;
end;

{ gives formulas of the workbook shown another text; they are noted so that Redo can give it again }
procedure TMainForm.GiveTexts(const texts: TNewTexts);
var
  i: Integer;
  sh: TSheet;
  cell: TCell;
  f: TFollowed;
begin
  for i := 0 to High(texts) do
  begin
    sh := FBook.ById(texts[i].SheetId);
    if sh = nil then Continue;
    cell := sh.Find(texts[i].R, texts[i].C);
    if cell = nil then Continue;
    FBook.Activate;
    f.Doc := TDocState(FDocs[FDoc]);
    f.SheetId := texts[i].SheetId;
    f.R := texts[i].R;
    f.C := texts[i].C;
    f.Before := cell.Raw;
    sh.Put(f.R, f.C, texts[i].Raw).Fmt := cell.Fmt;
    f.After := sh.Find(f.R, f.C).Raw;
    if FPending = nil then FPending := TFollowStep.Create;
    SetLength(FPending.Items, Length(FPending.Items) + 1);
    FPending.Items[High(FPending.Items)] := f;
  end;
end;

function TMainForm.MoveSheetTo(dest, at: Integer; copying: Boolean): string;
var
  a: TSheetTransfer;
  sh, made, blank: TSheet;
  source, target: TDocState;
  i, j, k, n, x, from, shown, lost: Integer;
  held: TFollowStep;
  oldName: string;
  across: Boolean;
  back, here: TNewTexts;
  e: TExternalSheet;
  dstName, note: string;

  procedure Say(const s: string);
  begin
    if note <> '' then note := note + LineEnding;
    note := note + s;
  end;

begin
  Result := '';
  note := '';
  if FFxSheet >= 0 then EndForeign(True);
  if FGrid.Editing then FGrid.CommitEdit;
  from := FCurrent;
  sh := FBook[from];
  oldName := FBook.Names[from];
  across := (dest <> FDoc);
  if across and not copying then
  begin
    shown := 0;
    for i := 0 to FBook.Count - 1 do
      if (i <> from) and (FBook[i].Layout.Visibility = svShown) then Inc(shown);
    if shown = 0 then Exit('A workbook needs one sheet: copy this one instead of moving it.');
  end;

  if not across and not copying then
  begin
    { only its place changes }
    if at > from then Dec(at);
    at := Max(0, Min(at, FBook.Count - 1));
    if at = from then Exit;
    FGrid.Model := nil;
    FBook.Move(from, at);
    FUndo.MovedSheet('Move sheet', sh, from);
    RebuildSheets(at);
    Touch;
    Exit;
  end;

  source := TDocState(FDocs[FDoc]);
  a.SrcBook := FBook;
  a.SrcFile := FFile;
  blank := nil;
  if dest < 0 then
  begin
    AddDocumentSlot;
    NewDocument;
    blank := FBook[0];
    FBook.Rename(blank, 'blank');          { so that its name is free for the sheet that comes }
    at := 1;
  end
  else SelectDocument(dest);
  target := TDocState(FDocs[FDoc]);
  a.DstBook := FBook;
  a.DstFile := FFile;
  FGrid.Model := nil;
  made := TransferSheet(a, sh, at);
  if made = nil then
  begin
    RebuildSheets(FCurrent);
    Exit('The sheet could not be added.');
  end;
  if blank <> nil then FBook.Delete(blank);
  { formulas here that read the sheet where it was now read it here }
  here := nil;
  if across and not copying and (a.SrcFile <> '') then
    for i := 0 to FBook.ExternalCount - 1 do
    begin
      e := FBook.Externals[i];
      if SameText(e.Book, ExtractFileName(a.SrcFile)) and SameText(e.Sheet, source.Book.Names[source.Book.IndexOf(sh)])
        and ((e.Path = '') or SameText(e.Path, ExpandFileName(a.SrcFile))) then
        here := Retargeted(FBook, e.Id, FBook.Names[FBook.IndexOf(made)], made);
    end;
  if blank = nil then FUndo.AddedSheet(IfThen(copying, 'Copy sheet', 'Move sheet'), made);
  RebuildSheets(FBook.IndexOf(made));
  if blank = nil then
  begin
    GiveTexts(here);
    KeepFollowed;
  end;
  FCalc.Recalc;
  Touch;
  dstName := FBook.Names[FBook.IndexOf(made)];

  if a.KeptAsValue > 0 then Say(IntToStr(a.KeptAsValue) + ' formulas became values: they read a workbook that was never saved, so nothing can link to it.');
  if a.ChartsLeft > 0 then Say(IntToStr(a.ChartsLeft) + ' charts were left out: they draw from another sheet.');
  if a.PivotsPlain > 0 then Say(IntToStr(a.PivotsPlain) + ' pivot tables are now ordinary cells.');
  if a.RulesLeft > 0 then Say(IntToStr(a.RulesLeft) + ' conditional formats or validation rules were left out: they read another sheet.');
  if a.LinksDropped > 0 then Say(IntToStr(a.LinksDropped) + ' hyperlinks to places that did not come were dropped.');

  if across and not copying then
  begin
    { out of the workbook it came from; what still reads it there gets a link to where it went }
    i := FDocs.IndexOf(Pointer(target));
    SelectDocument(FDocs.IndexOf(Pointer(source)));
    back := Retargeted(FBook, sh.SheetId,
      IfThen(target.FileName <> '', '[' + ExtractFileName(target.FileName) + ']' + dstName, ''), sh);
    lost := 0;
    if target.FileName = '' then
    begin
      lost := Length(back);
      back := nil;
    end;
    FGrid.Model := nil;
    FUndo.DeleteSheet('Move sheet', sh);
    RebuildSheets(Min(from, FBook.Count - 1));
    GiveTexts(back);
    { other open workbooks that read the sheet in the file it left now read it where it went.  What is changed in
      them is held back, to be taken back by the Undo of this workbook. }
    held := FPending;
    FPending := nil;
    if (target.FileName <> '') and (a.SrcFile <> '') then
    begin
      for k := 0 to FDocs.Count - 1 do
      begin
        if (TDocState(FDocs[k]) = source) or (TDocState(FDocs[k]) = target) then Continue;
        SelectDocument(k);
        n := 0;
        for j := 0 to FBook.ExternalCount - 1 do
        begin
          e := FBook.Externals[j];
          if SameText(e.Book, ExtractFileName(a.SrcFile)) and SameText(e.Sheet, oldName)
            and ((e.Path = '') or SameText(e.Path, ExpandFileName(a.SrcFile))) then
          begin
            here := Retargeted(FBook, e.Id, '[' + ExtractFileName(target.FileName) + ']' + dstName, nil);
            if Length(here) = 0 then Continue;
            GiveTexts(here);
            Inc(n, Length(here));
            if FPending = nil then Continue;
            if held = nil then held := FPending
            else
            begin
              for x := 0 to High(FPending.Items) do
              begin
                SetLength(held.Items, Length(held.Items) + 1);
                held.Items[High(held.Items)] := FPending.Items[x];
              end;
              FPending.Free;
            end;
            FPending := nil;
          end;
        end;
        if n > 0 then
        begin
          FCalc.Recalc;
          Touch;
          Say(IntToStr(n) + ' formulas in ' + ExtractFileName(FFile) + ' now read the sheet where it went.');
        end;
      end;
      SelectDocument(FDocs.IndexOf(Pointer(source)));
    end;
    FPending := held;
    KeepFollowed;
    FCalc.Recalc;
    Touch;
    SelectDocument(i);
    if lost > 0 then
      Say(IntToStr(lost) + ' formulas left behind now show #REF!: the new workbook was never saved. Undo brings the sheet back.');
    Say('Undo takes a move back in two steps: once in each workbook.');
  end;
  Result := note;
end;

procedure TMainForm.MoveSheetCommand;
var
  books: TStringList;
  i, j, dest, at: Integer;
  copying: Boolean;
  names: TStringList;
  book: TWorkbook;
  note: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  books := TStringList.Create;
  books.OwnsObjects := True;
  try
    for i := 0 to FDocs.Count - 1 do
    begin
      if i = FDoc then book := FBook else book := TDocState(FDocs[i]).Book;
      names := TStringList.Create;
      for j := 0 to book.Count - 1 do names.Add(book.Names[j]);
      books.AddObject(DocCaption(i), names);
    end;
    if MoveSheetDialog(Self, FBook.Names[FCurrent], books, FDoc, dest, at, copying) then
    begin
      note := MoveSheetTo(dest, at, copying);
      if note <> '' then MessageDlg('Move or Copy Sheet', note, mtInformation, [mbOK], 0);
    end;
  finally
    books.Free;
  end;
  FGrid.SetFocus;
end;

{ after sheets came, went or were renamed }
procedure TMainForm.RebuildSheets(index: Integer);
begin
  FGrid.Model := nil;
  FCalc.Free;
  FCalc := TCalc.CreateBook(FBook);
  FCalc.Recalc;
  FillSheets;
  SelectSheet(ShownNear(index));
end;

procedure TMainForm.TabClosed(Sender: TObject; Index: Integer);
begin
  if FBook.Count <= 1 then Exit;
  if FFxSheet >= 0 then EndForeign(False);
  DeleteSheetAt(Index);
end;

{ ---------------------------------------------------------------- right-click menus }

procedure TMainForm.GridContext(Sender: TObject; Area: TGridArea; const AtScreen: TPoint);

  procedure Item(const cap: string; cmd: TCmd; const key: string = '');
  begin
    FContext.AddItem(cap, Ord(cmd), key);
  end;

begin
  FContext.Clear;
  Item('Cut', cmCut, 'Ctrl+X');
  Item('Copy', cmCopy, 'Ctrl+C');
  Item('Paste', cmPaste, 'Ctrl+V');
  Item('Paste Values', cmPasteValues);
  Item('Paste Special...', cmPasteSpecial, 'Ctrl+Shift+V');
  if (FClipSheet <> nil) and not FHasChartClip then Item('Insert Copied Cells', cmInsertCopied);
  FContext.AddSep;
  case Area of
    gaCell:
      begin
        Item('Insert...', cmInsertAsk);
        Item('Delete...', cmDeleteAsk);
        Item('Clear Contents', cmClear, 'Del');
        Item('Format Cells...', cmFormatCells, 'Ctrl+1');
        Item('Merge and Centre', cmMerge);
        Item('Note...', cmNote, 'Shift+F2');
        if LinkAddress <> '' then Item('Open Link', cmOpenLink, 'Ctrl+click');
        if LinkHere >= 0 then
        begin
          Item('Edit Link...', cmLink, 'Ctrl+K');
          Item('Remove Link', cmRemoveLink);
        end
        else Item('Link...', cmLink, 'Ctrl+K');
        Item('Conditional Formatting...', cmCondFormat);
        FContext.AddSep;
        Item('Sort A to Z', cmSortAsc);
        Item('Sort Z to A', cmSortDesc);
        Item('AutoFilter', cmAutoFilter);
      end;
    gaColTitle:
      begin
        Item('Insert Columns Left', cmInsertCol);
        Item('Delete Columns', cmDeleteCol);
        Item('Clear Contents', cmClear, 'Del');
        FContext.AddSep;
        Item('Column Width...', cmColWidth);
        Item('Fit Column Width', cmFitCols);
        Item('Hide Columns', cmHideCols);
        Item('Unhide Columns', cmUnhide);
        FContext.AddSep;
        Item('Sort A to Z', cmSortAsc);
        Item('Sort Z to A', cmSortDesc);
        Item('AutoFilter', cmAutoFilter);
      end;
    gaRowTitle:
      begin
        Item('Insert Rows Above', cmInsertRow);
        Item('Delete Rows', cmDeleteRow);
        Item('Clear Contents', cmClear, 'Del');
        FContext.AddSep;
        Item('Row Height...', cmRowHeight);
        Item('Fit Row Height', cmFitRows);
        Item('Hide Rows', cmHideRows);
        Item('Unhide Rows', cmUnhide);
      end;
  end;
  FContext.Popup(Self, AtScreen);
end;

procedure TMainForm.TabContext(Sender: TObject; Index: Integer);
var
  p: TPoint;

  procedure Item(const cap: string; cmd: TCmd);
  begin
    FContext.AddItem(cap, Ord(cmd));
  end;

begin
  FContext.Clear;
  Item('Insert Sheet', cmInsertSheet);
  Item('Delete Sheet', cmDeleteSheet);
  Item('Rename...', cmRenameSheet);
  Item('Move or Copy...', cmMoveSheet);
  FContext.AddSep;
  Item('Tab Colour...', cmTabColor);
  Item('Hide Sheet', cmHideSheet);
  Item('Unhide...', cmUnhideSheet);
  p := Mouse.CursorPos;
  FContext.Popup(Self, p);
end;

{ "Insert..." and "Delete..." of the cell menu: a second menu in the same place asks what moves }
procedure TMainForm.AskShift(deleting: Boolean);

  procedure Item(const cap: string; cmd: TCmd);
  begin
    FContext.AddItem(cap, Ord(cmd));
  end;

var
  p: TPoint;
begin
  p := FContext.ClientToScreen(Point(0, 0));
  FContext.Clear;
  if deleting then
  begin
    Item('Shift Cells Up', cmDeleteUp);
    Item('Shift Cells Left', cmDeleteLeft);
    Item('Entire Rows', cmDeleteRow);
    Item('Entire Columns', cmDeleteCol);
  end
  else
  begin
    Item('Shift Cells Down', cmInsertDown);
    Item('Shift Cells Right', cmInsertRight);
    Item('Entire Rows', cmInsertRow);
    Item('Entire Columns', cmInsertCol);
  end;
  FContext.Popup(Self, p);
end;

procedure TMainForm.TabRename(Sender: TObject; Index: Integer);
begin
  Run(cmRenameSheet);
end;

procedure TMainForm.TabAdd(Sender: TObject);
begin
  Run(cmInsertSheet);
end;

{ text being typed that begins like one entry of the column around the cell is finished from it: the rest is selected, so
  typing on replaces it and Enter takes it }
procedure TMainForm.CompleteFromColumn;
var
  ed: TEdit;
  typed, s, found: string;
  r, dir, k: Integer;
  cell: TCell;
  longer: Boolean;
begin
  ed := FGrid.Editor;
  typed := ed.Text;
  longer := (Length(typed) > Length(FTyped)) and (Copy(typed, 1, Length(FTyped)) = FTyped);
  FTyped := typed;
  if not longer or (typed = '') or (typed[1] in ['=', '+', '-', '''', '0'..'9']) or (ed.SelStart < Length(UTF8Decode(typed))) then Exit;
  found := '';
  { upwards, then downwards }
  for k := 0 to 1 do
  begin
    dir := 2 * k - 1;
    r := FGrid.Row + 1 + dir;
    while (r >= 1) and (r <= MaxRow) do
    begin
      cell := ActiveSheet.Find(r, FGrid.Col + 1);
      if cell = nil then Break;
      s := Model.EditText(r - 1, FGrid.Col);
      if s = '' then Break;
      if (cell.Formula = nil) and (Length(s) > Length(typed)) and SameText(Copy(s, 1, Length(typed)), typed) then
      begin
        { two different entries begin so: nothing is guessed }
        if (found <> '') and not SameText(found, s) then Exit;
        found := s;
      end;
      Inc(r, dir);
    end;
  end;
  if found = '' then Exit;
  s := typed + Copy(found, Length(typed) + 1, MaxInt);
  ed.Text := s;
  ed.SelStart := Length(UTF8Decode(typed));
  ed.SelLength := Length(UTF8Decode(s)) - ed.SelStart;
end;

{ ---------------------------------------------------------------- the format painter }

procedure TMainForm.StartPainting;
var
  sel: TRect;
  r, c, h, w: Integer;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  h := Min(sel.Bottom - sel.Top + 1, 1000);
  w := Min(sel.Right - sel.Left + 1, 100);
  SetLength(FPaint, h, w);
  for r := 0 to h - 1 do
    for c := 0 to w - 1 do FPaint[r][c] := ActiveSheet.Layout.StyleOf(sel.Top + r + 1, sel.Left + c + 1);
  FPainting := True;
  FStatus.RightText := 'Now select where the format is to go (Escape: not after all)';
  if FGrid.CanFocus then FGrid.SetFocus;
end;

procedure TMainForm.GridPicked(Sender: TObject);
begin
  if FPainting then PaintSelection;
end;

{ the remembered looks over the selection; one cell selected takes the whole shape remembered, and a bigger selection
  repeats it }
procedure TMainForm.PaintSelection;
var
  sel: TRect;
  r, c, h, w: Integer;
begin
  if not FPainting then Exit;
  FPainting := False;
  h := Length(FPaint);
  w := Length(FPaint[0]);
  sel := Trimmed(FGrid.Selection, 1000);
  if (sel.Top = sel.Bottom) and (sel.Left = sel.Right) then
  begin
    sel.Bottom := Min(sel.Top + h - 1, MaxRow - 1);
    sel.Right := Min(sel.Left + w - 1, MaxCol - 1);
  end;
  if Int64(sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) > 200000 then
  begin
    FStatus.RightText := 'That is too many cells to paint in one go';
    Exit;
  end;
  Remember('Paint format', sel.Top, sel.Left, sel.Bottom, sel.Right);
  for r := sel.Top to sel.Bottom do
    if not FilteredOut(ActiveSheet, r + 1) then
    for c := sel.Left to sel.Right do
      ActiveSheet.Layout.SetStyle(r + 1, c + 1, FPaint[(r - sel.Top) mod h][(c - sel.Left) mod w]);
  FGrid.SelectCell(sel.Top, sel.Left);
  FGrid.SelectCell(sel.Bottom, sel.Right, True);
  FStatus.RightText := '';
  Model.Changed;
  Touch;
  UpdateBar;
end;

{ ---------------------------------------------------------------- dragging cells }

{ a block dragged by its edge moves as Cut and Paste would (formulas follow), or with Ctrl is copied; the clipboard stays
  as it was }
procedure TMainForm.GridMove(Sender: TObject; const Src: TRect; toR, toC: Integer; copying: Boolean);
var
  keptText, keptClip: string;
  keptSheet: TSheet;
  keptRange: TRange;
  keptShown: array of Integer;
  keptCut: Boolean;
  keptDoc: TObject;
  r, c: Integer;
  full: Boolean;
begin
  full := False;
  for r := toR to toR + Src.Bottom - Src.Top do
    for c := toC to toC + Src.Right - Src.Left do
      if ((r < Src.Top) or (r > Src.Bottom) or (c < Src.Left) or (c > Src.Right) or copying) and (Model.EditText(r, c) <> '') then full := True;
  if full and (MessageDlg('mkcalc', 'The cells there already hold something. Replace it?', mtConfirmation, [mbOK, mbCancel], 0) <> mrOk) then Exit;
  keptClip := Clipboard.AsText;
  keptText := FClipText; keptSheet := FClipSheet; keptRange := FClipRange; keptCut := FClipCut; keptDoc := FClipDoc;
  keptShown := FClipShown;
  try
    FGrid.SelectCell(Src.Top, Src.Left);
    FGrid.SelectCell(Src.Bottom, Src.Right, True);
    CopySelection(not copying);
    FGrid.SelectCell(toR, toC);
    PasteClipboard;
    FGrid.SelectCell(toR, toC);
    FGrid.SelectCell(toR + Src.Bottom - Src.Top, toC + Src.Right - Src.Left, True);
  finally
    FClipText := keptText; FClipSheet := keptSheet; FClipRange := keptRange; FClipCut := keptCut; FClipDoc := keptDoc;
    FClipShown := keptShown;
    Clipboard.AsText := keptClip;
  end;
end;

{ Paste Special > Column widths: the columns from here on get the widths of those copied }
procedure TMainForm.PasteWidths;
var
  book: TWorkbook;
  fn: string;
  i, c: Integer;
begin
  if not ClipBook(book, fn) then begin FStatus.RightText := 'Copy some cells first'; Exit; end;
  if FUndo <> nil then FUndo.RememberSizes('Paste column widths', ActiveSheet);
  c := FGrid.Col + 1;
  for i := 0 to FClipRange.C2 - FClipRange.C1 do
    if c + i <= MaxCol then
      if FClipSheet.Layout.ColWidthIsSet(FClipRange.C1 + i) then ActiveSheet.Layout.SetColWidth(c + i, FClipSheet.Layout.ColWidth(FClipRange.C1 + i))
      else ActiveSheet.Layout.SetColWidth(c + i, 0);
  Model.Changed;
  Touch;
end;

{ the menu key: the menu of the selection, under the active cell }
procedure TMainForm.ContextAtCell;
var
  rc: TRect;
begin
  if FGrid.Editing then Exit;
  if not FGrid.CellRect(FGrid.Row, FGrid.Col, rc) then rc := Rect(0, 0, 0, 0);
  GridContext(FGrid, gaCell, FGrid.ClientToScreen(Point(rc.Left + 8, rc.Bottom)));
end;

{ column widths are shown and typed as Excel does: in characters, 8.43 for a plain column; row heights in points }
procedure TMainForm.SetSizes(columns: Boolean; size: Double);
var
  sel: TRect;
  lay: TSheetLayout;
  i, last, lr, lc: Integer;
begin
  sel := FGrid.Selection;
  Model.UsedExtent(lr, lc);
  lay := ActiveSheet.Layout;
  if FUndo <> nil then FUndo.RememberSizes('Column width or row height', ActiveSheet);
  if size = UsualSize then
  begin
    { no size of their own again, however far the selection goes; as with a typed size, hidden ones show }
    last := sel.Right;
    if columns then
      for i := sel.Left to last do
      begin
        lay.SetColHidden(i + 1, False);
        lay.SetColWidth(i + 1, 0);
      end
    else
      for i := sel.Top to sel.Bottom do
      begin
        if (sel.Bottom - sel.Top <= 10000) or (i <= lr) then lay.SetRowHidden(i + 1, False);
        lay.SetRowHeight(i + 1, 0);
      end;
  end
  else if columns then
    for i := sel.Left to sel.Right do
    begin
      { a width of 0 hides, as in Excel }
      if size <= 0 then lay.SetColHidden(i + 1, True)
      else begin lay.SetColHidden(i + 1, False); lay.SetColWidth(i + 1, Round(size * 7 + 5) * 0.75); end;
    end
  else
  begin
    last := sel.Bottom;
    { a whole column selected: not every row there could be, only those in use }
    if last - sel.Top > 10000 then last := Max(sel.Top, lr);
    for i := sel.Top to last do
      if size <= 0 then lay.SetRowHidden(i + 1, True)
      else begin lay.SetRowHidden(i + 1, False); lay.SetRowHeight(i + 1, size); end;
  end;
  Model.Changed;
  Touch;
  UpdateStatus;
end;

procedure TMainForm.AskSize(columns: Boolean);
var
  s, what, usual: string;
  v: Double;
  fs: TFormatSettings;
  answer: TModalResult;
begin
  if columns then
  begin
    what := 'Column width';
    s := FormatFloat('0.##', (ActiveSheet.Layout.ColWidth(FGrid.Col + 1) / 0.75 - 5) / 7);
    usual := FormatFloat('0.##', (ActiveSheet.Layout.DefaultColWidth / 0.75 - 5) / 7);
  end
  else
  begin
    what := 'Row height';
    s := FormatFloat('0.##', ActiveSheet.Layout.RowHeight(FGrid.Row + 1));
    usual := FormatFloat('0.##', ActiveSheet.Layout.DefaultRowHeight);
  end;
  answer := SizeDialog(Self, what, usual, s);
  FGrid.SetFocus;
  if answer = mrYes then SetSizes(columns, UsualSize);
  if answer <> mrOk then Exit;
  fs := DefaultFormatSettings;
  if not TryStrToFloat(Trim(s), v, fs) then
  begin
    fs.DecimalSeparator := '.';
    if not TryStrToFloat(Trim(s), v, fs) then begin FStatus.RightText := 'That is not a number'; Exit; end;
  end;
  if (v < 0) or (columns and (v > 255)) or ((not columns) and (v > 409)) then
  begin
    FStatus.RightText := 'Out of range: up to 255 for a column, 409 for a row';
    Exit;
  end;
  SetSizes(columns, v);
end;

procedure TMainForm.FitSizes(columns: Boolean);
var
  sel: TRect;
  i, last, lr, lc: Integer;
begin
  sel := FGrid.Selection;
  Model.UsedExtent(lr, lc);
  if FUndo <> nil then FUndo.RememberSizes('Fit to the contents', ActiveSheet);
  if columns then
  begin
    last := Min(sel.Right, Max(sel.Left, lc));
    for i := sel.Left to last do FGrid.AutoFitColumn(i);
  end
  else
  begin
    last := Min(sel.Bottom, Max(sel.Top, lr));
    for i := sel.Top to last do FGrid.AutoFitRow(i);
  end;
  Model.Changed;
  Touch;
end;

{ ---------------------------------------------------------------- fonts and Format Cells }

procedure TMainForm.FillFontList;
var
  l: TStringList;
  i: Integer;
begin
  l := TStringList.Create;
  try
    l.Sorted := True;
    l.Duplicates := dupIgnore;
    for i := 0 to Screen.Fonts.Count - 1 do
      { vertical writing variants are no use in a cell }
      if (Screen.Fonts[i] <> '') and (Screen.Fonts[i][1] <> '@') then l.Add(Screen.Fonts[i]);
    FFontBox.Items.Assign(l);
  finally
    l.Free;
  end;
end;

procedure TMainForm.ApplyChanged(const was, now: TCellStyle);
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st: TCellStyle;
begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then
  begin
    MessageDlg('Format', 'That is too many cells to format in one go.', mtInformation, [mbOK], 0);
    Exit;
  end;
  RememberSel('Format');
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        if now.FontName <> was.FontName then st.FontName := now.FontName;
        if now.FontSize <> was.FontSize then st.FontSize := now.FontSize;
        if now.Bold <> was.Bold then st.Bold := now.Bold;
        if now.Italic <> was.Italic then st.Italic := now.Italic;
        if now.Underline <> was.Underline then st.Underline := now.Underline;
        if now.Strike <> was.Strike then st.Strike := now.Strike;
        if now.HAlign <> was.HAlign then st.HAlign := now.HAlign;
        if now.VAlign <> was.VAlign then st.VAlign := now.VAlign;
        if now.Indent <> was.Indent then st.Indent := now.Indent;
        if now.Wrap <> was.Wrap then st.Wrap := now.Wrap;
        if now.NumFmt <> was.NumFmt then st.NumFmt := now.NumFmt;
        if now.Unlocked <> was.Unlocked then st.Unlocked := now.Unlocked;
        if now.HideFormula <> was.HideFormula then st.HideFormula := now.HideFormula;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  { rows grow to hold bigger or wrapped letters, unless a height was set for them }
  Model.Changed;
  Touch;
  UpdateBar;
end;

procedure TMainForm.FontPicked(Sender: TObject);
var
  was, now: TCellStyle;
begin
  now := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  now.FontName := FFontBox.Text;
  was := now;
  was.FontName := #1;          { every cell of the selection gets it }
  ApplyChanged(was, now);
  if FGrid.CanFocus then FGrid.SetFocus;
end;

procedure TMainForm.SizePicked(Sender: TObject);
var
  was, now: TCellStyle;
  v: Double;
begin
  if not TryStrToFloat(Trim(FSizeBox.Text), v) or (v < 1) or (v > 409) then
  begin
    FStatus.RightText := 'A font size is from 1 to 409';
    UpdateBar;
    Exit;
  end;
  now := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  now.FontSize := v;
  was := now;
  was.FontSize := -1;
  ApplyChanged(was, now);
  if FGrid.CanFocus then FGrid.SetFocus;
end;

procedure TMainForm.ToggleStrike;
var
  was, now: TCellStyle;
begin
  was := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  now := was;
  now.Strike := not was.Strike;
  ApplyChanged(was, now);
end;

procedure TMainForm.AskFormat;
var
  was, now: TCellStyle;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  was := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  now := was;
  if FormatDialog(Self, now) then ApplyChanged(was, now);
  if FGrid.CanFocus then FGrid.SetFocus;
end;

procedure TMainForm.MergeCells(merge, ask: Boolean);
var
  sel: TRect;
  lay: TSheetLayout;
  m: TMerge;
  i, r, c, filled: Integer;
  had: Boolean;
  st: TCellStyle;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  lay := ActiveSheet.Layout;
  had := False;
  for i := 0 to lay.MergeCount - 1 do
  begin
    m := lay.Merge(i);
    had := had or ((m.R1 <= sel.Bottom + 1) and (m.R2 >= sel.Top + 1) and (m.C1 <= sel.Right + 1) and (m.C2 >= sel.Left + 1));
  end;
  if had then
  begin
    RememberAll('Unmerge cells');
    for i := lay.MergeCount - 1 downto 0 do
    begin
      m := lay.Merge(i);
      if (m.R1 <= sel.Bottom + 1) and (m.R2 >= sel.Top + 1) and (m.C1 <= sel.Right + 1) and (m.C2 >= sel.Left + 1) then
        lay.RemoveMergeAt(m.R1, m.C1);
    end;
  end
  else
  begin
    if not merge then Exit;
    if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then
    begin
      FStatus.RightText := 'Select the cells to merge first';
      Exit;
    end;
    if Int64(sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) > 10000 then
    begin
      FStatus.RightText := 'That is too many cells to merge into one';
      Exit;
    end;
    for r := sel.Top + 1 to sel.Bottom + 1 do
      for c := sel.Left + 1 to sel.Right + 1 do
        if lay.TableAt(r, c) >= 0 then
        begin
          FStatus.RightText := 'Cells of a table cannot be merged';
          Exit;
        end;
    filled := 0;
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
        if Model.EditText(r, c) <> '' then Inc(filled);
    if ask and (filled > 1) then
      if MessageDlg('Merge', 'Merging keeps only one value: the first one, row by row. Merge anyway?', mtConfirmation, [mbOK, mbCancel], 0) <> mrOk then Exit;
    RememberAll('Merge cells');
    { the first value found, row by row, goes to the top left; the others go }
    if (filled > 0) and (Model.EditText(sel.Top, sel.Left) = '') then
      for i := 0 to (sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) - 1 do
      begin
        r := sel.Top + i div (sel.Right - sel.Left + 1);
        c := sel.Left + i mod (sel.Right - sel.Left + 1);
        if Model.EditText(r, c) <> '' then
        begin
          ActiveSheet.Put(sel.Top + 1, sel.Left + 1, Model.EditText(r, c));
          ActiveSheet.Put(r + 1, c + 1, '');
          Break;
        end;
      end;
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
        if ((r > sel.Top) or (c > sel.Left)) and (Model.EditText(r, c) <> '') then ActiveSheet.Put(r + 1, c + 1, '');
    lay.AddMerge(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
    st := lay.StyleOf(sel.Top + 1, sel.Left + 1);
    st.HAlign := haCenter;
    lay.SetStyle(sel.Top + 1, sel.Left + 1, st);
    FGrid.SelectCell(sel.Top, sel.Left);
  end;
  ActiveSheet.MarkChanged;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

{ ---------------------------------------------------------------- links }

{ the link (among what the sheet holds) that covers the cell of the cursor; -1 none }
function TMainForm.LinkHere: Integer;
var
  i, r, c: Integer;
begin
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  for i := 0 to High(ActiveSheet.Layout.Kept) do
    with ActiveSheet.Layout.Kept[i] do
      if IsLink and (r >= R1) and (r <= R2) and (c >= C1) and (c <= C2) then Exit(i);
  Result := -1;
end;

function TMainForm.LinkAddress: string;
var
  i, p: Integer;
  cell: TCell;
  s: string;
begin
  Result := '';
  if Model = nil then Exit;
  i := LinkHere;
  if i >= 0 then
    with ActiveSheet.Layout.Kept[i] do
    begin
      if Location <> '' then s := NumbersToSheets(FBook, Location) else s := '';
      if Target = '' then
      begin
        if s <> '' then Result := '#' + s;
      end
      else if s = '' then Result := Target
      else Result := Target + '#' + s;
      Exit;
    end;
  { =HYPERLINK("address"; ...) with the address written out }
  cell := ActiveSheet.Find(FGrid.Row + 1, FGrid.Col + 1);
  if (cell = nil) or (cell.Formula = nil) or (Pos('=HYPERLINK("', UpperCase(cell.Raw)) <> 1) then Exit;
  s := Copy(cell.Raw, Length('=HYPERLINK("') + 1, MaxInt);
  p := Pos('"', s);
  if p > 0 then Result := Copy(s, 1, p - 1);
end;

{ goes to Sheet2!B5, 'My sheet'!A1:C3, A7 or a range name; False when there is no such place }
function TMainForm.GoToPlace(const place: string): Boolean;
var
  p, i, sheet, r1, c1, r2, c2: Integer;
  sheetName, at: string;
  g: TRange;
  named: TSheet;
begin
  Result := False;
  p := LastDelimiter('!', place);
  at := Copy(place, p + 1, MaxInt);
  sheet := FCurrent;
  if p > 0 then
  begin
    name := Copy(place, 1, p - 1);
    if (Length(sheetName) > 1) and (sheetName[1] = '''') and (sheetName[Length(sheetName)] = '''') then
      sheetName := StringReplace(Copy(sheetName, 2, Length(sheetName) - 2), '''''', '''', [rfReplaceAll]);
    sheet := -1;
    for i := 0 to FBook.Count - 1 do
      if AnsiSameText(FBook.Names[i], sheetName) then sheet := i;
    if sheet < 0 then Exit;
  end;
  p := Pos(':', at);
  if p = 0 then p := Length(at) + 1;
  if ParseAddress(Copy(at, 1, p - 1), r1, c1) then
  begin
    if sheet <> FCurrent then ShowSheet(sheet);
    FGrid.SelectCell(r1, c1);
    if (p <= Length(at)) and ParseAddress(Copy(at, p + 1, MaxInt), r2, c2) then FGrid.SelectCell(r2, c2, True);
    Exit(True);
  end;
  if FBook.FindName(FBook[sheet], at, named, g) then
  begin
    ShowSheet(FBook.IndexOf(named));
    FGrid.SelectCell(g.R1 - 1, g.C1 - 1);
    FGrid.SelectCell(g.R2 - 1, g.C2 - 1, True);
    Exit(True);
  end;
end;

procedure TMainForm.FollowLink;
var
  address, low, fn, ext: string;
begin
  address := LinkAddress;
  if address = '' then begin FStatus.RightText := 'There is no link in this cell'; Exit; end;
  if address[1] = '#' then
  begin
    if not GoToPlace(Copy(address, 2, MaxInt)) then
      MessageDlg('Link', 'The place this link names is not in the workbook:' + LineEnding + Copy(address, 2, MaxInt), mtInformation, [mbOK], 0);
    Exit;
  end;
  low := LowerCase(address);
  if (Pos('http://', low) = 1) or (Pos('https://', low) = 1) or (Pos('mailto:', low) = 1) then
  begin
    if not OpenURL(address) then MessageDlg('Link', 'Nothing here could open:' + LineEnding + address, mtInformation, [mbOK], 0);
    Exit;
  end;
  { a file: only a spreadsheet is opened, here.  Anything else is not run on the say of a workbook }
  fn := address;
  if Pos('file://', low) = 1 then Delete(fn, 1, 7);
  fn := StringReplace(fn, '%20', ' ', [rfReplaceAll]);
  if (fn <> '') and (fn[1] <> '/') and (FFile <> '') then fn := ExtractFilePath(ExpandFileName(FFile)) + fn;
  ext := LowerCase(ExtractFileExt(fn));
  if ((ext = '.xlsx') or (ext = '.xlsm') or (ext = '.ods') or (ext = '.csv')) and FileExists(fn) then OpenUser(fn)
  else MessageDlg('Link', 'This link is to a file that mkcalc does not open:' + LineEnding + address, mtInformation, [mbOK], 0);
end;

procedure TMainForm.SetLink(address: string; const words: string);
var
  sel: TRect;
  item: TKeptItem;
  i, r, c, n, p, rr, cc: Integer;
  st: TCellStyle;
  place: string;
  cell: TCell;
  internal: Boolean;
begin
  address := Trim(address);
  if address = '' then Exit;
  sel := Trimmed(FGrid.Selection);
  RememberAll('Link');
  { a place in this workbook, with or without the # in front: Sheet2!A1, B7 }
  internal := address[1] = '#';
  if internal then place := Copy(address, 2, MaxInt) else place := address;
  p := LastDelimiter('!', place);
  if not internal and (Pos('://', place) = 0) and (Pos('@', place) = 0) then
  begin
    i := Pos(':', Copy(place, p + 1, MaxInt));
    if i = 0 then internal := ParseAddress(Copy(place, p + 1, MaxInt), rr, cc)
    else internal := ParseAddress(Copy(place, p + 1, i - 1), rr, cc);
  end;
  item := Default(TKeptItem);
  item.IsLink := True;
  if internal then item.Location := SheetsToNumbers(FBook, place)
  else item.Target := NormalizeUrl(address);
  i := LinkHere;
  if i >= 0 then
    with ActiveSheet.Layout.Kept[i] do
    begin
      item.R1 := R1; item.C1 := C1; item.R2 := R2; item.C2 := C2;
      item.Tip := Tip;
      ActiveSheet.Layout.Kept[i] := item;
    end
  else
  begin
    item.R1 := sel.Top + 1; item.C1 := sel.Left + 1; item.R2 := sel.Bottom + 1; item.C2 := sel.Right + 1;
    n := Length(ActiveSheet.Layout.Kept);
    SetLength(ActiveSheet.Layout.Kept, n + 1);
    ActiveSheet.Layout.Kept[n] := item;
  end;
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  cell := ActiveSheet.Find(r, c);
  { the words of the link, in a cell that has none or has plain text }
  if (cell = nil) or (cell.Raw = '') then
  begin
    if words <> '' then ActiveSheet.Put(r, c, '''' + words) else ActiveSheet.Put(r, c, '''' + address);
  end
  else if (cell.Formula = nil) and (words <> '') and (words <> Model.CellText(r - 1, c - 1)) then
    ActiveSheet.Put(r, c, '''' + words);
  st := ActiveSheet.Layout.StyleOf(r, c);
  st.Underline := True;
  st.FontColor := $0563C1;
  ActiveSheet.Layout.SetStyle(r, c, st);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.RemoveLink;
var
  i, j: Integer;
  st: TCellStyle;
begin
  i := LinkHere;
  if i < 0 then begin FStatus.RightText := 'There is no link in this cell'; Exit; end;
  RememberAll('Remove link');
  for j := i to High(ActiveSheet.Layout.Kept) - 1 do ActiveSheet.Layout.Kept[j] := ActiveSheet.Layout.Kept[j + 1];
  SetLength(ActiveSheet.Layout.Kept, Length(ActiveSheet.Layout.Kept) - 1);
  st := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  st.Underline := False;
  st.FontColor := -1;
  ActiveSheet.Layout.SetStyle(FGrid.Row + 1, FGrid.Col + 1, st);
  Model.Changed;
  Touch;
  UpdateStatus;
end;

procedure TMainForm.EditLink;
var
  url, words: string;
  cell: TCell;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  url := LinkAddress;
  words := '';
  cell := ActiveSheet.Find(FGrid.Row + 1, FGrid.Col + 1);
  if (cell <> nil) and (cell.Formula = nil) then words := Model.CellText(FGrid.Row, FGrid.Col);
  case LinkDialog(Self, url, words, (cell = nil) or (cell.Formula = nil), LinkHere >= 0) of
    lrOk: if Trim(url) <> '' then SetLink(url, words);
    lrRemove: RemoveLink;
  end;
end;

{ Ctrl+click on a link follows it }
procedure TMainForm.GridMouseUp(Sender: TObject; Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
begin
  if (Button = mbLeft) and (ssCtrl in Shift) and (Model <> nil) and not FGrid.Editing and (LinkAddress <> '') then FollowLink;
end;

{ ---------------------------------------------------------------- Goal Seek, Subtotals }

function TMainForm.GoalSeek(const setCell, target, changeCell: string): string;
var
  sr, sc, cr, cc: Integer;
  want, found: Double;
  cell: TCell;
begin
  Result := '';
  if not ParseAddress(setCell, sr, sc) then exit('"Set the cell" is not a cell, such as B8.');
  if not ParseAddress(changeCell, cr, cc) then
    exit('"By changing the cell" is not a cell, such as B2.');
  if not TryStrToFloat(Trim(target), want) then exit('"To the value" needs a number.');
  Inc(sr); Inc(sc); Inc(cr); Inc(cc);        { (the sheet counts from 1) }
  cell := ActiveSheet.Find(sr, sc);
  if (cell = nil) or (cell.Formula = nil) then exit('The cell to set must hold a formula.');
  cell := ActiveSheet.Find(cr, cc);
  if (cell <> nil) and (cell.Formula <> nil) then exit('The cell to change must hold a number, not a formula.');
  Remember('Goal Seek', cr - 1, cc - 1, cr - 1, cc - 1);
  if SeekGoal(ActiveSheet, FCalc, sr, sc, cr, cc, want, found) then
  begin
    FStatus.RightText := 'Goal Seek: ' + UpperCase(changeCell) + ' is now ' + GeneralText(found);
    Touch;
  end
  else
  begin
    DoUndo(False);
    Result := 'No value of ' + UpperCase(changeCell) + ' was found that gives ' + Trim(target) + '.';
  end;
  FCalc.Recalc;
  Model.Changed;
  UpdateBar;
end;

procedure TMainForm.ClearTrace;
begin
  FTraceDepth := 0;
  FTraceSheet := nil;
  if FGrid <> nil then FGrid.SetArrows([]);
end;

{ arrows from the cells a formula reads (precedents) or to the formulas that read a cell.  Asked again for the
  same cell they go one step further, as in Excel.  What is on another sheet cannot be drawn: the status bar names it. }
procedure TMainForm.DoTrace(precedents: Boolean);
const
  Most = 300;
var
  sheet: TSheet;
  r, c, level, i, k, n: Integer;
  arrows: array of TGridArrow;
  front, next_: array of TPoint;
  seen: TStringList;
  got: TTracedAreas;
  away: string;

  procedure Arrow(r1, c1, r2, c2, atR, atC: Integer);
  begin
    if n >= Most then exit;
    SetLength(arrows, n + 1);
    arrows[n].R1 := r1 - 1; arrows[n].C1 := c1 - 1; arrows[n].R2 := r2 - 1; arrows[n].C2 := c2 - 1;
    arrows[n].Row := atR - 1; arrows[n].Col := atC - 1;
    Inc(n);
  end;

  procedure Away_(const a: TTracedArea);
  var
    s: string;
  begin
    s := FBook.Names[FBook.IndexOf(a.Sheet)] + '!' + CellAddress(a.R1 - 1, a.C1 - 1);
    if (a.R2 <> a.R1) or (a.C2 <> a.C1) then s := s + ':' + CellAddress(a.R2 - 1, a.C2 - 1);
    if (Pos(s, away) = 0) and (Length(away) < 160) then
    begin
      if away <> '' then away := away + ', ';
      away := away + s;
    end;
  end;

  { a cell whose own arrows come next }
  procedure Later(atR, atC: Integer);
  begin
    if (seen.IndexOf(Format('%d,%d', [atR, atC])) >= 0) or (Length(next_) >= Most) then exit;
    seen.Add(Format('%d,%d', [atR, atC]));
    SetLength(next_, Length(next_) + 1);
    next_[High(next_)] := Point(atC, atR);
  end;

  { the formulas inside a block, to be followed from there }
  procedure Inside(const a: TTracedArea);
  var
    y, x: Integer;
    cell: TCell;
  begin
    if Int64(a.R2 - a.R1 + 1) * (a.C2 - a.C1 + 1) > 2000 then exit;
    for y := a.R1 to a.R2 do
      for x := a.C1 to a.C2 do
      begin
        cell := sheet.Find(y, x);
        if (cell <> nil) and (cell.Formula <> nil) then Later(y, x);
      end;
  end;

begin
  if FGrid.Editing then FGrid.CommitEdit;
  sheet := ActiveSheet;
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  if (FTraceSheet = sheet) and (FTraceR = r) and (FTraceC = c) and (FTraceBack = precedents) then Inc(FTraceDepth)
  else FTraceDepth := 1;
  FTraceSheet := sheet;
  FTraceR := r;
  FTraceC := c;
  FTraceBack := precedents;
  arrows := nil;
  n := 0;
  away := '';
  seen := TStringList.Create;
  try
    SetLength(front, 1);
    front[0] := Point(c, r);
    seen.Add(Format('%d,%d', [r, c]));
    for level := 1 to FTraceDepth do
    begin
      next_ := nil;
      for i := 0 to High(front) do
      begin
        if precedents then got := TracePrecedents(FBook, sheet, front[i].Y, front[i].X)
        else got := TraceDependents(FBook, sheet, front[i].Y, front[i].X, Most);
        for k := 0 to High(got) do
          if got[k].Sheet <> sheet then Away_(got[k])
          else if precedents then
          begin
            Arrow(got[k].R1, got[k].C1, got[k].R2, got[k].C2, front[i].Y, front[i].X);
            Inside(got[k]);
          end
          else
          begin
            Arrow(front[i].Y, front[i].X, front[i].Y, front[i].X, got[k].R1, got[k].C1);
            Later(got[k].R1, got[k].C1);
          end;
      end;
      front := next_;
      if Length(front) = 0 then break;
    end;
  finally
    seen.Free;
  end;
  FGrid.SetArrows(arrows);
  if (n = 0) and (away = '') then
  begin
    if precedents then FStatus.RightText := 'This cell reads no other cells'
    else FStatus.RightText := 'No formula reads this cell';
  end
  else if away <> '' then
  begin
    if precedents then FStatus.RightText := 'Also reads ' + away
    else FStatus.RightText := 'Also read by ' + away;
  end
  else FStatus.RightText := '';
end;

procedure TMainForm.DoGoalSeek;
var
  setCell, target, changeCell, msg: string;
  cell: TCell;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  setCell := '';
  cell := ActiveSheet.Find(FGrid.Row + 1, FGrid.Col + 1);
  if (cell <> nil) and (cell.Formula <> nil) then setCell := GridColumnLetters(FGrid.Col) + IntToStr(FGrid.Row + 1);
  target := '';
  changeCell := '';
  repeat
    if not GoalSeekDialog(Self, setCell, target, changeCell) then Exit;
    msg := GoalSeek(setCell, target, changeCell);
    if msg <> '' then MessageDlg('Goal Seek', msg, mtInformation, [mbOK], 0);
  until msg = '';
end;

function TMainForm.MakeDataTable(const rowCell, colCell: string): string;
var
  sel: TRect;
  d: TDataTable;
  rr, rc, cr, cc, r, c: Integer;
  hasRow, hasCol: Boolean;

  function Inside(row, col: Integer): Boolean;
  begin
    Result := (row >= sel.Top) and (row <= sel.Bottom) and (col >= sel.Left) and (col <= sel.Right);
  end;

begin
  sel := Trimmed(FGrid.Selection);
  if (sel.Bottom = sel.Top) or (sel.Right = sel.Left) then
    exit('Select the whole table first: at least two rows and two columns.');
  if Int64(sel.Bottom - sel.Top) * (sel.Right - sel.Left) > 10000 then exit('That is too large a table.');
  hasRow := rowCell <> '';
  hasCol := colCell <> '';
  if not (hasRow or hasCol) then exit('Give a row input cell, a column input cell, or both.');
  if hasRow and not ParseAddress(rowCell, rr, rc) then exit('"Row input cell" is not a cell, such as B2.');
  if hasCol and not ParseAddress(colCell, cr, cc) then exit('"Column input cell" is not a cell, such as B2.');
  if (hasRow and Inside(rr, rc)) or (hasCol and Inside(cr, cc)) then exit('An input cell cannot be inside the table.');
  d := Default(TDataTable);
  d.R1 := sel.Top + 2; d.C1 := sel.Left + 2; d.R2 := sel.Bottom + 1; d.C2 := sel.Right + 1;
  d.TwoD := hasRow and hasCol;
  d.ByRow := hasRow and not hasCol;
  if hasRow then begin d.In1R := rr + 1; d.In1C := rc + 1; end
  else begin d.In1R := cr + 1; d.In1C := cc + 1; end;
  if d.TwoD then begin d.In2R := cr + 1; d.In2C := cc + 1; end;
  RememberAll('Data Table');
  for r := d.R1 to d.R2 do
    for c := d.C1 to d.C2 do
      if ActiveSheet.Find(r, c) <> nil then ActiveSheet.Put(r, c, '');
  ActiveSheet.Layout.AddData(d);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  Result := '';
end;

function TMainForm.AddScenario(const title: string): string;
var
  sel: TRect;
  list: TScenarioArray;
  s: TScenario;
  one: TScenarioCell;
  cell: TCell;
  r, c, i: Integer;
  fs: TFormatSettings;
  d: Double;
begin
  if title = '' then exit('Give the scenario a name.');
  sel := Trimmed(FGrid.Selection);
  if Int64(sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) > 32 then
    exit('Select the cells that change, 32 at most (Excel''s limit).');
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  s := Default(TScenario);
  s.Name := title;
  for r := sel.Top + 1 to sel.Bottom + 1 do
    for c := sel.Left + 1 to sel.Right + 1 do
    begin
      cell := ActiveSheet.Find(r, c);
      if (cell <> nil) and (cell.Formula <> nil) then
        exit('A scenario holds values, not formulas: ' + GridColumnLetters(c - 1) + IntToStr(r) + ' has a formula.');
      one.R := r;
      one.C := c;
      one.Value := '';
      if (cell <> nil) and (cell.Raw <> '') then
        if TryStrToFloat(cell.Raw, d, fs) then one.Value := cell.Raw
        else if cell.Raw[1] in LabelPrefixes then one.Value := Copy(cell.Raw, 2, MaxInt)
        else one.Value := cell.Raw;
      Insert(one, s.Cells, Length(s.Cells));
    end;
  RememberAll('Add Scenario');
  list := ActiveSheet.Layout.ScenarioList;
  { one of the same name is replaced }
  i := 0;
  while (i <= High(list)) and not AnsiSameText(list[i].Name, name) do Inc(i);
  if i > High(list) then SetLength(list, i + 1);
  list[i] := s;
  ActiveSheet.Layout.SetScenarioList(list);
  Touch;
  Result := '';
end;

function TMainForm.ShowScenario(i: Integer): string;
var
  list: TScenarioArray;
  one: TScenarioCell;
  d: Double;
  fs: TFormatSettings;
begin
  list := ActiveSheet.Layout.ScenarioList;
  if (i < 0) or (i > High(list)) then exit('There is no such scenario.');
  if ActiveSheet.Layout.Protection <> '' then exit('The sheet is protected.');
  fs := DefaultFormatSettings;
  fs.DecimalSeparator := '.';
  RememberAll('Show Scenario');
  for one in list[i].Cells do
    if one.Value = '' then ActiveSheet.Put(one.R, one.C, '')
    else if TryStrToFloat(one.Value, d, fs) then ActiveSheet.Put(one.R, one.C, one.Value)
    else ActiveSheet.Put(one.R, one.C, '''' + one.Value);
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
  UpdateBar;
  Result := '';
end;

procedure TMainForm.DeleteScenario(i: Integer);
var
  list: TScenarioArray;
begin
  list := ActiveSheet.Layout.ScenarioList;
  if (i < 0) or (i > High(list)) then exit;
  RememberAll('Delete Scenario');
  Delete(list, i, 1);
  ActiveSheet.Layout.SetScenarioList(list);
  Touch;
end;

procedure TMainForm.DoScenarios;
var
  names: TStringList;
  s: TScenario;
  pick: Integer;
  title, msg, cells: string;
  sel: TRect;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  names := TStringList.Create;
  pick := 0;
  title := '';
  try
    repeat
      names.Clear;
      for s in ActiveSheet.Layout.ScenarioList do names.Add(s.Name);
      sel := Trimmed(FGrid.Selection);
      cells := GridColumnLetters(sel.Left) + IntToStr(sel.Top + 1);
      if (sel.Right > sel.Left) or (sel.Bottom > sel.Top) then
        cells := cells + ':' + GridColumnLetters(sel.Right) + IntToStr(sel.Bottom + 1);
      msg := '';
      case ScenarioDialog(Self, names, cells, pick, title) of
        1: msg := ShowScenario(pick);
        2: DeleteScenario(pick);
        3:
          begin
            msg := AddScenario(title);
            if msg = '' then begin pick := names.IndexOf(title); title := ''; end;
          end;
      else
        break;
      end;
      if msg <> '' then MessageForm(Self, 'Scenarios', msg, ['OK']);
    until False;
  finally
    names.Free;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoDataTable;
var
  rowCell, colCell, msg: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  rowCell := '';
  colCell := '';
  repeat
    if not DataTableDialog(Self, rowCell, colCell) then break;
    msg := MakeDataTable(rowCell, colCell);
    if msg <> '' then MessageForm(Self, 'Data Table', msg, ['OK']);
  until msg = '';
  FGrid.SetFocus;
end;

{ the block with its headings that Subtotals works on: the selection, or the data around the cell }
function TMainForm.SubtotalBlock: TRange;
var
  sel: TRect;
begin
  sel := Trimmed(FGrid.Selection);
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then Result := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
  else Result := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
end;

{ key and cols count from the block's first column; func is a SUBTOTAL number; key < 0 only takes the totals out }
function TMainForm.Subtotals(g: TRange; key, func: Integer; const cols: array of Integer): string;
var
  i, gone: Integer;
  at: array of Integer;
begin
  Result := '';
  RememberAll('Subtotals');
  gone := RemoveSubtotalRows(ActiveSheet, g);
  if key >= 0 then
  begin
    SetLength(at, Length(cols));
    for i := 0 to High(cols) do at[i] := g.C1 + cols[i];
    Result := AddSubtotalRows(ActiveSheet, g, g.C1 + key, func, at);
  end
  else if gone = 0 then Result := 'There are no subtotals here';
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.DoSubtotals;
var
  g: TRange;
  names, chosen: TStringList;
  i, key, func: Integer;
  cols: array of Integer;
  removeAll: Boolean;
  msg, s: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  g := SubtotalBlock;
  if g.R2 <= g.R1 then begin FStatus.RightText := 'Put the cursor in a block of data with a row of headings'; Exit; end;
  names := TStringList.Create;
  chosen := TStringList.Create;
  try
    for i := g.C1 to g.C2 do
    begin
      s := Model.CellText(g.R1 - 1, i - 1);
      if s = '' then s := 'Column ' + GridColumnLetters(i - 1);
      names.Add(Copy(s, 1, 30));
    end;
    key := 0;
    func := 0;
    chosen.Add(IntToStr(g.C2 - g.C1));      { usually the figures are at the right }
    if not SubtotalDialog(Self, names, key, func, chosen, removeAll) then Exit;
    if removeAll then msg := Subtotals(g, -1, 9, [])
    else
    begin
      SetLength(cols, chosen.Count);
      for i := 0 to chosen.Count - 1 do cols[i] := StrToInt(chosen[i]);
      msg := Subtotals(g, key, SubtotalNames[func].Code, cols);
    end;
    if msg <> '' then FStatus.RightText := msg;
  finally
    names.Free;
    chosen.Free;
  end;
end;

{ ---------------------------------------------------------------- Remove Duplicates, Text to Columns }

procedure TMainForm.DoRemoveDuplicates;
var
  sel: TRect;
  g: TRange;
  names, chosen: TStringList;
  header: Boolean;
  cols: array of Integer;
  i: Integer;
  s: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
  else g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  if g.R2 <= g.R1 then begin FStatus.RightText := 'There is nothing to compare here'; Exit; end;
  header := GuessHeader(ActiveSheet, g);
  names := TStringList.Create;
  chosen := TStringList.Create;
  try
    for i := g.C1 to g.C2 do
    begin
      s := 'Column ' + GridColumnLetters(i - 1);
      if header and (Model.CellText(g.R1 - 1, i - 1) <> '') then s := s + ' - ' + Copy(Model.CellText(g.R1 - 1, i - 1), 1, 30);
      names.Add(s);
    end;
    if not DuplicatesDialog(Self, names, header, chosen) then Exit;
    SetLength(cols, chosen.Count);
    for i := 0 to chosen.Count - 1 do cols[i] := g.C1 + StrToInt(chosen[i]);
    RemoveDuplicatesIn(g, cols, header);
  finally
    names.Free;
    chosen.Free;
  end;
end;

procedure TMainForm.RemoveDuplicatesIn(const g: TRange; const cols: array of Integer; header: Boolean);
var
  n: Integer;
  msg: string;
begin
  RememberAll('Remove duplicates');
  n := RemoveDuplicateRows(ActiveSheet, g, cols, header, msg);
  FCalc.Recalc;
  Model.Changed;
  if n > 0 then Touch;
  UpdateBar;
  UpdateStatus;
  if msg <> '' then FStatus.RightText := msg
  else if n = 0 then FStatus.RightText := 'No duplicates found'
  else if n = 1 then FStatus.RightText := '1 duplicate row removed'
  else FStatus.RightText := IntToStr(n) + ' duplicate rows removed';
end;

{ Data > Flash Fill: the empty cells of the cursor's column, made from the columns beside it the way the typed ones
  were.  '' when some were filled, else why not. }
function TMainForm.FlashFillColumn: string;
var
  g: TRange;
  r, c, col, n, skip, filled: Integer;
  rows: array of TFlashRow;
  given: array of string;
  results: TFlashRow;
  ok: Boolean;
  cell: TCell;
  s: string;

  function Try_(from: Integer): Boolean;
  var
    i: Integer;
    rs: array of TFlashRow;
    gs: array of string;
  begin
    SetLength(rs, Length(rows) - from);
    SetLength(gs, Length(rows) - from);
    for i := from to High(rows) do
    begin
      rs[i - from] := rows[i];
      gs[i - from] := given[i];
    end;
    Result := FlashFill(rs, gs, results);
    if Result then skip := from;
  end;

begin
  Result := '';
  if FGrid.Editing then FGrid.CommitEdit;
  col := FGrid.Col + 1;
  g := CurrentRegion(ActiveSheet, FGrid.Row + 1, col);
  if (g.C1 = g.C2) or (g.R2 = g.R1) then exit('Flash Fill goes by the columns beside: type an example next to your data first.');
  n := Min(g.R2 - g.R1 + 1, 100000);
  SetLength(rows, n);
  SetLength(given, n);
  filled := 0;
  for r := 0 to n - 1 do
  begin
    SetLength(rows[r], g.C2 - g.C1);
    skip := 0;
    for c := g.C1 to g.C2 do
      if c = col then
      begin
        given[r] := Model.CellText(g.R1 + r - 1, c - 1);
        if given[r] <> '' then Inc(filled);
      end
      else
      begin
        rows[r][skip] := Model.CellText(g.R1 + r - 1, c - 1);
        Inc(skip);
      end;
  end;
  if filled = 0 then exit('Type one or two examples in this column, then ask again.');
  skip := 0;
  { a first line that is only a heading takes no part; when the examples do not agree with it, it is one }
  ok := Try_(0);
  if not ok and (given[0] <> '') and (filled > 1) then ok := Try_(1);
  if not ok then exit('No pattern was found. Another example or two may help.');
  RememberAll('Flash Fill');
  for r := 0 to High(results) do
    if results[r] <> '' then
    begin
      s := results[r];
      { text that would be read as a formula stays text }
      if s[1] in ['=', '''', '+'] then s := '''' + s;
      cell := ActiveSheet.Find(g.R1 + skip + r, col);
      if (cell = nil) or (cell.Raw = '') then ActiveSheet.Put(g.R1 + skip + r, col, s);
    end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.DoFlashFill;
var
  msg: string;
begin
  msg := FlashFillColumn;
  if msg <> '' then FStatus.RightText := msg;
  FGrid.SetFocus;
end;

{ Data > Consolidate: the result goes where the cursor is.  '' when it did, else why not }
function TMainForm.Consolidated(const refs: string; func: TConsFunc; byTop, byLeft: Boolean): string;
var
  areas: array[0..63] of TConsArea;
  used: array of TConsArea;
  cons: TConsGrid;
  n, i, j, r0, c0: Integer;
  cell: TCell;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  Result := ParseAreas(FBook, ActiveSheet, refs, areas, n);
  if Result <> '' then exit;
  SetLength(used, n);
  for i := 0 to n - 1 do used[i] := areas[i];
  FCalc.Recalc;
  Result := Consolidate(used, func, byTop, byLeft, cons);
  if Result <> '' then exit;
  r0 := FGrid.Row + 1;
  c0 := FGrid.Col + 1;
  if (r0 + High(cons) > MaxRow) or (c0 + High(cons[0]) > MaxCol) then exit('The result does not fit below and right of this cell.');
  RememberAll('Consolidate');
  for i := 0 to High(cons) do
    for j := 0 to High(cons[i]) do
    begin
      cell := ActiveSheet.Find(r0 + i, c0 + j);
      if (cons[i, j] <> '') then ActiveSheet.Put(r0 + i, c0 + j, cons[i, j])
      else if cell <> nil then ActiveSheet.Put(r0 + i, c0 + j, '');
    end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.DoConsolidate;
var
  msg: string;
  sel: TRect;
  i, r, c: Integer;
  held: Boolean;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  { a result over entries asks first: how far it reaches is only known afterwards, so the cell itself is looked at }
  repeat
    if not ConsolidateDialog(Self, FConsRefs, FConsFunc, FConsTop, FConsLeft) then break;
    msg := Consolidated(FConsRefs, FConsFunc, FConsTop, FConsLeft);
    if msg <> '' then MessageForm(Self, 'Consolidate', msg, ['OK']);
  until msg = '';
  FGrid.SetFocus;
end;

{ Insert > Sparklines: one for each row of the data when the cells to draw in stand in a column, else one for each
  column.  '' when made, else why not }
function TMainForm.AddSparklines(const data, at: string; kind: Integer; ends, negative: Boolean): string;
var
  area: array[0..0] of TConsArea;
  where_: array[0..0] of TConsArea;
  n, i, count: Integer;
  d: TSparkline;
  g, p: TRange;
  byRow: Boolean;
begin
  if Pos('!', at) > 0 then exit('The cells to draw in are on this sheet: give them without a sheet name.');
  Result := ParseAreas(FBook, ActiveSheet, data, area, n);
  if Result = '' then Result := ParseAreas(FBook, ActiveSheet, at, where_, n);
  if Result <> '' then exit;
  g := area[0].Block;
  p := where_[0].Block;
  if (p.C1 <> p.C2) and (p.R1 <> p.R2) then exit('Draw in one row or one column of cells.');
  if (p.R1 <> p.R2) then byRow := True
  else if p.C1 <> p.C2 then byRow := False
  else byRow := g.R1 = g.R2;
  if byRow then count := p.R2 - p.R1 + 1 else count := p.C2 - p.C1 + 1;
  if count > 5000 then exit('That is too many sparklines.');
  if (byRow and (g.R2 - g.R1 + 1 <> count)) or (not byRow and (g.C2 - g.C1 + 1 <> count)) then
    exit('The data has to have one row, or one column, for each cell drawn in.');
  RememberAll('Sparklines');
  d := Default(TSparkline);
  d.Kind := TSparkKind(kind);
  d.Color := $376092;
  d.MarkColor := $C0392B;
  if ends then d.Marks := [smHigh, smLow];
  if negative then Include(d.Marks, smNegative);
  for i := 0 to count - 1 do
  begin
    if byRow then
    begin
      d.Row := p.R1 + i;
      d.Col := p.C1;
      d.Data := ChartRef(area[0].Sheet.SheetId, g.R1 + i, g.C1, g.R1 + i, g.C2);
    end
    else
    begin
      d.Row := p.R1;
      d.Col := p.C1 + i;
      d.Data := ChartRef(area[0].Sheet.SheetId, g.R1, g.C1 + i, g.R2, g.C1 + i);
    end;
    ActiveSheet.Layout.AddSpark(d);
  end;
  Model.Changed;
  Touch;
  UpdateStatus;
end;

procedure TMainForm.DoSparklines;
var
  sel: TRect;
  data, at, msg: string;
  kind: Integer;
  ends, negative: Boolean;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  data := '';
  at := '';
  { a block of numbers is selected: the column to its right is offered }
  if (sel.Right > sel.Left) and (sel.Right + 1 < MaxCol) then
  begin
    data := CellAddress(sel.Top, sel.Left) + ':' + CellAddress(sel.Bottom, sel.Right);
    at := CellAddress(sel.Top, sel.Right + 1);
    if sel.Bottom > sel.Top then at := at + ':' + CellAddress(sel.Bottom, sel.Right + 1);
  end
  else at := CellAddress(sel.Top, sel.Left);
  kind := 0;
  ends := False;
  negative := True;
  repeat
    if not SparklineDialog(Self, data, at, kind, ends, negative) then break;
    msg := AddSparklines(data, at, kind, ends, negative);
    if msg <> '' then MessageForm(Self, 'Sparklines', msg, ['OK']);
  until msg = '';
  FGrid.SetFocus;
end;

procedure TMainForm.DoRemoveSparklines;
var
  sel: TRect;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := FGrid.Selection;
  RememberAll('Remove Sparklines');
  if ActiveSheet.Layout.RemoveSparks(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1) = 0 then
  begin
    DoUndo(False);
    FStatus.RightText := 'There are no sparklines in the selected cells';
    exit;
  end;
  Model.Changed;
  Touch;
end;

type
  PSpellCells = ^TSpellCells;
  TSpellCells = record
    Area: TRange;
    Keys: array of Int64;       { row and column of each text cell, in no order }
    Count: Integer;
  end;

procedure GatherText(cell: TCell; data: Pointer);
var
  p: PSpellCells;
begin
  p := PSpellCells(data);
  { text is a cell that begins with a label mark }
  if (cell.Formula <> nil) or (cell.Raw = '') or not (cell.Raw[1] in ['''', '"', '^']) then exit;
  if (cell.Row < p^.Area.R1) or (cell.Row > p^.Area.R2) or (cell.Col < p^.Area.C1) or (cell.Col > p^.Area.C2) then exit;
  if p^.Count >= Length(p^.Keys) then SetLength(p^.Keys, p^.Count * 2 + 64);
  p^.Keys[p^.Count] := (Int64(cell.Row) shl 20) or cell.Col;
  Inc(p^.Count);
end;

procedure SortKeys(var a: array of Int64; lo, hi: Integer);
var
  i, j: Integer;
  m, t: Int64;
begin
  i := lo; j := hi; m := a[(lo + hi) div 2];
  repeat
    while a[i] < m do Inc(i);
    while a[j] > m do Dec(j);
    if i <= j then
    begin
      t := a[i]; a[i] := a[j]; a[j] := t;
      Inc(i); Dec(j);
    end;
  until i > j;
  if lo < j then SortKeys(a, lo, j);
  if i < hi then SortKeys(a, i, hi);
end;

{ Data > Spelling: the text cells of the selection, or of the whole sheet when one cell is selected.  Returns what to
  say at the end. }
function TMainForm.CheckSpelling: string;
var
  sel: TRect;
  cells: TSpellCells;
  i, k, r, c, shift, asked, fixed: Integer;
  words: TSpellWords;
  cell: TCell;
  text_, change, word: string;
  answer: TSpellAnswer;
  list, always: TStringList;
  kept: Boolean;
  mark: Char;
  fmt: TCellFormat;

  procedure Replace_(const with_: string);
  begin
    if not kept then
    begin
      RememberAll('Spelling');
      kept := True;
    end;
    text_ := Copy(text_, 1, words[k].Start + shift - 1) + with_ + Copy(text_, words[k].Start + shift + words[k].Len, MaxInt);
    Inc(shift, Length(with_) - words[k].Len);
    cell := ActiveSheet.Find(r, c);
    mark := cell.Raw[1];
    fmt := cell.Fmt;
    ActiveSheet.Put(r, c, mark + text_).Fmt := fmt;
    Inc(fixed);
  end;

begin
  if FGrid.Editing then FGrid.CommitEdit;
  if FSpeller = nil then FSpeller := TSpeller.Create(IncludeTrailingPathDelimiter(QueryDir) + 'words.txt');
  Result := FSpeller.Open;
  if Result <> '' then exit;
  sel := Trimmed(FGrid.Selection);
  cells := Default(TSpellCells);
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then cells.Area := NormRange(1, 1, MaxRow, MaxCol)
  else cells.Area := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  ActiveSheet.EachCell(@GatherText, @cells);
  if cells.Count > 1 then SortKeys(cells.Keys, 0, cells.Count - 1);
  asked := 0;
  fixed := 0;
  kept := False;
  list := TStringList.Create;
  always := TStringList.Create;          { word=what it is always fixed to }
  always.CaseSensitive := True;
  try
    for i := 0 to cells.Count - 1 do
    begin
      r := Integer(cells.Keys[i] shr 20);
      c := Integer(cells.Keys[i] and $FFFFF);
      cell := ActiveSheet.Find(r, c);
      if (cell = nil) or (ActiveSheet.Layout.IsProtected and not ActiveSheet.Layout.StyleOf(r, c).Unlocked) then continue;
      text_ := Copy(cell.Raw, 2, MaxInt);
      words := SpellWords(text_);
      shift := 0;
      for k := 0 to High(words) do
      begin
        word := words[k].Text;
        if always.IndexOfName(word) >= 0 then
        begin
          Replace_(always.Values[word]);
          continue;
        end;
        if FSpeller.Good(word) then continue;
        FSpeller.Suggest(word, list);
        Inc(asked);
        if Assigned(OnAskSpelling) then answer := OnAskSpelling(word, list, change)
        else
        begin
          FGrid.SelectCell(r - 1, c - 1);
          answer := SpellDialog(Self, word, CellAddress(r - 1, c - 1), text_, list, change);
        end;
        case answer of
          saClose: exit('Spelling stopped');
          saIgnoreAll: FSpeller.IgnoreAll(word);
          saAdd: FSpeller.Add(word);
          saReplace: Replace_(change);
          saReplaceAll:
            begin
              always.Add(word + '=' + change);
              Replace_(change);
            end;
        end;
      end;
    end;
    if asked = 0 then Result := 'No spelling mistakes found'
    else Result := 'Spelling checked: ' + IntToStr(fixed) + ' changed';
  finally
    list.Free;
    always.Free;
    if fixed > 0 then
    begin
      FCalc.Recalc;
      Model.Changed;
      Touch;
      UpdateBar;
    end;
  end;
end;

procedure TMainForm.DoSpelling;
var
  msg: string;
begin
  msg := CheckSpelling;
  UpdateStatus;
  if (Pos('needs', msg) > 0) or (Pos('cannot', msg) > 0) then MessageForm(Self, 'Spelling', msg, ['OK'])
  else FStatus.RightText := msg;
  FGrid.SetFocus;
end;

procedure TMainForm.DoTextColumns;
var
  sel: TRect;
  g: TRange;
  seps, sample: string;
  together: Boolean;
  r: Integer;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  if sel.Left <> sel.Right then begin FStatus.RightText := 'Select cells of one column first'; Exit; end;
  g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  sample := '';
  for r := sel.Top to sel.Bottom do
    if (sample = '') then sample := Model.CellText(r, sel.Left);
  if sample = '' then begin FStatus.RightText := 'There is no text here to cut up'; Exit; end;
  if not SplitDialog(Self, sample, seps, together) then Exit;
  if (SplitWouldCover(ActiveSheet, g, seps, together) > 0) and
     (MessageDlg('Text to Columns', 'Cells to the right already hold something. Write over them?', mtConfirmation, [mbOK, mbCancel], 0) <> mrOk) then Exit;
  SplitIn(g, seps, together);
end;

procedure TMainForm.SplitIn(const g: TRange; const seps: string; together: Boolean);
begin
  RememberAll('Text to Columns');
  SplitColumn(ActiveSheet, g, seps, together);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

{ one decimal place more or fewer for the selection, going by the format of the active cell (of its value, when it has none) }
procedure TMainForm.ShiftDecimals(delta: Integer);
var
  st: TCellStyle;
  code, s: string;
  p, n: Integer;
  v: Double;
  fs: TFormatSettings;
begin
  st := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  code := st.NumFmt;
  if (code = '') or SameText(code, 'General') then
  begin
    n := 0;
    fs := DefaultFormatSettings;
    fs.DecimalSeparator := '.';
    s := Model.CellText(FGrid.Row, FGrid.Col);
    if TryStrToFloat(s, v, fs) and (Pos('E', UpperCase(s)) = 0) then
    begin
      p := Pos('.', s);
      if p > 0 then n := Length(s) - p;
    end;
    n := Max(0, Min(30, n + delta));
    code := '0';
    if n > 0 then code := '0.' + StringOfChar('0', n);
  end
  else code := ChangeDecimals(code, delta);
  if code <> st.NumFmt then ApplyNumberFormat(code);
  UpdateBar;
end;

procedure TMainForm.SizeBegin(Sender: TObject);
begin
  if FUndo <> nil then FUndo.RememberSizes('Column width or row height', ActiveSheet);
end;

function TMainForm.OriginSheet: Integer;
begin
  if FFxSheet >= 0 then Result := FFxSheet else Result := FCurrent;
end;

{ the name of a sheet as written in a formula: quoted when it is not plain }
function TMainForm.SheetRefName(i: Integer): string;
var
  k: Integer;
  plain: Boolean;
begin
  Result := FBook.Names[i];
  plain := Result <> '';
  for k := 1 to Length(Result) do
    if not (Result[k] in ['A'..'Z', 'a'..'z', '0'..'9', '_']) then plain := False;
  if plain and (Result[1] in ['0'..'9']) then plain := False;
  if not plain then Result := '''' + StringReplace(Result, '''', '''''', [rfReplaceAll]) + '''';
end;

{ the formula typed for another sheet is done: it goes to its cell, and that sheet is shown again }
procedure TMainForm.EndForeign(commit: Boolean);
var
  sh, r, c: Integer;
  txt: string;
begin
  if FFxSheet < 0 then Exit;
  sh := FFxSheet; r := FFxR; c := FFxC;
  txt := FFx.Text;
  if FFxBook <> nil then
  begin
    ParkDocument;
    FGrid.Model := nil;
    FetchDocument(FDocs.IndexOf(FFxBook));
    FFxBook := nil;
    ShowDocument;
  end;
  FFxSheet := -1;
  FPtLen := -1;
  FGrid.EndPoint;
  FGrid.SetHighlights([]);
  SelectSheet(sh);
  FGrid.SelectCell(r, c);
  ActiveControl := FGrid;
  if commit then
  begin
    Model.SetCellText(r, c, txt);
    FGrid.SetFocus;
    FGrid.SelectCell(r + 1, c);
  end
  else
  begin
    UpdateBar;
    FGrid.SetFocus;
  end;
end;

procedure TMainForm.Touch;
var
  note: string;
begin
  FModified := True;
  Inc(FEdits);
  KeepFollowed;
  { table columns are called what their header cells say, and formulas that name them follow }
  if (FBook <> nil) and FBook.SyncTables then
  begin
    FCalc.Recalc;
    FGrid.Invalidate;
    UpdateBar;
  end;
  UpdateTitle;
  if (FBook <> nil) and ((FBook.ExternalCount > 0) or (FDocs.Count > 1)) then
  begin
    RefreshLinks;
    note := ClosedSourceNote;
    if note <> '' then FStatus.RightText := note;
  end;
end;

procedure TMainForm.UpdateTitle;
var
  n: string;
begin
  if FFile = '' then n := 'Untitled' else n := ExtractFileName(FFile);
  if FModified then n := n + ' *';
  Caption := n + ' - ' + AppName_;
  FMenu.SaveShown := True;
  FMenu.SaveAlert := FModified;
  UpdateBooks;
end;

procedure TMainForm.SheetEdited(Sender: TObject);
begin
  QueueEvent(meChange, Rect(Model.EditedC, Model.EditedR, Model.EditedC, Model.EditedR));
  ClearTrace;
  WrapIfBroken;
  ReadTyped;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

{ ---------------------------------------------------------------- the formula bar and status }

function CellAddress(r, c: Integer): string;
begin
  Result := GridColumnLetters(c) + IntToStr(r + 1);
end;

procedure TMainForm.UpdateBar;
var
  sel: TRect;
  s: string;
  st: TCellStyle;
  a: TArrayPlace;
begin
  if (Model = nil) or (FFxSheet >= 0) then Exit;
  if not FGrid.Editing then begin FTyped := ''; if FComplete <> nil then FComplete.Close; end;
  sel := FGrid.Selection;
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then s := CellAddress(FGrid.Row, FGrid.Col)
  else s := CellAddress(sel.Top, sel.Left) + ':' + CellAddress(sel.Bottom, sel.Right);
  FName.Text := s;
  FSettingFx := True;
  if ActiveSheet.Layout.IsProtected and ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1).HideFormula then
    FFx.Text := ''
  else
    FFx.Text := Model.EditText(FGrid.Row, FGrid.Col);
  if not FFx.Focused and ArrayOf(ActiveSheet.Find(FGrid.Row + 1, FGrid.Col + 1), a) and not a.Spill then FFx.Text := '{' + FFx.Text + '}';
  FSettingFx := False;
  st := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  FBtnB.Down := st.Bold;
  FBtnI.Down := st.Italic;
  FBtnU.Down := st.Underline;
  if st.FontName = '' then FFontBox.Text := Theme.SansName else FFontBox.Text := st.FontName;
  FFontBox.ItemIndex := FFontBox.Items.IndexOf(FFontBox.Text);
  if st.FontSize > 0 then FSizeBox.Text := FormatFloat('0.#', st.FontSize) else FSizeBox.Text := '11';
end;

type
  TSumCtx = record
    R1, C1, R2, C2: Integer;
    Count, Nums: Integer;
    Sum: Double;
    Sheet: TSheet;
  end;
  PSumCtx = ^TSumCtx;

procedure SumVisit(cell: TCell; data: Pointer);
var
  p: PSumCtx;
  d: Double;
  v: TValue;
begin
  p := PSumCtx(data);
  if (cell.Row < p^.R1) or (cell.Row > p^.R2) or (cell.Col < p^.C1) or (cell.Col > p^.C2) then Exit;
  if (cell.Formula = nil) and (cell.Raw = '') then Exit;
  if FilteredOut(p^.Sheet, cell.Row) then Exit;
  Inc(p^.Count);
  if cell.Formula <> nil then
  begin
    v := cell.Val;
    if (v.Kind = vkNum) and not v.IsBool then begin Inc(p^.Nums); p^.Sum := p^.Sum + v.Num; end;
  end
  else if IsNumberLiteral(cell.Raw, d) then begin Inc(p^.Nums); p^.Sum := p^.Sum + d; end;
end;

procedure TMainForm.UpdateStatus;
var
  sel: TRect;
  ctx: TSumCtx;
  s: string;
  i: Integer;
begin
  if Model = nil then Exit;
  sel := FGrid.Selection;
  ctx.R1 := sel.Top + 1; ctx.C1 := sel.Left + 1; ctx.R2 := sel.Bottom + 1; ctx.C2 := sel.Right + 1;
  ctx.Count := 0; ctx.Nums := 0; ctx.Sum := 0;
  ctx.Sheet := ActiveSheet;
  if (sel.Right > sel.Left) or (sel.Bottom > sel.Top) or (FGrid.AreaCount > 1) then
  begin
    for i := 0 to FGrid.AreaCount - 1 do
    begin
      sel := FGrid.AreaAt(i);
      ctx.R1 := sel.Top + 1; ctx.C1 := sel.Left + 1; ctx.R2 := sel.Bottom + 1; ctx.C2 := sel.Right + 1;
      ActiveSheet.EachCell(@SumVisit, @ctx);
    end;
    s := 'Count ' + IntToStr(ctx.Count);
    if ctx.Nums > 0 then s := s + '    Sum ' + GeneralText(ctx.Sum) + '    Average ' + FormatFloat('0.######', ctx.Sum / ctx.Nums);
  end
  else
    s := '';
  FStatus.LeftText := FBook.Names[FCurrent];
  if FGrid.Zoom <> 100 then FStatus.LeftText := FStatus.LeftText + '    ' + IntToStr(FGrid.Zoom) + '%';
  FStatus.RightText := s;
  if (s = '') and (ActiveSheet.Layout.PivotAt(FGrid.Row + 1, FGrid.Col + 1) >= 0) then
    FStatus.RightText := 'Pivot table: Data > Refresh Pivot Table after the data changes';
  if (s = '') and (ActiveSheet.Layout.QueryCount > 0) then
  begin
    ctx.Count := ActiveSheet.Layout.QueryAt(FGrid.Row + 1, FGrid.Col + 1);
    if ctx.Count >= 0 then FStatus.RightText := QueryNotes(FCurrent, ctx.Count);
  end;
  if (s = '') and (LinkAddress <> '') then
    FStatus.RightText := 'Link: ' + Copy(LinkAddress, 1, 80) + '   (Ctrl+click to open)';
  if (FStatus.RightText = '') and (ActiveSheet.Layout.RunCount > 0) then
  begin
    ctx.Count := ActiveSheet.Layout.RunAt(FGrid.Row + 1, FGrid.Col + 1);
    if ctx.Count >= 0 then
      FStatus.RightText := 'Filled by "' + ActiveSheet.Layout.HelperRun(ctx.Count).Caption + '": Helpers > Run Again';
  end;
end;

procedure TMainForm.GridSelect(Sender: TObject);
begin
  Model.ActiveR := FGrid.Row;
  Model.ActiveC := FGrid.Col;
  UpdateBar;
  UpdateStatus;
  if (FGrid.Selection <> FLastSelect) or (ActiveSheet.SheetId <> FLastSelectSheet) then
  begin
    FLastSelect := FGrid.Selection;
    FLastSelectSheet := ActiveSheet.SheetId;
    QueueEvent(meSelect, FGrid.Selection);
  end;
end;

procedure TMainForm.FxKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Shift = []) and FComplete.HandleKey(Key) then begin Key := 0; Exit; end;
  if (Key = VK_RETURN) or (Key = VK_ESCAPE) then FComplete.Close;
  PointKeys(FFx, Key);
  if (FFxSheet >= 0) and ((Key = VK_RETURN) or (Key = VK_ESCAPE)) then
  begin
    EndForeign(Key = VK_RETURN);
    Key := 0;
    Exit;
  end;
  if (Key = VK_RETURN) and (ssCtrl in Shift) and (ssShift in Shift) then
  begin
    Key := 0;
    EnterArray(FFx.Text);
    Exit;
  end;
  if Key = VK_RETURN then
  begin
    Key := 0;
    Model.SetCellText(FGrid.Row, FGrid.Col, Unbraced(FFx.Text));
    FGrid.SetFocus;
    FGrid.SelectCell(FGrid.Row + 1, FGrid.Col);
  end
  else if Key = VK_ESCAPE then
  begin
    Key := 0;
    UpdateBar;
    FGrid.SetFocus;
  end;
end;

function TMainForm.ParseAddress(const s: string; out r, c: Integer): Boolean;
var
  i: Integer;
  t: string;
begin
  t := UpperCase(Trim(StringReplace(s, '$', '', [rfReplaceAll])));
  i := 1;
  c := 0;
  while (i <= Length(t)) and (t[i] in ['A'..'Z']) do begin c := c * 26 + Ord(t[i]) - 64; Inc(i); end;
  r := StrToIntDef(Copy(t, i, 12), 0);
  Result := (c >= 1) and (c <= MaxCol) and (r >= 1) and (r <= MaxRow);
  Dec(r); Dec(c);
end;

procedure TMainForm.NameKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
var
  p: Integer;
  a, b: string;
  r1, c1, r2, c2: Integer;
  g: TRange;
  before: TSheetSnap;
  named: TSheet;
begin
  if Key = VK_ESCAPE then begin Key := 0; UpdateBar; FGrid.SetFocus; Exit; end;
  if Key <> VK_RETURN then Exit;
  Key := 0;
  p := Pos(':', FName.Text);
  if p = 0 then
  begin
    if ParseAddress(FName.Text, r1, c1) then FGrid.SelectCell(r1, c1)
    else if FBook.FindName(ActiveSheet, Trim(FName.Text), named, g) then
    begin
      if named <> ActiveSheet then ShowSheet(FBook.IndexOf(named));
      FGrid.SelectCell(g.R1 - 1, g.C1 - 1);
      FGrid.SelectCell(g.R2 - 1, g.C2 - 1, True);
    end
    else if IsValidName(Trim(FName.Text)) then
    begin
      { a new name typed in the name box: it stands for the selected cells }
      g := NormRange(FGrid.Selection.Top + 1, FGrid.Selection.Left + 1, FGrid.Selection.Bottom + 1, FGrid.Selection.Right + 1);
      before := FUndo.LayoutSnap(ActiveSheet);
      ActiveSheet.SetName(Trim(FName.Text), g);
      FUndo.Keep('Range name', ActiveSheet, before);
      FCalc.Recalc;
      Model.Changed;
      Touch;
      FStatus.RightText := UpperCase(Trim(FName.Text)) + ' names these cells';
    end;
  end
  else
  begin
    a := Copy(FName.Text, 1, p - 1);
    b := Copy(FName.Text, p + 1, MaxInt);
    if ParseAddress(a, r1, c1) and ParseAddress(b, r2, c2) then
    begin
      FGrid.SelectCell(r1, c1);
      FGrid.SelectCell(r2, c2, True);
    end;
  end;
  FGrid.SetFocus;
end;

{ ---------------------------------------------------------------- editing commands }

procedure TMainForm.CopySelection(cut: Boolean);
var
  sel: TRect;
  r, n: Integer;
begin
  if FGrid.SelectedObject >= 0 then
  begin
    if Model.ButtonOf(FGrid.SelectedObject) >= 0 then begin FStatus.RightText := 'A form control cannot be copied'; exit; end;
    if Model.SlicerOf(FGrid.SelectedObject) >= 0 then begin FStatus.RightText := 'A slicer cannot be copied'; exit; end;
    CopyOneChart(FGrid.SelectedObject, cut);
    Exit;
  end;
  FHasChartClip := False;
  if cut and not OneAreaOnly('Cut') then Exit;
  if not cut and not OneAreaOnly('Copy') then Exit;
  sel := FGrid.Selection;
  FClipRows := (sel.Left = 0) and (sel.Right >= Model.ColCount - 1);
  FClipCols := (sel.Top = 0) and (sel.Bottom >= Model.RowCount - 1) and not FClipRows;
  sel := Trimmed(FGrid.Selection);
  if Int64(sel.Bottom - sel.Top + 1) * (sel.Right - sel.Left + 1) > 1000000 then
  begin
    MessageDlg('Copy', 'That is too much to copy.', mtInformation, [mbOK], 0);
    Exit;
  end;
  SetLength(FClipShown, sel.Bottom - sel.Top + 1);
  n := 0;
  for r := sel.Top + 1 to sel.Bottom + 1 do
    if cut or not FilteredOut(ActiveSheet, r) then
    begin
      FClipShown[n] := r;
      Inc(n);
    end;
  SetLength(FClipShown, n);
  if n = 0 then exit;
  if n = sel.Bottom - sel.Top + 1 then
    FClipText := RangeToCsv(ActiveSheet, sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1, #9, False)
  else
  begin
    FClipText := '';
    for r := 0 to n - 1 do
      FClipText := FClipText + TrimRight(RangeToCsv(ActiveSheet, FClipShown[r], sel.Left + 1, FClipShown[r], sel.Right + 1, #9, False)) + LineEnding;
  end;
  Clipboard.AsText := FClipText;
  FClipSheet := ActiveSheet;
  FClipRange := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  FClipCut := cut;
  FClipDoc := TObject(FDocs[FDoc]);
end;

{ the workbook what was copied is in, if it is still open and still has that sheet }
function TMainForm.ClipBook(out book: TWorkbook; out fileName: string): Boolean;
var
  i: Integer;
begin
  book := nil;
  fileName := '';
  Result := False;
  if FClipSheet = nil then Exit;
  i := FDocs.IndexOf(Pointer(FClipDoc));
  if i < 0 then Exit;
  if i = FDoc then begin book := FBook; fileName := FFile; end
  else begin book := TDocState(FDocs[i]).Book; fileName := TDocState(FDocs[i]).FileName; end;
  Result := book.IndexOf(FClipSheet) >= 0;
end;

function TMainForm.ClipElsewhere: Boolean;
var
  book: TWorkbook;
  fn: string;
begin
  Result := ClipBook(book, fn) and (book <> FBook);
end;

procedure SeekAnyFormula(cell: TCell; data: Pointer);
begin
  if cell.Formula <> nil then PBoolean(data)^ := True;
end;

{ pastes what was copied in another workbook, with its top left at (r, c).  Returns how many formulas became values }
function TMainForm.PasteAcross(const what: string; r, c: Integer; asValues, formats, contents, transposed: Boolean): Integer;
var
  a: TAcrossCopy;
  i, j, h, w, tr, tc, rh, rw: Integer;
  src: TDocState;
  fn, msg: string;
  carry: TCarry;
  into: TRange;
  has: Boolean;
begin
  Result := -1;
  a := Default(TAcrossCopy);
  if not ClipBook(a.SrcBook, fn) then Exit;
  h := Length(FClipShown);
  w := FClipRange.C2 - FClipRange.C1 + 1;
  if transposed then begin rh := w; rw := h; end else begin rh := h; rw := w; end;
  if (r + rh - 1 > MaxRow) or (c + rw - 1 > MaxCol) then begin FStatus.RightText := 'That does not fit on the sheet'; Exit; end;
  { what else is to come: merged areas and rules of the formats, validation and notes only with everything }
  carry := [];
  if formats then carry := CarryLooks;
  if formats and contents and not asValues then carry := CarryAll;
  into := NormRange(r, c, r + rh - 1, c + rw - 1);
  if carry <> [] then
  begin
    msg := CarryRefusal(FClipSheet, FClipRange, ActiveSheet, r, c, transposed, False);
    if msg <> '' then begin MessageDlg(what, msg + '.', mtInformation, [mbOK], 0); Exit; end;
  end;
  if (carry <> []) and (HasCarried(FClipSheet, FClipRange) or HasCarried(ActiveSheet, into)) then RememberAll(what)
  else Remember(what, r - 1, c - 1, r - 2 + rh, c - 2 + rw);
  a.DstBook := FBook;
  a.SrcSheet := FClipSheet;
  a.DstSheet := ActiveSheet;
  a.SrcFile := fn;
  a.DstFile := FFile;
  a.Cell := FClipRange;
  a.AsValues := asValues;
  a.Cut := FClipCut;
  a.KeptAsValue := 0;
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do
    begin
      if transposed then begin tr := r + j; tc := c + i; end
      else begin tr := r + i; tc := c + j; end;
      if contents then CopyCellAcross(a, FClipShown[i], FClipRange.C1 + j, tr, tc);
      { a style is a number of its own workbook's table: hand over what it says }
      if formats then ActiveSheet.Layout.SetStyle(tr, tc, FClipSheet.Layout.StyleOf(FClipShown[i], FClipRange.C1 + j));
    end;
  FBook.Activate;
  Result := a.KeptAsValue;
  if carry <> [] then CarryShown(r, c, transposed, carry);
  if FClipCut then
  begin
    { a cut: the source is cleared, and that is undone over there }
    src := TDocState(FClipDoc);
    src.Book.Activate;
    if src.Undo <> nil then src.Undo.RememberAll(what, FClipSheet);
    ClearBlock(FClipSheet, FClipRange);
    { (what came is here already: this only takes it off the source) }
    TakeCarried(FClipSheet, FClipRange);
    { formulas over there that named the cells now read them here, which takes a file to name }
    if FFile <> '' then
    begin
      if src.Undo <> nil then
        for i := 0 to src.Book.Count - 1 do
          if src.Book[i] <> FClipSheet then
          begin
            has := False;
            src.Book[i].EachCell(@SeekAnyFormula, @has);
            if has then src.Undo.Keep(what, src.Book[i], TSheetSnap.TakeAll(src.Book[i]), True);
          end;
      RedirectOutside(src.Book, FClipSheet, FClipRange,
        '[' + ExtractFileName(FFile) + ']' + FBook.Names[FBook.IndexOf(ActiveSheet)], r, c);
    end
    else FStatus.RightText := 'Formulas in the other workbook still look at the emptied cells: save this one before cutting';
    src.Calc.Recalc;
    src.Modified := True;
    FBook.Activate;
    FClipSheet := nil;
    RefreshLinks;
  end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
end;

{ where a copied block of h x w goes: the top left of the selection, repeated to fill a selection that holds it a whole
  number of times }
procedure TMainForm.PasteTiles(h, w: Integer; out r, c, down, across: Integer);
var
  sel: TRect;
  sh, sw: Integer;
begin
  sel := Trimmed(FGrid.Selection, 1);
  r := sel.Top + 1;
  c := sel.Left + 1;
  sh := sel.Bottom - sel.Top + 1;
  sw := sel.Right - sel.Left + 1;
  down := 1;
  across := 1;
  if (h > 0) and (w > 0) and (sh mod h = 0) and (sw mod w = 0) and (Int64(sh) * sw <= 500000) then
  begin
    down := sh div h;
    across := sw div w;
  end;
end;

{ merged areas, rules and notes of what was copied, run by run of the rows that were }
procedure TMainForm.CarryShown(r, c: Integer; transposed: Boolean; carry: TCarry);
var
  i, first: Integer;
begin
  first := 0;
  for i := 0 to High(FClipShown) do
    if (i = High(FClipShown)) or (FClipShown[i + 1] <> FClipShown[i] + 1) then
    begin
      CarryExtras(FClipSheet, NormRange(FClipShown[first], FClipRange.C1, FClipShown[i], FClipRange.C2), ActiveSheet,
        r + first * Ord(not transposed), c + first * Ord(transposed), transposed, False, carry);
      first := i + 1;
    end;
end;

function TMainForm.ClipGaps: Boolean;
begin
  Result := not FClipCut and (Length(FClipShown) < FClipRange.R2 - FClipRange.R1 + 1);
end;

procedure TMainForm.PasteInternal;
var
  r, c, i, j, h, w, down, across, ty, tx, tr, tc, pass: Integer;
  msg: string;
  st: array of Word;
  whole: TRange;
  over: Boolean;
begin
  { rows left behind by a filter: cell by cell, closed up }
  if ClipGaps and not ClipElsewhere then
  begin
    PasteSpecialWith(pwAll, False);
    exit;
  end;
  h := FClipRange.R2 - FClipRange.R1 + 1;
  w := FClipRange.C2 - FClipRange.C1 + 1;
  PasteTiles(h, w, r, c, down, across);
  if FClipCut then begin down := 1; across := 1; end;     { (moved cells go to one place) }
  whole := NormRange(r, c, r + down * h - 1, c + across * w - 1);
  if ClipElsewhere then
  begin
    i := PasteAcross('Paste', r, c, False, True, True, False);
    if i > 0 then FStatus.RightText := IntToStr(i) + ' formulas were pasted as values: save the workbook they came from to link to it';
    Exit;
  end;
  msg := '';
  for ty := 0 to down - 1 do
    for tx := 0 to across - 1 do
      if msg = '' then msg := CarryRefusal(FClipSheet, FClipRange, ActiveSheet, r + ty * h, c + tx * w, False, FClipCut);
  if msg <> '' then begin MessageDlg('Paste', msg + '.', mtInformation, [mbOK], 0); Exit; end;
  if FClipCut and (FClipSheet = ActiveSheet) then
  begin
    RememberAll('Paste');
    RememberReferring('Paste', ActiveSheet);
  end
  else if FClipCut then
  begin
    { to another sheet: both, and whatever names the cells }
    RememberAll('Paste');
    if FUndo <> nil then FUndo.Keep('Paste', FClipSheet, TSheetSnap.TakeAll(FClipSheet), True);
    RememberReferring('Paste', FClipSheet);
  end
  else
  begin
    { an area kept for Undo holds cells and looks only: merged areas and rules need the sheet whole }
    if HasCarried(FClipSheet, FClipRange) or HasCarried(ActiveSheet, whole) then
      RememberAll('Paste')
    else
      Remember('Paste', r - 1, c - 1, whole.R2 - 1, whole.C2 - 1);
  end;
  SetLength(st, h * w);
  for i := 0 to h - 1 do
    for j := 0 to w - 1 do st[i * w + j] := FClipSheet.Layout.StyleIndex(FClipRange.R1 + i, FClipRange.C1 + j);
  if FClipCut and (FClipSheet = ActiveSheet) then
    msg := MoveRange(ActiveSheet, FClipRange, r, c)
  else if FClipCut then
    msg := MoveToSheet(FClipSheet, FClipRange, ActiveSheet, r, c, FBook)
  else
  begin
    msg := '';
    { a block that lies over what was copied is written last, so that the others still find it as it was }
    for pass := 0 to 1 do
      for ty := 0 to down - 1 do
        for tx := 0 to across - 1 do
        begin
          tr := r + ty * h;
          tc := c + tx * w;
          over := (FClipSheet = ActiveSheet) and (tr <= FClipRange.R2) and (tr + h - 1 >= FClipRange.R1) and
                  (tc <= FClipRange.C2) and (tc + w - 1 >= FClipRange.C1);
          if (over <> (pass = 1)) or (msg <> '') then Continue;
          msg := CopyBetween(FClipSheet, FClipRange, ActiveSheet, tr, tc, False, False);
          if msg = '' then
          begin
            for i := 0 to h - 1 do
              for j := 0 to w - 1 do ActiveSheet.Layout.SetStyleIndex(tr + i, tc + j, st[i * w + j]);
            CarryExtras(FClipSheet, FClipRange, ActiveSheet, tr, tc, False, False, CarryAll);
          end;
        end;
  end;
  if msg <> '' then begin MessageDlg('Paste', msg, mtInformation, [mbOK], 0); Exit; end;
  if FClipCut and (FClipSheet = ActiveSheet) then     { (to another sheet, they went with the cells) }
    CarryExtras(FClipSheet, FClipRange, ActiveSheet, r, c, False, True, CarryAll);
  if FClipCut then FClipSheet := nil;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
end;

{ Insert Copied Cells: room is made at the selection (whole rows or columns for those, else the cells below move down),
  and what was copied goes into it.  After Cut the cells move there and the gap they leave closes. }
procedure TMainForm.InsertCopied;
var
  book: TWorkbook;
  fn, msg: string;
  src, gone: TRange;
  sel: TRect;
  r, c, h, w: Integer;
  rows, cols, cut, same: Boolean;
  from: TSheet;
  i: Integer;
  mark: Pointer;

  procedure No(const why: string);
  begin
    MessageDlg('Insert Copied Cells', why, mtInformation, [mbOK], 0);
  end;

begin
  if (FClipSheet = nil) or FHasChartClip or not ClipBook(book, fn) or (book <> FBook) or
     not Clipboard.HasFormat(CF_Text) or (Clipboard.AsText <> FClipText) then
  begin
    FStatus.RightText := 'Copy or cut some cells of this workbook first';
    Exit;
  end;
  src := FClipRange;
  from := FClipSheet;
  cut := FClipCut;
  h := src.R2 - src.R1 + 1;
  w := src.C2 - src.C1 + 1;
  sel := FGrid.Selection;
  r := sel.Top + 1;
  c := sel.Left + 1;
  rows := FClipRows;
  cols := FClipCols;
  if rows then c := 1;
  if cols then r := 1;
  same := from = ActiveSheet;
  if same then
  begin
    { where the copied cells will be once the room is made }
    if rows then
    begin
      if (r > src.R1) and (r <= src.R2) then begin No('That would split the rows that were copied.'); Exit; end;
      if cut and ((r = src.R1) or (r = src.R2 + 1)) then Exit;
      if r <= src.R1 then begin Inc(src.R1, h); Inc(src.R2, h); end;
    end
    else if cols then
    begin
      if (c > src.C1) and (c <= src.C2) then begin No('That would split the columns that were copied.'); Exit; end;
      if cut and ((c = src.C1) or (c = src.C2 + 1)) then Exit;
      if c <= src.C1 then begin Inc(src.C1, w); Inc(src.C2, w); end;
    end
    else if (src.C2 >= c) and (src.C1 <= c + w - 1) and (src.R2 >= r) then
    begin
      { cells move down only under the columns the room is made in }
      if (r > src.R1) or (src.C1 < c) or (src.C2 > c + w - 1) then
      begin
        No('That would move only part of what was copied.  Choose another place.');
        Exit;
      end;
      if cut and (r = src.R1) and (c = src.C1) then Exit;
      Inc(src.R1, h);
      Inc(src.R2, h);
    end
    else if cut and (c = src.C1) and (r = src.R2 + 1) then Exit;
  end;
  if FUndo = nil then mark := nil else mark := FUndo.Mark;
  RememberAll('Insert copied cells');
  RememberReferring('Insert copied cells', ActiveSheet);
  if rows then msg := InsertRows(ActiveSheet, r, h)
  else if cols then msg := InsertCols(ActiveSheet, c, w)
  else msg := InsertCells(ActiveSheet, NormRange(r, c, r + h - 1, c + w - 1), True);
  if msg <> '' then begin No(msg); DoUndo(False); Exit; end;
  { the room made may have moved what was copied }
  for i := 0 to High(FClipShown) do Inc(FClipShown[i], src.R1 - FClipRange.R1);
  FClipRange := src;
  FGrid.SelectCell(r - 1, c - 1);
  FGrid.SelectCell(r + h - 2, c + w - 2, True);
  PasteInternal;
  if cut then
  begin
    { close the gap the cells left }
    gone := src;
    if from <> ActiveSheet then
    begin
      if FUndo <> nil then FUndo.Keep('Insert copied cells', from, TSheetSnap.TakeAll(from), True);
    end
    else RememberAll('Insert copied cells');
    RememberReferring('Insert copied cells', from);
    if rows then msg := DeleteRows(from, gone.R1, gone.R2)
    else if cols then msg := DeleteCols(from, gone.C1, gone.C2)
    else msg := DeleteCells(from, gone, True);
    if msg <> '' then No(msg);
  end;
  if FUndo <> nil then FUndo.JoinAfter(mark);
  { the selection stays on what arrived }
  if cut and same and rows and (gone.R1 < r) then Dec(r, h);
  if cut and same and cols and (gone.C1 < c) then Dec(c, w);
  if cut and same and not rows and not cols and (gone.C1 = c) and (gone.R1 < r) then Dec(r, h);
  FGrid.SelectCell(r - 1, c - 1);
  FGrid.SelectCell(r + h - 2, c + w - 2, True);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
end;

{ Paste Special: what of the copied cells comes along, and optionally with rows and columns swapped; a cut counts as a copy }
procedure TMainForm.PasteSpecial;
var
  what: TPasteWhat;
  tr: Boolean;
  book: TWorkbook;
  fn: string;
begin
  if not ClipBook(book, fn) then
  begin
    FStatus.RightText := 'Copy some cells first (Paste Special works with cells copied in this program)';
    Exit;
  end;
  if not PasteSpecialDialog(Self, what, tr) then Exit;
  PasteSpecialWith(what, tr);
end;

procedure TMainForm.PasteSpecialWith(what: TPasteWhat; tr: Boolean);
var
  r, c, i, j, h, w, rh, rw: Integer;
  msg: string;
  one, into: TRange;
  carry: TCarry;
  down, across, ty, tx, r0, c0: Integer;
begin
  r := FGrid.Row + 1;
  if what = pwWidths then
  begin
    PasteWidths;
    Exit;
  end;
  if ClipElsewhere then
  begin
    { a cut counts as a copy here too }
    FClipCut := False;
    i := PasteAcross('Paste Special', r, FGrid.Col + 1, what = pwValues, what in [pwAll, pwFormats], what <> pwFormats, tr);
    if i > 0 then FStatus.RightText := IntToStr(i) + ' formulas were pasted as values: save the workbook they came from to link to it';
    Exit;
  end;
  if (FClipSheet = nil) or (FBook.IndexOf(FClipSheet) < 0) then Exit;
  h := Length(FClipShown);
  w := FClipRange.C2 - FClipRange.C1 + 1;
  if tr then begin rh := w; rw := h; end else begin rh := h; rw := w; end;
  PasteTiles(rh, rw, r, c, down, across);
  if (r + rh - 1 > MaxRow) or (c + rw - 1 > MaxCol) then begin FStatus.RightText := 'That does not fit on the sheet'; Exit; end;
  carry := [];
  if what = pwAll then carry := CarryAll;
  if what = pwFormats then carry := CarryLooks;
  into := NormRange(r, c, r + down * rh - 1, c + across * rw - 1);
  msg := '';
  if carry <> [] then
    for ty := 0 to down - 1 do
      for tx := 0 to across - 1 do
        if msg = '' then msg := CarryRefusal(FClipSheet, FClipRange, ActiveSheet, r + ty * rh, c + tx * rw, tr, False);
  if msg <> '' then begin MessageDlg('Paste Special', msg + '.', mtInformation, [mbOK], 0); Exit; end;
  if (carry <> []) and (HasCarried(FClipSheet, FClipRange) or HasCarried(ActiveSheet, into)) then RememberAll('Paste Special')
  else Remember('Paste Special', r - 1, c - 1, into.R2 - 1, into.C2 - 1);
  r0 := r;
  c0 := c;
  for ty := 0 to down - 1 do
    for tx := 0 to across - 1 do
    begin
      r := r0 + ty * rh;
      c := c0 + tx * rw;
      for i := 0 to h - 1 do
        for j := 0 to w - 1 do
        begin
          if msg <> '' then Break;
          one := NormRange(FClipShown[i], FClipRange.C1 + j, FClipShown[i], FClipRange.C1 + j);
          if what <> pwFormats then
          begin
            if tr then msg := CopyBetween(FClipSheet, one, ActiveSheet, r + j, c + i, what = pwValues, False)
            else msg := CopyBetween(FClipSheet, one, ActiveSheet, r + i, c + j, what = pwValues, False);
            if msg <> '' then Break;
          end;
          if what in [pwAll, pwFormats] then
          begin
            if tr then ActiveSheet.Layout.SetStyleIndex(r + j, c + i, FClipSheet.Layout.StyleIndex(one.R1, one.C1))
            else ActiveSheet.Layout.SetStyleIndex(r + i, c + j, FClipSheet.Layout.StyleIndex(one.R1, one.C1));
          end;
        end;
      if (msg = '') and (carry <> []) then
        CarryShown(r, c, tr, carry);
    end;
  if msg <> '' then begin MessageDlg('Paste Special', msg, mtInformation, [mbOK], 0); Exit; end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
end;

procedure TMainForm.PasteClipboard;
var
  book: TWorkbook;
  fn, txt, one: string;
  opt: TCsvOptions;
  n, nr, nc, i, j, k, p: Integer;
begin
  if FHasChartClip and Clipboard.HasFormat(ChartFormat) then
  begin
    PasteChart;
    Exit;
  end;
  if not Clipboard.HasFormat(CF_Text) then Exit;
  txt := Clipboard.AsText;
  if txt = '' then Exit;
  { what this program copied itself: formulas shift like copying in a sheet, with the looks of the cells }
  if (txt = FClipText) and ClipBook(book, fn) then
  begin
    PasteInternal;
    Exit;
  end;
  opt := DefaultCsvOptions;
  opt.Delimiter := #9;
  opt.Formulas := True;
  nr := 1;
  nc := 1;
  for i := 1 to Length(txt) do
    if txt[i] = #10 then Inc(nr);
  p := 1;
  while p <= Length(txt) do
  begin
    j := PosEx(#10, txt, p);
    if j = 0 then j := Length(txt) + 1;
    k := 1;
    for i := p to j - 1 do
      if txt[i] = #9 then Inc(k);
    nc := Max(nc, k);
    p := j + 1;
  end;
  { one value onto a selection fills it }
  one := txt;
  while (one <> '') and (one[Length(one)] in [#10, #13]) do SetLength(one, Length(one) - 1);
  if (Pos(#9, one) = 0) and (Pos(#10, one) = 0) then
  begin
    PasteTiles(1, 1, nr, nc, i, j);
    if (i > 1) or (j > 1) then
    begin
      Remember('Paste', nr - 1, nc - 1, nr + i - 2, nc + j - 2);
      n := 0;
      for k := 0 to i - 1 do
        for p := 0 to j - 1 do Inc(n, PasteText(ActiveSheet, nr + k, nc + p, one, opt));
      FCalc.RecalcChanged;
      Model.Changed;
      if n > 0 then Touch;
      UpdateBar;
      Exit;
    end;
    nr := 1;
    nc := 1;
    if txt <> one then nr := 2;
  end;
  Remember('Paste', FGrid.Row, FGrid.Col, FGrid.Row + nr - 1, FGrid.Col + nc - 1);
  n := PasteText(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1, txt, opt);
  FCalc.RecalcChanged;
  Model.Changed;
  if n > 0 then Touch;
  UpdateBar;
end;

type
  TClearCtx = record
    R1, C1, R2, C2: Integer;
    List: TList;
  end;
  PClearCtx = ^TClearCtx;

procedure ClearVisit(cell: TCell; data: Pointer);
begin
  with PClearCtx(data)^ do
    if (cell.Row >= R1) and (cell.Row <= R2) and (cell.Col >= C1) and (cell.Col <= C2) then List.Add(cell);
end;

{ the cells and looks of a block are removed }
procedure TMainForm.ClearBlock(sh: TSheet; const g: TRange);
var
  ctx: TClearCtx;
  i: Integer;
  r, c: array of Integer;
begin
  ctx.R1 := g.R1; ctx.C1 := g.C1; ctx.R2 := g.R2; ctx.C2 := g.C2;
  ctx.List := TList.Create;
  try
    sh.EachCell(@ClearVisit, @ctx);
    SetLength(r, ctx.List.Count);
    SetLength(c, ctx.List.Count);
    for i := 0 to ctx.List.Count - 1 do
    begin
      r[i] := TCell(ctx.List[i]).Row;
      c[i] := TCell(ctx.List[i]).Col;
    end;
    for i := 0 to High(r) do sh.Put(r[i], c[i], '');
  finally
    ctx.List.Free;
  end;
  sh.Layout.ClearStyles(g.R1, g.C1, g.R2, g.C2);
end;

procedure TMainForm.ClearSelection;
var
  sel: TRect;
  ctx: TClearCtx;
  i, j, n: Integer;
  cell: TCell;
  r, c: array of Integer;
  tables: TDataTableArray;
begin
  sel := FGrid.Selection;
  { data tables whose answers are all cleared are done away with (else they would be worked out again) }
  tables := ActiveSheet.Layout.DataList;
  n := 0;
  for j := 0 to High(tables) do
    if not ((tables[j].R1 > sel.Top) and (tables[j].C1 > sel.Left) and (tables[j].R2 <= sel.Bottom + 1) and
      (tables[j].C2 <= sel.Right + 1)) then
    begin
      tables[n] := tables[j];
      Inc(n);
    end;
  if n < Length(tables) then
  begin
    RememberAll('Clear');
    SetLength(tables, n);
    ActiveSheet.Layout.SetDataList(tables);
  end
  else RememberSel('Clear');
  ctx.List := TList.Create;
  try
    for i := 0 to FGrid.AreaCount - 1 do
    begin
      sel := FGrid.AreaAt(i);
      ctx.R1 := sel.Top + 1; ctx.C1 := sel.Left + 1; ctx.R2 := sel.Bottom + 1; ctx.C2 := sel.Right + 1;
      ActiveSheet.EachCell(@ClearVisit, @ctx);
    end;
    SetLength(r, ctx.List.Count);
    SetLength(c, ctx.List.Count);
    for i := 0 to ctx.List.Count - 1 do
    begin
      cell := TCell(ctx.List[i]);
      r[i] := cell.Row; c[i] := cell.Col;
    end;
    { rows a filter has taken away keep what they hold }
    for i := 0 to High(r) do
      if not FilteredOut(ActiveSheet, r[i]) then ActiveSheet.Put(r[i], c[i], '');
  finally
    ctx.List.Free;
  end;
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  QueueEvent(meChange, FGrid.Selection);
end;

procedure TMainForm.SetProtection(on_: Boolean; const password: string);
var
  lay: TSheetLayout;
begin
  lay := ActiveSheet.Layout;
  if (not on_) and not CheckPassword(lay.Protection, password) then
  begin
    MessageDlg('Unprotect Sheet', 'That is not the password.', mtInformation, [mbOK], 0);
    Exit;
  end;
  FUndo.RememberAll('Protection', ActiveSheet);
  if on_ then lay.Protection := MakeProtection(password) else lay.Protection := '';
  Touch;
  UpdateBar;
  if on_ then FStatus.RightText := 'The sheet is protected: only unlocked cells can be changed'
  else FStatus.RightText := 'The sheet is no longer protected';
end;

{ the selected rows (or, when whole columns are selected, columns) a level deeper in the outline, or a level out }
procedure TMainForm.GroupLines(deeper: Boolean);
var
  sel: TRect;
  i, a, b, d: Integer;
  isRow: Boolean;
  lay: TSheetLayout;
begin
  sel := FGrid.Selection;
  isRow := WholeSelection <> 2;
  if isRow then begin a := sel.Top + 1; b := sel.Bottom + 1; end
  else begin a := sel.Left + 1; b := sel.Right + 1; end;
  if b - a > 100000 then Exit;
  lay := ActiveSheet.Layout;
  if deeper then d := 1 else d := -1;
  FUndo.RememberAll('Group', ActiveSheet);
  for i := a to b do
  begin
    lay.SetGroupLevel(isRow, i, Max(0, lay.GroupLevel(isRow, i) + d));
    { a line that leaves its last group shows again }
    if (not deeper) and (lay.GroupLevel(isRow, i) = 0) then
      if isRow then lay.SetRowHidden(i, False) else lay.SetColHidden(i, False);
  end;
  Model.Changed;
  Touch;
end;

{ folds or opens the group the cell is in, or that it sums }
procedure TMainForm.FoldDetail(fold: Boolean);
var
  isRow: Boolean;
  at, n: Integer;
  lay: TSheetLayout;
begin
  lay := ActiveSheet.Layout;
  isRow := WholeSelection <> 2;
  if isRow then at := FGrid.Row + 1 else at := FGrid.Col + 1;
  n := lay.GroupAt(isRow, at);
  if (n = 0) and (WholeSelection = 0) then
  begin
    isRow := False;
    at := FGrid.Col + 1;
    n := lay.GroupAt(isRow, at);
  end;
  if n = 0 then begin FStatus.RightText := 'This is not in a group (Data > Group)'; Exit; end;
  lay.SetFolded(isRow, n, fold);
  Model.Changed;
  Touch;
end;

{ a protected sheet: what would change a locked cell stops here, before anything is done (every change asks to be
  remembered first) }
procedure TMainForm.Refuse(Sender: TObject);
begin
  FStatus.RightText := 'The sheet is protected (Data > Unprotect Sheet)';
end;

{ a sheet's tab was dragged to another place }
procedure TMainForm.SheetMoved(Sender: TObject; From, To_: Integer);
var
  sh: TSheet;
begin
  if (From < 0) or (From >= FBook.Count) or (To_ < 0) or (To_ >= FBook.Count) or (From = To_) then Exit;
  sh := FBook[From];
  FGrid.Model := nil;
  FBook.Move(From, To_);
  FUndo.MovedSheet('Move sheet', sh, From);
  RebuildSheets(To_);
  Touch;
end;

{ the selection goes back to the plain look; what the cells hold, and whether they are locked, stays }
procedure TMainForm.ClearFormats;
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st, plain: TCellStyle;
begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then Exit;
  RememberSel('Clear Formats');
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        plain := DefaultCellStyle;
        plain.Unlocked := st.Unlocked;
        plain.HideFormula := st.HideFormula;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, plain);
      end;
  Model.Changed;
  Touch;
  UpdateBar;
end;

procedure TMainForm.Folded(Sender: TObject);
begin
  Touch;
end;

procedure TMainForm.NotProtected;
begin
  if not ActiveSheet.Layout.IsProtected then Exit;
  Refuse(nil);
  Abort;
end;

procedure TMainForm.Remember(const what: string; r1, c1, r2, c2: Integer);
var
  g: TRange;
begin
  if ActiveSheet.Layout.IsProtected then
  begin
    g := NormRange(r1 + 1, c1 + 1, r2 + 1, c2 + 1);
    if AnyLocked(ActiveSheet, g.R1, g.C1, g.R2, g.C2) then NotProtected;
  end;
  if FUndo <> nil then FUndo.Remember(what, ActiveSheet, NormRange(r1 + 1, c1 + 1, r2 + 1, c2 + 1));
end;

{ whole columns or rows selected, cut down to what is in use (and to at least this many rows or columns, for formats that
  what is typed later should have).  Excel formats the whole column; here the cells get it one by one }
function TMainForm.Trimmed(const sel: TRect; least: Integer): TRect;
var
  lr, lc: Integer;
begin
  Result := sel;
  Model.UsedExtent(lr, lc);
  if (sel.Top = 0) and (sel.Bottom >= Model.RowCount - 1) then Result.Bottom := Min(sel.Bottom, Max(lr, least - 1));
  if (sel.Left = 0) and (sel.Right >= Model.ColCount - 1) then Result.Right := Min(sel.Right, Max(lc, Min(least, 26) - 1));
end;

{ every selected area (Ctrl+click picks more than one), each cut down to what is in use }
function TMainForm.SelAreas(least: Integer): TAreaList;
var
  i: Integer;
begin
  Result := nil;
  SetLength(Result, FGrid.AreaCount);
  for i := 0 to High(Result) do Result[i] := Trimmed(FGrid.AreaAt(i), least);
end;

function TMainForm.AreasTooBig(const areas: TAreaList; most: Int64): Boolean;
var
  i: Integer;
  n: Int64;
begin
  n := 0;
  for i := 0 to High(areas) do Inc(n, Int64(areas[i].Bottom - areas[i].Top + 1) * (areas[i].Right - areas[i].Left + 1));
  Result := n > most;
end;

{ for what works on one block only: says so when several areas are selected }
function TMainForm.OneAreaOnly(const what: string): Boolean;
begin
  Result := FGrid.AreaCount = 1;
  if not Result then FStatus.RightText := what + ' works on one area at a time';
end;

procedure TMainForm.RememberSel(const what: string);
var
  areas: TAreaList;
  i: Integer;
  mark: Pointer;
begin
  areas := SelAreas(1000);
  if FUndo <> nil then mark := FUndo.Mark else mark := nil;
  for i := 0 to High(areas) do Remember(what, areas[i].Top, areas[i].Left, areas[i].Bottom, areas[i].Right);
  if (FUndo <> nil) and (Length(areas) > 1) then FUndo.JoinAfter(mark);
end;

procedure TMainForm.RememberAll(const what: string);
begin
  NotProtected;
  if FUndo <> nil then FUndo.RememberAll(what, ActiveSheet);
end;

{ lists the workbook's macros and runs the one chosen; the whole run is one step to undo }
procedure TMainForm.DoRunMacro;
var
  modules: TVbaModules;
  macros: array of TVbaProcInfo;
  host: TGuiMacroHost;
  runner: TVbaRunner;

  { a runner with the modules read in }
  procedure Prepare;
  var
    i: Integer;
  begin
    FreeAndNil(runner);
    FreeAndNil(host);
    host := TGuiMacroHost.CreateGui(Self, FBook, FCalc, ActiveSheet);
    runner := TVbaRunner.Create(host);
    host.Pool := runner.Pool;
    for i := 0 to High(modules) do runner.AddModule(modules[i].Name, modules[i].Source);
  end;

var
  k: Integer;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  if FFxSheet >= 0 then EndForeign(True);
  if FBook.Macros = '' then
  begin
    MessageForm(Self, 'Run Macro', 'This workbook has no macros. Excel keeps them in .xlsm files.', ['OK']);
    FGrid.SetFocus;
    Exit;
  end;
  host := nil;
  runner := nil;
  try
    try
      modules := ReadVbaProject(FBook.Macros);
      Prepare;
      macros := runner.Macros;
    except
      on e: Exception do
      begin
        MessageForm(Self, 'Run Macro', 'The macros of this workbook cannot be read: ' + e.Message, ['OK']);
        Exit;
      end;
    end;
    if Length(macros) = 0 then
    begin
      MessageForm(Self, 'Run Macro', 'This workbook has no macro that can be started by hand (a Sub without arguments).', ['OK']);
      Exit;
    end;
    k := MacroDialog(Self, macros, modules);
    if k >= 0 then RunMacroNamed(host, runner, macros[k].Module + '.' + macros[k].Name, macros[k].Name);
  finally
    runner.Free;
    host.Free;
    FGrid.SetFocus;
  end;
end;

{ a button of the sheet was clicked: its macro runs.  The run waits until the mouse is done with. }
procedure TMainForm.ButtonPressed(Sender: TObject; index: Integer);
var
  list: TFormButtonArray;
  value, i: Integer;
  items: TStringList;
  item: TMenuItem;
  at_: TPoint;
begin
  list := ActiveSheet.Layout.ButtonList;
  if (index < 0) or (index > High(list)) then exit;
  if list[index].Kind in [ctButton, ctGroup, ctLabel] then
  begin
    Application.QueueAsyncCall(@RunButton, index);
    exit;
  end;
  if list[index].Kind = ctDrop then
  begin
    FreeAndNil(FControlMenu);
    FControlMenu := TPopupMenu.Create(Self);
    FControlAt := index;
    items := TStringList.Create;
    try
      ControlItems(ActiveSheet, FCalc, list[index], items);
      for i := 0 to Min(items.Count, 60) - 1 do
      begin
        item := TMenuItem.Create(FControlMenu);
        if items[i] = '' then item.Caption := ' ' else item.Caption := StringReplace(items[i], '&', '&&', [rfReplaceAll]);
        item.Tag := i + 1;
        item.Checked := i + 1 = ControlValue(ActiveSheet, FCalc, list, index);
        item.OnClick := @ControlEntry;
        FControlMenu.Items.Add(item);
      end;
    finally
      items.Free;
    end;
    at_ := Mouse.CursorPos;
    if FControlMenu.Items.Count > 0 then FControlMenu.PopUp(at_.X, at_.Y);
    exit;
  end;
  if Model.ClickedValue(index, value) then UseControl(index, value);
end;

{ the kinds of form control, to pick one to put at the selection }
procedure TMainForm.ChooseControl;
const
  Order: array[0..8] of Integer = (ctCheck, ctOption, ctDrop, ctList, ctSpin, ctScroll, ctGroup, ctLabel, ctButton);
var
  i: Integer;
  item: TMenuItem;
  at_: TPoint;
begin
  FreeAndNil(FControlMenu);
  FControlMenu := TPopupMenu.Create(Self);
  for i := 0 to High(Order) do
  begin
    item := TMenuItem.Create(FControlMenu);
    item.Caption := ControlTitles[Order[i]];
    item.Tag := Order[i];
    item.OnClick := @ControlKindPicked;
    FControlMenu.Items.Add(item);
  end;
  at_ := Mouse.CursorPos;
  FControlMenu.PopUp(at_.X, at_.Y);
end;

procedure TMainForm.ControlKindPicked(Sender: TObject);
begin
  DoInsertControl(TMenuItem(Sender).Tag);
end;

procedure TMainForm.SlicerPressed(Sender: TObject; index: Integer);
begin
  if FSlicerChoice = nil then FSlicerChoice := TStringList.Create;
  { (after the click: the sheet may be rebuilt) }
  if Model.SlicerClicked(index, ssCtrl in GetKeyShiftState, FSlicerChoice) then
    Application.QueueAsyncCall(@RunSlicer, index)
  else FGrid.Invalidate;
end;

procedure TMainForm.RunSlicer(index: PtrInt);
begin
  ChooseInSlicer(index, FSlicerChoice);
end;

procedure TMainForm.ChooseInSlicer(index: Integer; chosen: TStrings);
var
  list: TSlicerArray;
  target, altered: TSheet;
  err: string;
  mark: Pointer;
  joined: Boolean;
begin
  list := ActiveSheet.Layout.SlicerList;
  if (index < 0) or (index > High(list)) then exit;
  if FGrid.Editing then FGrid.CommitEdit;
  target := nil;
  if list[index].Table <> '' then
  begin
    if SlicerTable(FBook, list[index], target) < 0 then target := nil;
  end
  else if SlicerPivot(FBook, list[index], target) < 0 then target := nil;
  if target = nil then exit;
  if target.Layout.IsProtected then
  begin
    FStatus.RightText := 'The sheet it filters is protected';
    exit;
  end;
  { one step to undo: the sheet whose rows or cells change }
  mark := nil;
  joined := False;
  if FUndo <> nil then
  begin
    mark := FUndo.Mark;
    FUndo.RememberAll('Slicer', target);
    joined := True;
  end;
  err := SlicerChoose(FBook, list[index], chosen, altered);
  if joined then FUndo.JoinAfter(mark);
  if err <> '' then
  begin
    FStatus.RightText := err;
    exit;
  end;
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
end;

procedure TMainForm.DoInsertSlicer;
var
  names, picked: TStringList;
  r, c, t, p, i: Integer;
  s: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  t := -1;
  for i := 0 to High(ActiveSheet.Layout.Tables) do
    with ActiveSheet.Layout.Tables[i] do
      if (r >= R1) and (r <= R2) and (c >= C1) and (c <= C2) then t := i;
  p := ActiveSheet.Layout.PivotAt(r, c);
  if (t < 0) and (p < 0) then
  begin
    FStatus.RightText := 'Put the cursor in a table or a pivot table first';
    exit;
  end;
  names := TStringList.Create;
  picked := TStringList.Create;
  try
    if t >= 0 then
      for i := 0 to High(ActiveSheet.Layout.Tables[t].Columns) do names.Add(ActiveSheet.Layout.Tables[t].Columns[i].Name)
    else
      with ActiveSheet.Layout.Pivots[p] do
        for s in PivotFieldNames(FBook.ById(SourceSheet), SR1, SC1, SR2, SC2) do names.Add(s);
    if t >= 0 then s := 'columns of the table' else s := 'fields of the pivot table';
    if SlicerDialog(Self, s, names, picked) then AddSlicers(picked);
  finally
    names.Free;
    picked.Free;
  end;
end;

procedure TMainForm.AddSlicers(picked: TStrings);
var
  list: TSlicerArray;
  s: TSlicer;
  r, c, t, p, i, k, n, atLeft, atTop, high_: Integer;
  items: TStringList;
  before: TNotifyEvent;

  { whether any slicer of the workbook goes by this name (or its choice by this cache) }
  function Taken(const name: string; asCache: Boolean): Boolean;
  var
    q, m: Integer;
    other: TSlicerArray;
  begin
    Result := False;
    for q := 0 to FBook.Count - 1 do
    begin
      other := FBook[q].Layout.SlicerList;
      for m := 0 to High(other) do
        if (asCache and SameText(other[m].Cache, name)) or ((not asCache) and SameText(other[m].Name, name)) then exit(True);
    end;
  end;

  function Fresh(const base: string; asCache: Boolean): string;
  var
    m: Integer;
  begin
    Result := base;
    m := 1;
    while Taken(Result, asCache) do
    begin
      Inc(m);
      if asCache then Result := base + IntToStr(m) else Result := base + ' ' + IntToStr(m);
    end;
  end;

  function Plain(const name: string): string;
  var
    ch: Char;
  begin
    Result := 'Slicer_';
    for ch in name do
      if ch in ['A'..'Z', 'a'..'z', '0'..'9'] then Result := Result + ch else Result := Result + '_';
  end;

begin
  r := FGrid.Row + 1;
  c := FGrid.Col + 1;
  t := -1;
  for i := 0 to High(ActiveSheet.Layout.Tables) do
    with ActiveSheet.Layout.Tables[i] do
      if (r >= R1) and (r <= R2) and (c >= C1) and (c <= C2) then t := i;
  p := ActiveSheet.Layout.PivotAt(r, c);
  if ((t < 0) and (p < 0)) or (picked.Count = 0) then exit;
  RememberAll('Insert slicer');
  { to the right of what they filter, side by side }
  if t >= 0 then
    with ActiveSheet.Layout.Tables[t] do begin atLeft := C2 + 1; atTop := R1; end
  else
    with ActiveSheet.Layout.Pivots[p] do begin atLeft := C + Max(1, Cols); atTop := R; end;
  items := TStringList.Create;
  try
    for k := 0 to picked.Count - 1 do
    begin
      s := Default(TSlicer);
      s.Field := picked[k];
      s.Caption := picked[k];
      s.Name := Fresh(picked[k], False);
      s.Cache := Fresh(Plain(picked[k]), True);
      if t >= 0 then s.Table := ActiveSheet.Layout.Tables[t].Name
      else
      begin
        s.Pivot := ActiveSheet.Layout.Pivots[p].Name;
        s.PivotSheet := ActiveSheet.SheetId;
      end;
      if not SlicerItems(FBook, s, items) then continue;
      list := ActiveSheet.Layout.SlicerList;
      SetLength(list, Length(list) + 1);
      list[High(list)] := s;
      ActiveSheet.Layout.SetSlicerList(list);
      n := Model.ObjectCount - 1;
      high_ := Min(9, Max(2, items.Count));
      before := Model.OnBeforeObject;
      Model.OnBeforeObject := nil;
      Model.SetObjectPlace(n, atTop - 1, atLeft - 1, S_(12) + k * S_(160), S_(2), S_(150), S_(34) + high_ * S_(25));
      Model.OnBeforeObject := before;
    end;
  finally
    items.Free;
  end;
  Model.Changed;
  Touch;
end;

procedure TMainForm.ControlEntry(Sender: TObject);
begin
  UseControl(FControlAt, TMenuItem(Sender).Tag);
end;

procedure TMainForm.UseControl(index, value: Integer);
var
  list: TFormButtonArray;
  write: TControlWrite;
begin
  list := ActiveSheet.Layout.ButtonList;
  if (index < 0) or (index > High(list)) then exit;
  if FGrid.Editing then FGrid.CommitEdit;
  SetControlValue(ActiveSheet, FCalc, list, index, value, write);
  if (write.Sheet <> nil) and write.Sheet.Layout.IsProtected and CellLocked(write.Sheet, write.R, write.C) then
  begin
    FStatus.RightText := 'The linked cell is locked';
    exit;
  end;
  { one step to undo: the control and its cell }
  if FUndo <> nil then
  begin
    FUndo.RememberAll('Use control', ActiveSheet);
    if (write.Sheet <> nil) and (write.Sheet <> ActiveSheet) then
      FUndo.RememberAlso('Use control', write.Sheet, NormRange(write.R, write.C, write.R, write.C));
  end;
  ActiveSheet.Layout.SetButtonList(list);
  if write.Sheet <> nil then
  begin
    write.Sheet.Put(write.R, write.C, write.Text);
    FCalc.RecalcChanged;
  end;
  Model.Changed;
  Touch;
  if list[index].Macro <> '' then Application.QueueAsyncCall(@RunButton, index);
end;

{ a new control at the selection, after its window }
procedure TMainForm.DoInsertControl(kind: Integer);
const
  Sizes: array[ctButton..ctLabel, 0..1] of Integer = ((90, 26), (130, 20), (130, 20), (130, 22), (130, 74), (20, 40),
    (150, 18), (160, 100), (110, 20));
var
  b: TFormButton;
  g: TRect;
  n: Integer;
  before: TNotifyEvent;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  g := FGrid.Selection;
  b := Default(TFormButton);
  b.Kind := kind;
  b.Max := 100; b.Step := 1; b.Page := 10;
  if kind in [ctButton, ctCheck, ctOption, ctGroup, ctLabel] then b.Caption := ControlTitles[kind];
  if (not FQueryNoAsk) and not ControlDialog(Self, b, True) then exit;
  RememberAll('Insert control');
  ActiveSheet.Layout.AddButton(b);
  n := Model.ObjectCount - 1;
  { (placed without a step of its own to undo) }
  before := Model.OnBeforeObject;
  Model.OnBeforeObject := nil;
  Model.SetObjectPlace(n, g.Top, g.Left, 2, 1, S_(Sizes[kind, 0]), S_(Sizes[kind, 1]));
  Model.OnBeforeObject := before;
  Model.Changed;
  Touch;
  FGrid.SelectedObject := n;
end;

procedure TMainForm.RunButton(index: PtrInt);
var
  list: TFormButtonArray;
  modules: TVbaModules;
  host: TGuiMacroHost;
  runner: TVbaRunner;
  macro: string;
  i: Integer;
begin
  list := ActiveSheet.Layout.ButtonList;
  if (index < 0) or (index > High(list)) then exit;
  { as the file says it: [0]!Name, or a sheet or module before the macro }
  macro := list[index].Macro;
  while Pos('!', macro) > 0 do Delete(macro, 1, Pos('!', macro));
  if macro = '' then begin FStatus.RightText := 'This button has no macro'; exit; end;
  if FBook.Macros = '' then
  begin
    MessageForm(Self, 'Button', 'This button runs the macro ' + macro + ', and the workbook holds no macros.', ['OK']);
    exit;
  end;
  if FGrid.Editing then FGrid.CommitEdit;
  if FFxSheet >= 0 then EndForeign(True);
  host := nil;
  runner := nil;
  try
    try
      modules := ReadVbaProject(FBook.Macros);
      host := TGuiMacroHost.CreateGui(Self, FBook, FCalc, ActiveSheet);
      runner := TVbaRunner.Create(host);
      host.Pool := runner.Pool;
      for i := 0 to High(modules) do runner.AddModule(modules[i].Name, modules[i].Source);
      host.Quiet := FQuietMacros;
      RunMacroNamed(host, runner, macro, macro);
    except
      on e: Exception do
        MessageForm(Self, 'Button', 'The macro ' + macro + ' cannot be run: ' + e.Message, ['OK']);
    end;
  finally
    runner.Free;
    host.Free;
    FGrid.SetFocus;
  end;
end;

{ ---- macros that run by themselves ---- }

destructor TDocState.Destroy;
begin
  Handlers.Free;
  inherited Destroy;
end;

{ a workbook that has just come in: if it has macros for events, ask once whether they may run }
procedure TMainForm.AskEvents;
const
  Known: array[0..10] of string = ('Workbook_Open', 'Auto_Open', 'Workbook_BeforeSave', 'Workbook_BeforeClose',
    'Workbook_SheetChange', 'Workbook_SheetSelectionChange', 'Workbook_SheetActivate', 'Worksheet_Change',
    'Worksheet_SelectionChange', 'Worksheet_Activate', 'Auto_Close');
var
  d: TDocState;
  modules: TVbaModules;
  host: TGuiMacroHost;
  runner: TVbaRunner;
  i, k: Integer;
  found: string;
  yes: Boolean;
begin
  if (FDoc >= FDocs.Count) or (FBook.Macros = '') then exit;
  d := TDocState(FDocs[FDoc]);
  if d.Events <> 0 then exit;
  if d.Handlers = nil then d.Handlers := TStringList.Create;
  d.Handlers.Clear;
  d.Handlers.CaseSensitive := False;
  found := '';
  host := nil;
  runner := nil;
  try
    try
      modules := ReadVbaProject(FBook.Macros);
      host := TGuiMacroHost.CreateGui(Self, FBook, FCalc, ActiveSheet);
      runner := TVbaRunner.Create(host);
      host.Pool := runner.Pool;
      for i := 0 to High(modules) do runner.AddModule(modules[i].Name, modules[i].Source);
      for i := 0 to High(modules) do
        for k := 0 to High(Known) do
          if runner.HasProc(modules[i].Name + '.' + Known[k]) then
          begin
            d.Handlers.Add(modules[i].Name + '.' + Known[k]);
            found := found + LineEnding + '    ' + Known[k] + '  (' + modules[i].Name + ')';
          end;
    except
      on Exception do exit;                { macros that cannot be read cannot run either }
    end;
  finally
    runner.Free;
    host.Free;
  end;
  if d.Handlers.Count = 0 then exit;
  if FQuietMacros then yes := FEventAnswer
  else
    yes := MessageForm(Self, 'Macros That Run by Themselves',
      'This workbook has macros that run by themselves when it is opened, changed, saved or closed:' + LineEnding + found +
      LineEnding + LineEnding + 'Run them while it is open? Only do so if you trust where the file came from.',
      ['Don''t Run', 'Run Them']) = 1;
  if yes then d.Events := 1 else d.Events := 2;
end;

function TMainForm.HasHandler(const module, proc: string): Boolean;
var
  d: TDocState;
begin
  if (FDoc >= FDocs.Count) or (module = '') then exit(False);
  d := TDocState(FDocs[FDoc]);
  Result := (d.Events = 1) and (d.Handlers <> nil) and (d.Handlers.IndexOf(module + '.' + proc) >= 0);
end;

type
  TCellPrint = record Sum: QWord; Sheet: TSheet; end;
  PCellPrint = ^TCellPrint;

procedure PrintCell(cell: TCell; data: Pointer);
var
  h: QWord;
  i: Integer;
begin
  h := QWord(cell.Row) * 1000003 + QWord(cell.Col);
  for i := 1 to Length(cell.Raw) do h := (h xor Ord(cell.Raw[i])) * 1099511628211;
  h := h * 31 + PCellPrint(data)^.Sheet.Layout.StyleIndex(cell.Row, cell.Col);
  PCellPrint(data)^.Sum := PCellPrint(data)^.Sum + h;
end;

{ tells whether a macro changed anything }
function BookPrint(book: TWorkbook): string;
var
  i: Integer;
  p: TCellPrint;
begin
  Result := '';
  for i := 0 to book.Count - 1 do
  begin
    p.Sum := 0;
    p.Sheet := book[i];
    book[i].EachCell(@PrintCell, @p);
    Result := Result + book.Names[i] + ':' + IntToStr(p.Sum) + ';';
  end;
end;

function TMainForm.FireEvent(const module, proc: string; kind: Integer; sh: TSheet; const area: TRange; cancelArg: Integer): Boolean;
var
  modules: TVbaModules;
  host: TGuiMacroHost;
  runner: TVbaRunner;
  args: array of TVal;
  s: TVbaSelection;
  sel: TRect;
  i: Integer;
  before, msg: string;
  was: Boolean;
begin
  Result := False;
  if not HasHandler(module, proc) or FInEvent then exit;
  FInEvent := True;
  host := nil;
  runner := nil;
  try
    try
      modules := ReadVbaProject(FBook.Macros);
      host := TGuiMacroHost.CreateGui(Self, FBook, FCalc, ActiveSheet);
      runner := TVbaRunner.Create(host);
      host.Pool := runner.Pool;
      for i := 0 to High(modules) do runner.AddModule(modules[i].Name, modules[i].Source);
      host.Quiet := FQuietMacros;
      host.Undo := FUndo;
      host.What := 'Macro ' + proc;
      host.FileName := FFile;
      sel := FGrid.Selection;
      SetLength(s.Areas, 1);
      s.Areas[0] := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
      s.ActR := FGrid.Row + 1;
      s.ActC := FGrid.Col + 1;
      host.SetSelection(ActiveSheet, s);
      args := nil;
      { 0: none; 1: the range; 2: the sheet; 3: the sheet and the range; 4: SaveAsUI and Cancel; 5: Cancel }
      case kind of
        1: args := [host.RangeArg(sh, area)];
        2: args := [host.SheetArg(sh)];
        3: args := [host.SheetArg(sh), host.RangeArg(sh, area)];
        4: args := [VBool(area.R1 <> 0), VBool(False)];
        5: args := [VBool(False)];
      end;
      host.OnShowSheet := @ShowMacroSheet;
      before := BookPrint(FBook);
      try
        was := runner.ExecuteEvent(module + '.' + proc, args);
      finally
        host.Done;
      end;
      if was and (cancelArg >= 0) and (cancelArg <= High(args)) then Result := ToBool(args[cancelArg]);
      if not was then
      begin
        msg := 'The macro ' + proc + ' stopped';
        if runner.ErrorLine > 0 then msg := msg + ' at line ' + IntToStr(runner.ErrorLine) + ' of ' + runner.ErrorModule;
        FMacroError := msg + ': ' + runner.ErrorText;
        if not FQuietMacros then MessageForm(Self, 'Macro ' + proc, FMacroError, ['OK']);
      end;
      { as in Excel, what a macro changes cannot be undone, nor what came before it }
      if BookPrint(FBook) <> before then
      begin
        FUndo.Clear;
        Touch;
        RebuildSheets(FBook.IndexOf(host.Active));
      end
      else if host.Active <> ActiveSheet then
        ShowSheet(FBook.IndexOf(host.Active));
      { the cursor goes where the macro put it }
      s := host.Selection(host.Active);
      if (s.ActR - 1 <> FGrid.Row) or (s.ActC - 1 <> FGrid.Col) then FGrid.SelectCell(s.ActR - 1, s.ActC - 1);
      FLastSelect := FGrid.Selection;
      FLastSelectSheet := ActiveSheet.SheetId;
      Model.Changed;
      FGrid.Invalidate;
      UpdateBar;
      UpdateStatus;
    except
      on e: Exception do FStatus.RightText := 'The macro ' + proc + ' cannot be run: ' + e.Message;
    end;
  finally
    runner.Free;
    host.Free;
    FInEvent := False;
  end;
end;

procedure TMainForm.QueueEvent(kind: TMacroEvent; const area: TRect; sheetId: Integer);
var
  i, n: Integer;
  e: TPendingEvent;
begin
  if FInEvent or (FDoc >= FDocs.Count) then exit;
  if (kind <> meOpen) and (TDocState(FDocs[FDoc]).Events <> 1) then exit;
  e.Kind := kind;
  if sheetId = 0 then sheetId := ActiveSheet.SheetId;
  e.SheetId := sheetId;
  e.Area := NormRange(area.Top + 1, area.Left + 1, area.Bottom + 1, area.Right + 1);
  { of the moves of the cursor only the last one counts }
  n := 0;
  for i := 0 to High(FPendingEvents) do
    if (kind <> meSelect) or (FPendingEvents[i].Kind <> meSelect) then
    begin
      FPendingEvents[n] := FPendingEvents[i];
      Inc(n);
    end;
  SetLength(FPendingEvents, n + 1);
  FPendingEvents[n] := e;
  FEventsQueued := True;
  Application.QueueAsyncCall(@RunEvents, 0);      { (a second run finds nothing to do) }
end;

procedure TMainForm.RunEvents(Data: PtrInt);
var
  list: array of TPendingEvent;
  i: Integer;
  sh: TSheet;
begin
  FEventsQueued := False;
  list := FPendingEvents;
  FPendingEvents := nil;
  if FGrid.Editing then exit;          { a macro does not take what is being typed }
  for i := 0 to High(list) do
  begin
    if list[i].Kind = meOpen then
    begin
      AskEvents;
      FireEvent(BookModule, 'Workbook_Open', 0, ActiveSheet, list[i].Area);
      FireEvent(AutoModule('Auto_Open'), 'Auto_Open', 0, ActiveSheet, list[i].Area);
      continue;
    end;
    sh := FBook.ById(list[i].SheetId);
    if sh = nil then continue;
    case list[i].Kind of
      meActivate:
        begin
          FireEvent(sh.Layout.CodeName, 'Worksheet_Activate', 0, sh, list[i].Area);
          FireEvent(BookModule, 'Workbook_SheetActivate', 2, sh, list[i].Area);
        end;
      meChange:
        begin
          FireEvent(sh.Layout.CodeName, 'Worksheet_Change', 1, sh, list[i].Area);
          if FBook.ById(list[i].SheetId) <> nil then
            FireEvent(BookModule, 'Workbook_SheetChange', 3, sh, list[i].Area);
        end;
      meSelect:
        begin
          FireEvent(sh.Layout.CodeName, 'Worksheet_SelectionChange', 1, sh, list[i].Area);
          FireEvent(BookModule, 'Workbook_SheetSelectionChange', 3, sh, list[i].Area);
        end;
    end;
  end;
end;

{ the module the workbook's own events are in }
function TMainForm.BookModule: string;
begin
  Result := FBook.CodeName;
  if Result = '' then Result := 'ThisWorkbook';
end;

{ the module an Auto_ macro is in }
function TMainForm.AutoModule(const proc: string): string;
var
  d: TDocState;
  i, p: Integer;
begin
  Result := '';
  d := TDocState(FDocs[FDoc]);
  if d.Handlers <> nil then
    for i := 0 to d.Handlers.Count - 1 do
    begin
      p := Pos('.', d.Handlers[i]);
      if SameText(Copy(d.Handlers[i], p + 1, MaxInt), proc) then exit(Copy(d.Handlers[i], 1, p - 1));
    end;
end;

{ False: the macro that runs before a save said not to }
function TMainForm.EventBeforeSave(asNew: Boolean): Boolean;
var
  g: TRange;
begin
  g := NormRange(1, 1, 1, 1);
  if not asNew then g.R1 := 0;
  Result := not FireEvent(BookModule, 'Workbook_BeforeSave', 4, ActiveSheet, g, 1);
end;

function TMainForm.EventBeforeClose: Boolean;
var
  g: TRange;
begin
  g := NormRange(1, 1, 1, 1);
  Result := not FireEvent(BookModule, 'Workbook_BeforeClose', 5, ActiveSheet, g, 0);
  if Result and (AutoModule('Auto_Close') <> '') then FireEvent(AutoModule('Auto_Close'), 'Auto_Close', 0, ActiveSheet, g);
end;

procedure TMainForm.RunMacroNamed(host: TGuiMacroHost; runner: TVbaRunner; const full, title: string);
var
  i: Integer;
  sel: TRect;
  s: TVbaSelection;
  ran: Boolean;
  what, msg: string;
begin
  what := 'Macro ' + title;
  { every sheet as it is now, so that Undo can put the whole run back }
  for i := 0 to FBook.Count - 1 do
    FUndo.Keep(what, FBook[i], TSheetSnap.TakeAll(FBook[i]), i > 0);
  host.Undo := FUndo;
  host.What := what;
  host.FileName := FFile;
  { the macro starts from what is selected }
  sel := FGrid.Selection;
  SetLength(s.Areas, 1);
  s.Areas[0] := NormRange(sel.Top, sel.Left, sel.Bottom, sel.Right);
  s.ActR := FGrid.Row;
  s.ActC := FGrid.Col;
  host.SetSelection(ActiveSheet, s);

  host.OnShowSheet := @ShowMacroSheet;
  try
    ran := runner.Execute(full);
  finally
    host.Done;
    RebuildSheets(FBook.IndexOf(host.Active));
    s := host.Selection(host.Active);
    FGrid.SelectCell(s.ActR, s.ActC);
    Model.Changed;
    Touch;
    UpdateBar;
    UpdateStatus;
  end;
  if not ran then
  begin
    msg := 'The macro stopped';
    if runner.ErrorLine > 0 then msg := msg + ' at line ' + IntToStr(runner.ErrorLine) + ' of ' + runner.ErrorModule;
    msg := msg + ':' + LineEnding + runner.ErrorText + LineEnding + LineEnding +
      'What it had done before that is still there. Edit, Undo takes it back.';
    if not host.Quiet then MessageForm(Self, what, msg, ['OK']);
    FMacroError := msg;
  end
  else
  begin
    FMacroError := '';
    if (host.Ignored.Count > 0) and not host.Quiet then
      MessageForm(Self, what, 'The macro ran. These settings it asked for have no counterpart here and were left out:' +
        LineEnding + host.Ignored.Text, ['OK']);
  end;
end;

{ while a macro waits for an answer the sheet shows what it has done so far }
procedure TMainForm.ShowMacroSheet(Sender: TObject);
begin
  Model.Changed;
  FGrid.Invalidate;
end;

procedure TMainForm.BeforeCellEdit(Sender: TObject);
var
  t: Integer;
begin
  if FNoRemember then Exit;
  { the cell being edited: the cursor, or the cell of the formula bar; with it the row a table is about to gain }
  t := TableBelow(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1);
  if t >= 0 then
  begin
    with ActiveSheet.Layout.Tables[t] do
      Remember('Edit cell', FGrid.Row, C1 - 1, FGrid.Row, C2 - 1);
    { and the size of the table, which the cells do not say }
    if FUndo <> nil then FUndo.Keep('Edit cell', ActiveSheet, FUndo.LayoutSnap(ActiveSheet), True);
  end
  else
  begin
    t := TableBeside(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1);
    if t < 0 then Remember('Edit cell', FGrid.Row, FGrid.Col, FGrid.Row, FGrid.Col)
    else
    begin
      with ActiveSheet.Layout.Tables[t] do
        Remember('Edit cell', R1 - 1, FGrid.Col, R2 - 1, FGrid.Col);
      if FUndo <> nil then FUndo.Keep('Edit cell', ActiveSheet, FUndo.LayoutSnap(ActiveSheet), True);
    end;
  end;
end;

procedure TMainForm.DoUndo(redo: Boolean);
var
  sh: TSheet;
  ok: Boolean;
  link: Integer;
begin
  if FUndo = nil then Exit;
  if FGrid.Editing then FGrid.CancelEdit;
  if FFxSheet >= 0 then EndForeign(False);
  link := FUndo.NextLink(redo);
  if redo then ok := FUndo.Redo(sh) else ok := FUndo.Undo(sh);
  if not ok then Exit;
  Unfollow(link, redo);
  if FUndo.SheetsChanged then RebuildSheets(FBook.IndexOf(sh))
  else
  begin
    FCalc.Recalc;
    if FBook.IndexOf(sh) <> FCurrent then ShowSheet(FBook.IndexOf(sh));
    { the cursor must not be left in a hidden row or column }
    FGrid.SelectCell(FGrid.Row, FGrid.Col);
  end;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

{ ---------------------------------------------------------------- entering formulas by pointing }

function TMainForm.PointEditor: TCustomEdit;
begin
  if FGrid.Editing then Result := FGrid.Editor
  else if (FFx.Focused or (ActiveControl = FFx)) then Result := FFx
  else Result := nil;
end;

procedure TMainForm.GridQueryPoint(Sender: TObject; var Allow: Boolean);
var
  ed: TCustomEdit;
begin
  ed := PointEditor;
  Allow := (ed <> nil) and CanPoint(ed.Text, ed.SelStart + 1);
end;

procedure TMainForm.GridPoint(Sender: TObject; r1, c1, r2, c2: Integer; Final: Boolean);
var
  ed: TCustomEdit;
  txt, ref, prefix: string;
  s, e, k: Integer;
  refs: TRefSpans;
begin
  ed := PointEditor;
  if ed = nil then Exit;
  txt := ed.Text;
  if (FPtLen >= 0) and (txt = FPtText) then
  begin
    s := FPtStart;
    e := FPtStart + FPtLen;
  end
  else
  begin
    { a new address: it replaces the reference at the caret, keeping its dollars }
    PointSpan(txt, ed.SelStart + 1, s, e);
    FPtOldUsed := False;
    if e > s then
    begin
      refs := FindReferences(txt);
      for k := 0 to High(refs) do
        if refs[k].Start = s then begin FPtOld := refs[k]; FPtOldUsed := True; end;
    end;
  end;
  prefix := '';
  if FFxBook <> nil then
    prefix := '''[' + StringReplace(ExtractFileName(FFile), '''', '''''', [rfReplaceAll]) + ']' +
      StringReplace(FBook.Names[FCurrent], '''', '''''', [rfReplaceAll]) + '''.'
  else if FCurrent <> OriginSheet then prefix := SheetRefName(FCurrent) + '.' else FPtOld.Sheet := '';
  ref := ReferenceText(r1 + 1, c1 + 1, r2 + 1, c2 + 1, FPtOld, FPtOldUsed, prefix);
  txt := Copy(txt, 1, s - 1) + ref + Copy(txt, e, MaxInt);
  FPtStart := s;
  FPtLen := Length(ref);
  FPtText := txt;                    { before the text changes: its change event must see that pointing did it }
  ed.Text := txt;
  ed.SelStart := s - 1 + Length(ref);
  ed.SelLength := 0;
  UpdateHighlights(ed);
end;

procedure TMainForm.LookComplete(data: PtrInt);
var
  ed: TCustomEdit;
begin
  ed := FCompleteFor;
  if (ed = nil) or (FGrid = nil) or ((ed = FGrid.Editor) and not FGrid.Editing) or ((ed = FFx) and not FFx.Focused) then
  begin
    FComplete.Close;
    Exit;
  end;
  if ed = FGrid.Editor then CompleteFromColumn;
  FComplete.Look(Self, ed.ClientToScreen(Point(0, ed.Height + 2)), ed.Text, ed.SelStart);
end;

procedure TMainForm.CompleteAccepted(Sender: TObject);
var
  s: string;
  caret: Integer;
begin
  if FCompleteFor = nil then Exit;
  s := FComplete.Accepted(FCompleteFor.Text, caret);
  FComplete.Close;
  FCompleteFor.Text := s;
  FCompleteFor.SelStart := caret;
end;

procedure TMainForm.FormulaChanged(Sender: TObject);
var
  ed: TCustomEdit;
begin
  if FSettingFx then Exit;
  if Sender = FGrid then
  begin
    ed := FGrid.Editor;
    { the formula bar shows what is typed in the cell }
    FSettingFx := True;
    FFx.Text := ed.Text;
    FSettingFx := False;
  end
  else
    ed := Sender as TCustomEdit;
  if (FPtLen >= 0) and (ed.Text <> FPtText) then
  begin
    { the user typed: the next click starts a new address }
    FPtLen := -1;
    FGrid.EndPoint;
  end;
  UpdateHighlights(ed);
  { the caret is moved after the change is told: look once that is done }
  FCompleteFor := ed;
  Application.RemoveAsyncCalls(Self);
  Application.QueueAsyncCall(@LookComplete, 0);
  if FEventsQueued then Application.QueueAsyncCall(@RunEvents, 0);      { which that took away too }
end;

const
  RefColors: array[0..5] of Integer = ($2E75B6, $C0504D, $70A030, $8064A2, $E07820, $20A0B0);

procedure TMainForm.UpdateHighlights(ed: TCustomEdit);
var
  refs: TRefSpans;
  h: array of TGridHighlight;
  i, n: Integer;
  nm: string;
begin
  SetLength(h, 0);
  if (FFxBook = nil) and (ed.Text <> '') and (ed.Text[1] in ['=', '+', '-']) then
  begin
    refs := FindReferences(ed.Text);
    SetLength(h, Length(refs));
    n := 0;
    for i := 0 to High(refs) do
    begin
      { only the references to this sheet are drawn }
      if refs[i].Sheet = '' then
      begin
        if OriginSheet <> FCurrent then Continue;
      end
      else
      begin
        nm := refs[i].Sheet;
        nm := Copy(nm, 1, Length(nm) - 1);
        if (nm <> '') and (nm[1] = '''') then nm := StringReplace(Copy(nm, 2, Length(nm) - 2), '''''', '''', [rfReplaceAll]);
        if not SameText(nm, FBook.Names[FCurrent]) then Continue;
      end;
      h[n].R1 := refs[i].R1 - 1; h[n].C1 := refs[i].C1 - 1; h[n].R2 := refs[i].R2 - 1; h[n].C2 := refs[i].C2 - 1;
      h[n].Color := RefColors[i mod 6];
      Inc(n);
    end;
    SetLength(h, n);
  end;
  FGrid.SetHighlights(h);
end;

procedure TMainForm.PointKeys(ed: TCustomEdit; var Key: Word);
var
  txt: string;
  caret: Integer;
begin
  if Key <> VK_F4 then Exit;
  txt := ed.Text;
  caret := ed.SelStart + 1;
  if CycleReference(txt, caret) then
  begin
    FPtLen := -1;
    ed.Text := txt;
    ed.SelStart := caret - 1;
    Key := 0;
  end;
end;

procedure TMainForm.EditorKey(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Shift = []) and FComplete.HandleKey(Key) then begin Key := 0; Exit; end;
  if Key = VK_RETURN then FComplete.Close;
  PointKeys(FGrid.Editor, Key);
  if Key = VK_RETURN then
  begin
    if (ssCtrl in Shift) and (ssShift in Shift) then
    begin
      Key := 0;
      EnterArray(FGrid.Editor.Text);
    end
    else if ssCtrl in Shift then begin Key := 0; FillSelectionWithEntry; end
    else if ssAlt in Shift then begin Key := 0; FGrid.Editor.SelText := #10; end;
  end
  else if (Key = VK_OEM_1) and (ssCtrl in Shift) then
  begin
    Key := 0;
    InsertNow(not (ssShift in Shift));
  end;
end;

{ a cell whose text has a line break shows it: Wrap is turned on for it }
procedure TMainForm.WrapIfBroken;
var
  st: TCellStyle;
begin
  if (Model = nil) or (Pos(#10, Model.EditText(FGrid.Row, FGrid.Col)) = 0) then Exit;
  st := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  if st.Wrap then Exit;
  st.Wrap := True;
  ActiveSheet.Layout.SetStyle(FGrid.Row + 1, FGrid.Col + 1, st);
end;

{ Ctrl+Enter: what is typed goes into every cell of the selection (formulas with shifted references) }
procedure TMainForm.FillSelectionWithEntry;
var
  txt, msg: string;
  r, c: Integer;
  sel: TRect;
begin
  txt := FGrid.Editor.Text;
  r := FGrid.Row;
  c := FGrid.Col;
  sel := Trimmed(FGrid.Selection);
  FGrid.CancelEdit;
  RememberSel('Fill with entry');
  FNoRemember := True;
  { (the same formula in every cell: none of them spills over the next) }
  Model.Spill := False;
  try
    Model.SetCellText(r, c, txt);
  finally
    FNoRemember := False;
    Model.Spill := FSpill;
  end;
  if (sel.Left <> sel.Right) or (sel.Top <> sel.Bottom) then
  begin
    msg := CopyRange(ActiveSheet, NormRange(r + 1, c + 1, r + 1, c + 1), NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1));
    if msg <> '' then FStatus.RightText := msg;
  end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  FGrid.SetFocus;
end;

procedure TMainForm.InsertNow(isDate: Boolean);
var
  s: string;
begin
  if isDate then s := FormatDateTime('yyyy-mm-dd', Now) else s := FormatDateTime('hh:nn:ss', Now);
  if FGrid.Editing then FGrid.Editor.SelText := s
  else Model.SetCellText(FGrid.Row, FGrid.Col, s);
end;

{ the zoom steps: 25 50 75 100 125 150 200 300 400 }
function NextZoom(z: Integer; up: Boolean): Integer;
const
  Steps: array[0..8] of Integer = (25, 50, 75, 100, 125, 150, 200, 300, 400);
var
  i: Integer;
begin
  Result := z;
  if up then
  begin
    for i := 0 to High(Steps) do if Steps[i] > z then Exit(Steps[i]);
    Result := 400;
  end
  else
  begin
    for i := High(Steps) downto 0 do if Steps[i] < z then Exit(Steps[i]);
    Result := 25;
  end;
end;

procedure TMainForm.NameEnter(const s: string);
var
  k: Word;
begin
  FName.Text := s;
  k := VK_RETURN;
  NameKeyDown(FName, k, []);
end;

function TMainForm.StatusLeft: string;
begin
  Result := FStatus.LeftText;
end;

procedure TMainForm.GridZoom(Sender: TObject);
begin
  PutSetting('zoom', IntToStr(FGrid.Zoom));
  UpdateStatus;
end;

{ the fill handle was dragged: the selection goes on over the new cells like Fill Series }
procedure TMainForm.GridFill(Sender: TObject; const Src, Dst: TRect);
begin
  DragFill(Src, Dst);
end;

procedure TMainForm.DragFill(const Src, Dst: TRect);
var
  g: TRange;
  msg: string;
  toRight: Boolean;
begin
  toRight := Dst.Right > Src.Right;
  if toRight then
    g := NormRange(Src.Top + 1, Src.Left + 1, Src.Bottom + 1, Dst.Right + 1)
  else
    g := NormRange(Src.Top + 1, Src.Left + 1, Dst.Bottom + 1, Src.Right + 1);
  Remember('Fill', g.R1 - 1, g.C1 - 1, g.R2 - 1, g.C2 - 1);
  if toRight then msg := FillSeriesFrom(ActiveSheet, g, True, Src.Right - Src.Left + 1)
  else msg := FillSeriesFrom(ActiveSheet, g, False, Src.Bottom - Src.Top + 1);
  if msg <> '' then FStatus.RightText := msg;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

{ the columns of the block being sorted, for the choices of the window }
procedure TMainForm.SortLabels(HasHeader: Boolean; Names: TStrings);
var
  c: Integer;
  s: string;
begin
  Names.Clear;
  for c := FSortRange.C1 to FSortRange.C2 do
  begin
    s := 'Column ' + GridColumnLetters(c - 1);
    if HasHeader then
      if (ActiveSheet.Find(FSortRange.R1, c) <> nil) and (EditTextOf(ActiveSheet, FSortRange.R1, c) <> '') then
        s := s + ' - ' + Copy(EditTextOf(ActiveSheet, FSortRange.R1, c), 1, 30);
    Names.Add(s);
  end;
end;

{ Sort: the selection, or the block of data around the cell; the quick forms sort by the column of the cell }
{ Filter, Show All Rows and the hiding of rows and columns }
procedure TMainForm.DoFilter(cmd: TCmd);
var
  sel: TRect;
  g: TRange;
  names: TStringList;
  col, n, i: Integer;
  op: TFilterOp;
  value: string;
  header: Boolean;
  lay: TSheetLayout;
  before: TSheetSnap;
  what: string;
begin
  sel := Trimmed(FGrid.Selection);
  lay := ActiveSheet.Layout;
  case cmd of
    cmHideRows: what := 'Hide rows';
    cmHideCols: what := 'Hide columns';
    cmUnhide: what := 'Unhide';
    cmShowAllRows: what := 'Show all rows';
  else what := 'Filter';
  end;
  before := FUndo.LayoutSnap(ActiveSheet);
  case cmd of
    cmHideRows:
      for i := sel.Top to sel.Bottom do lay.SetRowHidden(i + 1, True);
    cmHideCols:
      for i := sel.Left to sel.Right do lay.SetColHidden(i + 1, True);
    cmUnhide:
      begin
        for i := Max(0, sel.Top - 1) to sel.Bottom + 1 do lay.SetRowHidden(i + 1, False);
        for i := Max(0, sel.Left - 1) to sel.Right + 1 do lay.SetColHidden(i + 1, False);
      end;
    cmShowAllRows, cmFilter:
      begin
        if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
        else g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
        if cmd = cmShowAllRows then ShowAllRows(ActiveSheet, g)
        else
        begin
          if g.R2 <= g.R1 then begin FStatus.RightText := 'There is nothing to filter here'; before.Free; Exit; end;
          header := GuessHeader(ActiveSheet, g);
          FSortRange := g;
          names := TStringList.Create;
          try
            SortLabels(header, names);
            if not FilterDialog(Self, names, FGrid.Col + 1 - g.C1, col, op, value) then begin before.Free; Exit; end;
          finally
            names.Free;
          end;
          n := FilterRows(ActiveSheet, g, header, g.C1 + col, op, value);
          FStatus.RightText := IntToStr(n) + ' rows match';
        end;
      end;
  end;
  if before.ViewDiffers(ActiveSheet) then FUndo.Keep(what, ActiveSheet, before) else before.Free;
  { the cell must not be left in a hidden row or column }
  FGrid.SelectCell(FGrid.Row, FGrid.Col);
  FCalc.RecalcChanged;        { a subtotal follows what shows }
  Model.Changed;
  Touch;
  UpdateStatus;
end;

{ the Names window; typing a new name in the name box does it too }
procedure TMainForm.FxLabelClick(Sender: TObject);
begin
  DoFunctionWizard;
end;

{ the function wizard: what was being typed waits while the window is open }
procedure TMainForm.DoFunctionWizard;
var
  call, keep: string;
  pos0: Integer;
  inFx: Boolean;
begin
  keep := '';
  pos0 := 0;
  inFx := (ActiveControl = FFx) and (FFx.Text <> '');
  if FGrid.Editing then
  begin
    keep := FGrid.Editor.Text;
    pos0 := FGrid.Editor.SelStart;
    FNoRemember := True;
    FGrid.CancelEdit;
    FNoRemember := False;
  end
  else if inFx then begin keep := FFx.Text; pos0 := FFx.SelStart; end;
  if FunctionDialog(Self, call) then
  begin
    if keep <> '' then
    begin
      if inFx then begin FFx.Text := keep; FFx.SelStart := pos0; FFx.SetFocus; end
      else begin FGrid.BeginEdit(keep, True); FGrid.Editor.SelStart := pos0; end;
    end;
    InsertText(call);
  end
  else if keep <> '' then
  begin
    if inFx then begin FFx.Text := keep; FFx.SetFocus; end
    else begin FGrid.BeginEdit(keep, True); FGrid.Editor.SelStart := pos0; end;
  end
  else FGrid.SetFocus;
end;

{ ---------------------------------------------------------------- printing }

function TMainForm.PrintRange(selection: Boolean): TRect;
var
  lr, lc, cr, cc: Integer;
begin
  if selection then Result := FGrid.Selection
  else
  begin
    Model.UsedExtent(lr, lc);
    if Model.ChartExtent(cr, cc) then
    begin
      lr := Max(lr, cr);
      lc := Max(lc, cc);
    end;
    Result := Rect(0, 0, Max(0, lc), Max(0, lr));
  end;
end;

function TMainForm.SheetSetup(const Ps: TSheetPageSetup; Selection: Boolean): TSheetPageSetup;
var
  lay: TSheetLayout;
  used: TRect;
  i: Integer;
  a: TRect;
begin
  Result := Ps;
  Result.Areas := nil;
  Result.SheetName := FBook.Names[FCurrent];
  lay := ActiveSheet.Layout;
  used := PrintRange(False);
  if not Selection then
    for i := 0 to High(lay.PrintAreas) do
      with lay.PrintAreas[i] do
      begin
        { a print area of whole columns or rows stops where the sheet does }
        a := Rect(C1 - 1, R1 - 1, C2 - 1, R2 - 1);
        if R2 >= MaxRow then a.Bottom := Max(a.Top, used.Bottom);
        if C2 >= MaxCol then a.Right := Max(a.Left, used.Right);
        Insert(a, Result.Areas, Length(Result.Areas));
      end;
  Result.RepeatTop := lay.TitleRow1 - 1;
  SetLength(Result.RowBreaks, Length(lay.RowBreaks));
  for i := 0 to High(lay.RowBreaks) do Result.RowBreaks[i] := lay.RowBreaks[i] - 1;
  SetLength(Result.ColBreaks, Length(lay.ColBreaks));
  for i := 0 to High(lay.ColBreaks) do Result.ColBreaks[i] := lay.ColBreaks[i] - 1;
  Result.RepeatBottom := lay.TitleRow2 - 1;
  Result.RepeatLeft := lay.TitleCol1 - 1;
  Result.RepeatRight := lay.TitleCol2 - 1;
end;

procedure TMainForm.PrintSetting(Cmd: TCmd);
var
  sh: TSheet;
  lay: TSheetLayout;
  sel: TRect;
  before: TSheetSnap;
  what: string;
  area: array of TMerge;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sh := ActiveSheet;
  lay := sh.Layout;
  sel := FGrid.Selection;
  before := nil;
  if FUndo <> nil then before := FUndo.LayoutSnap(sh);
  case Cmd of
    cmPrintArea:
      begin
        SetLength(area, 1);
        area[0].R1 := sel.Top + 1; area[0].C1 := sel.Left + 1;
        area[0].R2 := sel.Bottom + 1; area[0].C2 := sel.Right + 1;
        lay.PrintAreas := area;
        what := 'Set print area';
      end;
    cmPrintAreaClear:
      begin
        lay.PrintAreas := nil;
        what := 'Clear print area';
      end;
    cmRepeatRows:
      begin
        lay.TitleRow1 := sel.Top + 1;
        lay.TitleRow2 := sel.Bottom + 1;
        what := 'Repeat rows';
      end;
    cmRepeatCols:
      begin
        lay.TitleCol1 := sel.Left + 1;
        lay.TitleCol2 := sel.Right + 1;
        what := 'Repeat columns';
      end;
  else
    lay.TitleRow1 := 0; lay.TitleRow2 := 0; lay.TitleCol1 := 0; lay.TitleCol2 := 0;
    what := 'Stop repeating';
  end;
  sh.MarkChanged;
  if before <> nil then FUndo.Keep(what, sh, before);
  Touch;
  UpdateBar;
  case Cmd of
    cmPrintArea: FStatus.RightText := 'Printing this sheet prints only those cells';
    cmPrintAreaClear: FStatus.RightText := 'Printing this sheet prints all of it';
    cmRepeatRows: FStatus.RightText := 'Those rows print at the top of the following pages';
    cmRepeatCols: FStatus.RightText := 'Those columns print at the left of the following pages';
  else
    FStatus.RightText := 'No rows or columns are repeated';
  end;
end;

{ the sheet's own page setup, else what was printed with last }
function TMainForm.CurrentPage: TSheetPageSetup;
const
  Excel: array[0..3] of Integer = (9, 1, 5, 8);        { A4, Letter, Legal, A3 }
var
  p: TPageSetup;
  i: Integer;
begin
  Result := FPrintSetup;
  p := ActiveSheet.Layout.Page;
  if not p.Present then exit;
  for i := 0 to 3 do
    if Excel[i] = p.Paper then Result.Paper := i;
  Result.Landscape := p.Landscape;
  Result.LeftMm := p.Left * 25.4; Result.RightMm := p.Right * 25.4;
  Result.TopMm := p.Top * 25.4; Result.BottomMm := p.Bottom * 25.4;
  Result.HeadMm := p.HeadAt * 25.4; Result.FootMm := p.FootAt * 25.4;
  if p.Fit then begin Result.ScalePct := 0; Result.FitWide := p.FitWide; Result.FitTall := p.FitTall; end
  else begin Result.ScalePct := p.Scale; Result.FitWide := 1; Result.FitTall := 0; end;
  Result.Gridlines := p.Gridlines;
  Result.CentreH := p.CentreH;
  Result.CentreV := p.CentreV;
  Result.Header := p.Header;
  Result.Footer := p.Footer;
end;

{ whether the Print window came back with the choices it was opened with }
function SameChoices(const a, b: TSheetPageSetup): Boolean;
begin
  Result := (a.Paper = b.Paper) and (a.Landscape = b.Landscape) and (a.LeftMm = b.LeftMm) and (a.RightMm = b.RightMm) and
    (a.TopMm = b.TopMm) and (a.BottomMm = b.BottomMm) and (a.ScalePct = b.ScalePct) and (a.FitWide = b.FitWide) and
    (a.FitTall = b.FitTall) and (a.Gridlines = b.Gridlines) and (a.Header = b.Header) and (a.Footer = b.Footer);
end;

{ what was chosen in the Print window becomes the sheet's; what was not touched stays as the file had it }
procedure TMainForm.KeepPage(const chosen: TSheetPageSetup);
const
  Excel: array[0..3] of Integer = (9, 1, 5, 8);
var
  was: TSheetPageSetup;
  p: TPageSetup;
  before: TSheetSnap;
begin
  was := CurrentPage;
  FPrintSetup := chosen;
  p := ActiveSheet.Layout.Page;
  if not p.Present then
  begin
    p := ExcelPageSetup;
    { all of it is new to the sheet }
    was := Default(TSheetPageSetup);
    was.Paper := -1;
    was.ScalePct := -1;
    was.LeftMm := -1; was.RightMm := -1; was.TopMm := -1; was.BottomMm := -1; was.HeadMm := -1; was.FootMm := -1;
    was.Landscape := not chosen.Landscape;
    was.Gridlines := not chosen.Gridlines;
  end;
  if chosen.Paper <> was.Paper then p.Paper := Excel[Max(0, Min(3, chosen.Paper))];
  if chosen.Landscape <> was.Landscape then p.Landscape := chosen.Landscape;
  if chosen.LeftMm <> was.LeftMm then p.Left := chosen.LeftMm / 25.4;
  if chosen.RightMm <> was.RightMm then p.Right := chosen.RightMm / 25.4;
  if chosen.TopMm <> was.TopMm then p.Top := chosen.TopMm / 25.4;
  if chosen.BottomMm <> was.BottomMm then p.Bottom := chosen.BottomMm / 25.4;
  if chosen.HeadMm <> was.HeadMm then p.HeadAt := chosen.HeadMm / 25.4;
  if chosen.FootMm <> was.FootMm then p.FootAt := chosen.FootMm / 25.4;
  if (chosen.ScalePct <> was.ScalePct) or (chosen.FitWide <> was.FitWide) or (chosen.FitTall <> was.FitTall) then
  begin
    p.Fit := chosen.ScalePct = 0;
    if p.Fit then begin p.FitWide := chosen.FitWide; p.FitTall := chosen.FitTall; end
    else p.Scale := chosen.ScalePct;
  end;
  if chosen.Gridlines <> was.Gridlines then p.Gridlines := chosen.Gridlines;
  if chosen.Header <> was.Header then p.Header := chosen.Header;
  if chosen.Footer <> was.Footer then p.Footer := chosen.Footer;
  if SamePageSetup(p, ActiveSheet.Layout.Page) then exit;
  before := FUndo.LayoutSnap(ActiveSheet);
  ActiveSheet.Layout.Page := p;
  FUndo.Keep('Page setup', ActiveSheet, before);
  Touch;
end;

function TMainForm.PageNow: TSheetPageSetup;
begin
  Result := CurrentPage;
end;

function TMainForm.PrintCount(const Ps: TSheetPageSetup; Selection: Boolean): Integer;
begin
  Result := SheetPageCount(Model, PrintRange(Selection), SheetSetup(Ps, Selection));
end;

function TMainForm.PrintToPdf(const fn: string; const Ps: TSheetPageSetup; Selection: Boolean): Integer;
begin
  Result := ExportSheetPdf(Model, PrintRange(Selection), SheetSetup(Ps, Selection), ChangeFileExt(ExtractFileName(FFile), ''), fn);
end;

{ another workbook: another window, a program of its own (the formulas of one workbook know only their own sheet names) }
procedure TMainForm.StartWindow(const fn: string);
var
  p: TProcess;
begin
  p := TProcess.Create(nil);
  try
    p.Executable := ParamStr(0);
    if fn <> '' then p.Parameters.Add(fn);
    p.Options := [poNoConsole];
    try
      p.Execute;
    except
      on E: Exception do MessageDlg('New Window', E.Message, mtError, [mbOK], 0);
    end;
  finally
    p.Free;
  end;
end;

procedure TMainForm.DoOpenWindow;
var
  d: TOpenDialog;
begin
  d := TOpenDialog.Create(Self);
  try
    d.Filter := 'Spreadsheets (*.ods;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)|*.ods;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt|All files|*';
    d.InitialDir := GetSetting('dir', GetUserDir);
    if d.Execute then StartWindow(d.FileName);
  finally
    d.Free;
  end;
end;

function TMainForm.PrintTitle: string;
begin
  Result := ChangeFileExt(ExtractFileName(FFile), '');
  if Result = '' then Result := 'mkcalc';
end;

{ from the Print window: the pages with the choices made there }
procedure TMainForm.PreviewSetup(const Ps: TSheetPageSetup; Selection: Boolean);
begin
  try
    PreviewDialog(Self, Model, PrintRange(Selection), SheetSetup(Ps, Selection), PrintTitle, False);
  except
    on E: Exception do MessageDlg('Print Preview', E.Message, mtError, [mbOK], 0);
  end;
end;

{ the cells an export takes: all that are filled, or those of them that are selected (from 1) }
function TMainForm.JsonRange(onlySelection: Boolean; out r1, c1, r2, c2: Integer): Boolean;
var
  sel: TRect;
begin
  Result := FilledRange(ActiveSheet, r1, c1, r2, c2);
  if not Result or not onlySelection then exit;
  sel := FGrid.Selection;
  r1 := Max(r1, sel.Top + 1); c1 := Max(c1, sel.Left + 1);
  r2 := Min(r2, sel.Bottom + 1); c2 := Min(c2, sel.Right + 1);
  Result := (r1 <= r2) and (c1 <= c2);
end;

function TMainForm.ExportJsonTo(const fn: string; headings, onlySelection: Boolean): Integer;
var
  r1, c1, r2, c2: Integer;
  json, path, temp: string;
  f: TFileStream;
begin
  Result := 0;
  json := '[]'#10;
  FCalc.Recalc;
  if JsonRange(onlySelection, r1, c1, r2, c2) then json := RangeToJson(ActiveSheet, r1, c1, r2, c2, headings, Result);
  path := SaveTarget(fn);
  temp := TempBeside(path);
  try
    f := TFileStream.Create(temp, fmCreate);
    try
      f.WriteBuffer(json[1], Length(json));
    finally
      f.Free;
    end;
    PutInPlace(temp, path);
  except
    DeleteFile(temp);
    raise;
  end;
end;

{ the disk at the right end of the menu bar }
procedure TMainForm.SaveClicked(Sender: TObject);
begin
  if FGrid.Editing then FGrid.CommitEdit;
  SaveDoc(False);
  FGrid.SetFocus;
end;

procedure TMainForm.DoExportJson;
var
  r1, c1, r2, c2, n: Integer;
  multi, only, headings: Boolean;
  d: TSaveDialog;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  multi := (FGrid.Selection.Right > FGrid.Selection.Left) or (FGrid.Selection.Bottom > FGrid.Selection.Top);
  only := multi;
  FCalc.Recalc;
  if not JsonRange(only, r1, c1, r2, c2) then
  begin
    MessageDlg('Export JSON', 'There is nothing to export: the cells are empty.', mtInformation, [mbOK], 0);
    Exit;
  end;
  headings := HasHeadings(ActiveSheet, r1, c1, r2, c2);
  if not JsonDialog(Self, headings, only, multi) then begin FGrid.SetFocus; Exit; end;
  d := TSaveDialog.Create(Self);
  try
    d.Title := 'Export JSON';
    d.Filter := 'JSON (*.json)|*.json|All files|*';
    d.DefaultExt := 'json';
    d.Options := d.Options + [ofOverwritePrompt];
    d.FileName := PrintTitle;
    d.InitialDir := GetSetting('dir', GetUserDir);
    if d.Execute then
    try
      n := ExportJsonTo(d.FileName, headings, only);
      FStatus.RightText := 'Exported ' + IntToStr(n) + ' rows as ' + ExtractFileName(d.FileName);
    except
      on E: Exception do MessageDlg('Export JSON', E.Message, mtError, [mbOK], 0);
    end;
  finally
    d.Free;
  end;
  FGrid.SetFocus;
end;

{ File > Print Preview: with the paper and scale of last time }
procedure TMainForm.DoPreview;
var
  wantPrint: Boolean;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  try
    wantPrint := PreviewDialog(Self, Model, PrintRange(False), SheetSetup(CurrentPage, False), PrintTitle, True);
  except
    on E: Exception do begin MessageDlg('Print Preview', E.Message, mtError, [mbOK], 0); wantPrint := False; end;
  end;
  if wantPrint then DoPrint else FGrid.SetFocus;
end;

procedure TMainForm.SetZoomText(const s: string);
var
  v: Integer;
begin
  v := StrToIntDef(Trim(StringReplace(s, '%', '', [])), 0);
  if v > 0 then FGrid.Zoom := Max(25, Min(400, v));
end;

procedure TMainForm.DoPrint;
var
  chosen: TSheetPageSetup;
  act: TPrintAction;
  sel, multi: Boolean;
  printer, err, tmp: string;
  copies, n: Integer;
  d: TSaveDialog;
  title: string;
begin
  multi := (FGrid.Selection.Right > FGrid.Selection.Left) or (FGrid.Selection.Bottom > FGrid.Selection.Top);
  sel := multi;
  chosen := CurrentPage;
  act := PrintDialog(Self, chosen, sel, multi, printer, copies, @PrintCount, @PreviewSetup);
  { closed without printing: the choices are kept all the same, but a sheet is only touched when something was changed }
  if act = paCancel then
  begin
    if not SameChoices(chosen, CurrentPage) then KeepPage(chosen);
    FGrid.SetFocus;
    Exit;
  end;
  KeepPage(chosen);
  title := PrintTitle;
  try
    if act = paPdf then
    begin
      d := TSaveDialog.Create(Self);
      try
        d.Filter := 'PDF (*.pdf)|*.pdf';
        d.DefaultExt := 'pdf';
        d.Options := d.Options + [ofOverwritePrompt];
        d.FileName := title;
        d.InitialDir := GetSetting('dir', GetUserDir);
        if not d.Execute then Exit;
        n := PrintToPdf(d.FileName, chosen, sel);
        FStatus.RightText := 'Saved ' + IntToStr(n) + ' pages as ' + ExtractFileName(d.FileName);
      finally
        d.Free;
      end;
    end
    else
    begin
      tmp := GetTempFileName(GetTempDir, 'mkc') + '.pdf';
      try
        n := PrintToPdf(tmp, chosen, sel);
        if PrintPdfFile(tmp, printer, title, copies, err) then FStatus.RightText := 'Sent ' + IntToStr(n) + ' pages to ' + printer
        else MessageDlg('Print', err, mtError, [mbOK], 0);
      finally
        DeleteFile(tmp);
      end;
    end;
  except
    on E: Exception do MessageDlg('Print', E.Message, mtError, [mbOK], 0);
  end;
  FGrid.SetFocus;
end;

{ Data > AutoFilter: buttons in the first row of the data, a list of choices under each }
procedure TMainForm.DoAutoFilter;
var
  sel: TRect;
  g: TRange;
  lay: TSheetLayout;
  r, t: Integer;
  area: TFilterArea;
  before: TSheetSnap;
begin
  lay := ActiveSheet.Layout;
  before := FUndo.LayoutSnap(ActiveSheet);
  { in a table it is the table's own buttons that come and go }
  t := lay.TableAt(FGrid.Row + 1, FGrid.Col + 1);
  if (t >= 0) and lay.Tables[t].Header then
  begin
    area := TableFilterArea(ActiveSheet, t);
    lay.Tables[t].Filter := not lay.Tables[t].Filter;
    if not lay.Tables[t].Filter then
    begin
      lay.Tables[t].Columns := Copy(lay.Tables[t].Columns);
      for r := 0 to High(lay.Tables[t].Columns) do
      begin
        lay.Tables[t].Columns[r].Filtered := False;
        lay.Tables[t].Columns[r].FilterRaw := '';
      end;
      for r := area.Head + 1 to area.Last do lay.SetRowHidden(r, False);
    end;
    Inc(lay.TablesVersion);
  end
  else if lay.AutoOn then
  begin
    for r := lay.AutoR1 + 1 to lay.AutoR2 do lay.SetRowHidden(r, False);
    lay.AutoR1 := 0;
    SetLength(lay.AutoCols, 0);
    SetLength(lay.AutoVals, 0);
  end
  else
  begin
    sel := Trimmed(FGrid.Selection);
    if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
    else g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
    if g.R2 <= g.R1 then begin FStatus.RightText := 'There is nothing to filter here'; before.Free; Exit; end;
    lay.AutoR1 := g.R1; lay.AutoC1 := g.C1; lay.AutoR2 := g.R2; lay.AutoC2 := g.C2;
    SetLength(lay.AutoCols, 0);
    SetLength(lay.AutoVals, 0);
  end;
  FUndo.Keep('AutoFilter', ActiveSheet, before);
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
  UpdateStatus;
end;

{ a click on a button of the AutoFilter row }
procedure TMainForm.GridCellButton(Sender: TObject; r, c: Integer);
var
  chosen: string;
  rc: TRect;
  vals: TStringList;
  i: Integer;
begin
  FListCell := not FilterAreaAt(ActiveSheet, r + 1, c + 1, FAutoArea);
  FAutoCol := c + 1;
  vals := TStringList.Create;
  try
    FAutoItems.Clear;
    if FListCell then
    begin
      i := ActiveSheet.Layout.ValAt(r + 1, c + 1);
      if i < 0 then Exit;
      ValListItems(ActiveSheet, ActiveSheet.Layout.Val(i), vals, FCalc);
      for i := 0 to Min(vals.Count, 300) - 1 do FAutoItems.Add(vals[i]);
    end
    else
    begin
      AreaValues(ActiveSheet, FAutoArea, FAutoCol, vals);
      FAutoItems.Add('Sort A to Z');
      FAutoItems.Add('Sort Z to A');
      FAutoItems.Add('(All)');
      FAutoItems.Add('(Choose several...)');
      for i := 0 to Min(vals.Count, 300) - 1 do FAutoItems.Add(vals[i]);
    end;
  finally
    vals.Free;
  end;
  if not FGrid.CellRect(r, c, rc) then Exit;
  if FListCell then i := FAutoItems.IndexOf(Model.CellText(r, c))
  else
  begin
    if not AreaCriterion(ActiveSheet, FAutoArea, FAutoCol, chosen) then i := 2
    else if Copy(chosen, 1, 1) = AutoAny then i := 3
    else i := FAutoItems.IndexOf(chosen);
  end;
  FAutoList.Popup(Self, FGrid.ClientToScreen(Point(rc.Left, rc.Bottom)), Max(S_(200), rc.Right - rc.Left), FAutoItems, i);
end;

{ after a sort or a choice under a filter button: the rows that show, the Undo step, the screen }
procedure TMainForm.Filtered(before: TSheetSnap; sorted: Boolean);
begin
  FStatus.RightText := IntToStr(ApplyFilters(ActiveSheet, FAutoArea)) + ' of ' + IntToStr(FAutoArea.Last - FAutoArea.Head) + ' rows shown';
  { after a sort other rows may be hidden: that goes back together with the cells }
  if before.ViewDiffers(ActiveSheet) then
  begin
    if sorted then FUndo.Keep('Sort', ActiveSheet, before, True) else FUndo.Keep('Filter', ActiveSheet, before);
  end
  else before.Free;
  FGrid.SelectCell(FGrid.Row, FGrid.Col);
  FCalc.RecalcChanged;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.SortFiltered(descending: Boolean);
var
  keys: array[0..0] of TSortKeySpec;
  g: TRange;
  msg: string;
  before: TSheetSnap;
begin
  before := FUndo.LayoutSnap(ActiveSheet);
  { (a table's totals row stays where it is) }
  g := NormRange(FAutoArea.Head, FAutoArea.C1, FAutoArea.Last, FAutoArea.C2);
  keys[0].Col := FAutoCol;
  keys[0].Descending := descending;
  Remember('Sort', g.R1 - 1, g.C1 - 1, g.R2 - 1, g.C2 - 1);
  msg := SortBlock(ActiveSheet, g, keys, True);
  if msg <> '' then FStatus.RightText := msg;
  FCalc.Recalc;
  Filtered(before, True);
end;

procedure TMainForm.FilterColumn(const criterion: string; on_: Boolean);
var
  before: TSheetSnap;
begin
  before := FUndo.LayoutSnap(ActiveSheet);
  SetAreaCriterion(ActiveSheet, FAutoArea, FAutoCol, criterion, on_);
  Filtered(before, False);
end;

{ what the column of the last button holds, '' standing for blank cells, and which of it shows now }
procedure TMainForm.ChoiceLists(values, ticked: TStrings);
var
  r: Integer;
  criterion: string;
begin
  AreaValues(ActiveSheet, FAutoArea, FAutoCol, values);
  for r := FAutoArea.Head + 1 to FAutoArea.Last do
    if AutoText(ActiveSheet, r, FAutoCol) = '' then
    begin
      values.Add('');
      Break;
    end;
  if AreaCriterion(ActiveSheet, FAutoArea, FAutoCol, criterion) and (Copy(criterion, 1, 1) <> AutoRule) then
    ChoicesIn(criterion, ticked)
  else ticked.Assign(values);
end;

{ the choice made: all of them is no filter at all }
procedure TMainForm.ShowChosen(values, ticked: TStrings);
begin
  if ticked.Count = 0 then Exit;
  if ticked.Count >= values.Count then FilterColumn('', False)
  else FilterColumn(ChoiceOf(ticked), True);
end;

procedure TMainForm.ChooseSeveral;
var
  values, ticked: TStringList;
begin
  values := TStringList.Create;
  ticked := TStringList.Create;
  try
    ChoiceLists(values, ticked);
    if ChooseValuesDialog(Self, values, ticked) then ShowChosen(values, ticked);
  finally
    values.Free;
    ticked.Free;
  end;
end;

{ for a test: the button at (r, c) from 0, and these values ticked }
procedure TMainForm.ChooseAt(r, c: Integer; const picked: array of string);
var
  values, ticked: TStringList;
  i: Integer;
begin
  if not FilterAreaAt(ActiveSheet, r + 1, c + 1, FAutoArea) then Exit;
  FAutoCol := c + 1;
  values := TStringList.Create;
  ticked := TStringList.Create;
  try
    ChoiceLists(values, ticked);
    ticked.Clear;
    for i := 0 to High(picked) do ticked.Add(picked[i]);
    ShowChosen(values, ticked);
  finally
    values.Free;
    ticked.Free;
  end;
end;

procedure TMainForm.AutoPicked(Sender: TObject);
var
  lay: TSheetLayout;
begin
  lay := ActiveSheet.Layout;
  if FListCell then
  begin
    if FAutoList.Picked >= 0 then
    begin
      Model.SetCellText(FGrid.Row, FGrid.Col, FAutoItems[FAutoList.Picked]);
      UpdateBar;
    end;
    FGrid.SetFocus;
    Exit;
  end;
  if (FAutoList.Picked >= 0) and ((FAutoArea.Table >= 0) or lay.AutoOn) and (FAutoArea.Table <= High(lay.Tables)) then
    case FAutoList.Picked of
      0, 1: SortFiltered(FAutoList.Picked = 1);
      2: FilterColumn('', False);
      3: ChooseSeveral;
    else
      FilterColumn(FAutoItems[FAutoList.Picked], True);
    end;
  FGrid.SetFocus;
end;

{ ---------------------------------------------------------------- helper programs (docs/HELPERS.md) }

function HelpersPath: string;
begin
  if SettingsDir <> '' then Result := IncludeTrailingPathDelimiter(SettingsDir) + 'helpers.txt'
  else Result := GetAppConfigDir(False) + 'helpers.txt';
end;

{ reads the helpers file, asks each program what it offers, and puts the actions into the Helpers menu }
procedure TMainForm.LoadHelpers;
var
  info: THelperInfo;
  err, combo, own: string;
  i, h, a, k, prev: Integer;
  vk: Word;
  sh: TShiftState;
begin
  FMenu.RemoveItems(HelperCmdBase, HelperCmdBase + 9999);
  FMenu.RemoveItems(Ord(cmHelperSep), Ord(cmHelperSep));
  SetLength(FHelpers, 0);
  ReadHelperConfig(HelpersPath, FHelperCmds, FHelperKeys);
  for i := 0 to FHelperCmds.Count - 1 do
    if DescribeHelper(FHelperCmds[i], info, err) and (Length(info.Actions) > 0) and (Length(FHelpers) < 20) then
    begin
      SetLength(FHelpers, Length(FHelpers) + 1);
      FHelpers[High(FHelpers)] := info;
    end;
  if Length(FHelpers) = 0 then Exit;
  FMenu.InsertItemAfter(Ord(cmHelpers), '', Ord(cmHelperSep), True);
  prev := Ord(cmHelperSep);
  for h := 0 to High(FHelpers) do
    for a := 0 to Min(99, High(FHelpers[h].Actions)) do
    begin
      own := FHelpers[h].Name + '/' + FHelpers[h].Actions[a].Id;
      combo := '';
      for k := 0 to FHelperKeys.Count - 1 do
        if SameText(Copy(FHelperKeys[k], Pos('|', FHelperKeys[k]) + 1, MaxInt), own) then
          combo := Copy(FHelperKeys[k], 1, Pos('|', FHelperKeys[k]) - 1);
      if combo = '' then combo := FHelpers[h].Actions[a].Key;
      { a key that something else has is left off }
      if not (ParseShortcut(combo, vk, sh) and not FMenu.FindShortcut(vk, sh, k)) then begin vk := 0; sh := []; end;
      FMenu.InsertItemAfter(prev, FHelpers[h].Actions[a].Caption, HelperCmdBase + h * 100 + a, False, vk, sh);
      prev := HelperCmdBase + h * 100 + a;
    end;
end;

procedure TMainForm.HelperWait;
begin
  Application.ProcessMessages;
end;

const
  MaxKeptRequest = 200000;

{ what the user agrees to when a block from a file is run again }
function HelperPrint(const hr: THelperRun): string;
begin
  Result := 'helper'#0 + hr.Helper + #0 + hr.Action + #0 + hr.Sent;
  if hr.Sent = '' then
    Result := Result + #0 + IntToStr(hr.InR) + ',' + IntToStr(hr.InC) + ',' + IntToStr(hr.InRows) + ',' + IntToStr(hr.InCols);
end;

{ a helper is run with the selection; what it answers goes into the cells from the top left corner of the selection }
procedure TMainForm.RunHelperAction(HelperIdx, ActionIdx: Integer);
var
  info: THelperInfo;
  res: TCellReply;
  sel: TRect;
  g: TRange;
  request, err, id: string;
  sheetNo, r, c, over: Integer;
  sh: TSheet;
  hr: THelperRun;
begin
  if (HelperIdx < 0) or (HelperIdx > High(FHelpers)) then Exit;
  info := FHelpers[HelperIdx];
  if (ActionIdx < 0) or (ActionIdx > High(info.Actions)) then Exit;
  CloseFlatPopups;
  if FGrid.Editing then FGrid.CommitEdit;
  sel := FGrid.Selection;
  g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  sheetNo := FCurrent;
  sh := ActiveSheet;
  r := g.R1;
  c := g.C1;
  id := info.Actions[ActionIdx].Id;
  request := HelperRequest(sh, FBook.Names[FCurrent], g, id);
  if not CallHelper(info, request, id, res) then Exit;
  if res.Cancelled or (sheetNo <> FCurrent) then Exit;
  if (r + res.Height - 1 <= MaxRow) and (c + res.Width - 1 <= MaxCol) then
  begin
    { one cell over one cell is what was asked for; a block that would cover other things asks first }
    over := HelperOverwrites(sh, r, c, res);
    if ((res.Height > 1) or (res.Width > 1)) and (over > 0) and not FHelperNoAsk then
      if MessageDlg(info.Name, 'The result fills ' + IntToStr(res.Height) + ' rows by ' + IntToStr(res.Width) + ' columns and replaces ' +
        IntToStr(over) + ' cells that hold something. Continue?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes then Exit;
    Remember(info.Actions[ActionIdx].Caption, r - 1, c - 1, r + res.Height - 2, c + res.Width - 2);
  end;
  err := PutHelperReply(sh, r, c, res);
  if err <> '' then
  begin
    MessageDlg(info.Name, err, mtError, [mbOK], 0);
    Exit;
  end;
  { kept, so that it can be run again; a very large request is not worth its room in the file }
  if Length(request) <= MaxKeptRequest then
  begin
    hr := Default(THelperRun);
    hr.Helper := info.Name;
    hr.Action := id;
    hr.Caption := info.Actions[ActionIdx].Caption;
    hr.R := r; hr.C := c; hr.Rows := res.Height; hr.Cols := res.Width;
    hr.InR := g.R1; hr.InC := g.C1; hr.InRows := g.R2 - g.R1 + 1; hr.InCols := g.C2 - g.C1 + 1;
    hr.Sent := request;
    sh.Layout.AddRun(hr);
    Trust(QueryDir, HelperPrint(hr));
  end;
  ShowHelperBlock(r, c, res);
end;

{ runs the program; the window goes on painting but takes no input.  False after saying what went wrong }
function TMainForm.CallHelper(const info: THelperInfo; const request, id: string; out res: TCellReply): Boolean;
begin
  FHelperBusy := True;
  Enabled := False;
  Screen.Cursor := crHourGlass;
  FStatus.RightText := 'Waiting for ' + info.Name + '...';
  try
    Result := RunCellHelper(info, request, id, @HelperWait, res);
  finally
    Screen.Cursor := crDefault;
    Enabled := True;
    FHelperBusy := False;
    TakeKeyboardBack;
  end;
  UpdateStatus;
  if not Result then MessageDlg(info.Name, res.Error, mtError, [mbOK], 0);
end;

procedure TMainForm.ShowHelperBlock(r, c: Integer; const res: TCellReply);
begin
  FCalc.Recalc;
  { the block that was filled is selected, the cursor on its first cell }
  FGrid.SelectCell(r + res.Height - 2, c + res.Width - 2);
  FGrid.SelectCell(r - 1, c - 1, True);
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  if res.Notice <> '' then FStatus.RightText := res.Notice;
  FGrid.SetFocus;
end;

function TMainForm.HelperBlockOf(sheetNo, col: Integer): Integer;
begin
  Result := FBook[sheetNo].Layout.RunAt(1, col + 1);
end;

function TMainForm.HelperBlockAtCursor(out idx: Integer): Boolean;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  idx := ActiveSheet.Layout.RunAt(FGrid.Row + 1, FGrid.Col + 1);
  Result := idx >= 0;
  if not Result then
    MessageDlg('Helper Programs', 'Put the cursor in a block that a helper program filled.', mtInformation, [mbOK], 0);
end;

function TMainForm.RunHelperAgain(sheetNo, idx: Integer): Boolean;
var
  sh: TSheet;
  hr: THelperRun;
  info: THelperInfo;
  res: TCellReply;
  request, err: string;
  h, a, i, j, over: Integer;
  found: Boolean;
  cell: TCell;
begin
  Result := False;
  CloseFlatPopups;
  sh := FBook[sheetNo];
  hr := sh.Layout.HelperRun(idx);
  found := False;
  for h := 0 to High(FHelpers) do
    if not found and SameText(FHelpers[h].Name, hr.Helper) then
      for a := 0 to High(FHelpers[h].Actions) do
        if FHelpers[h].Actions[a].Id = hr.Action then
        begin
          info := FHelpers[h];
          found := True;
        end;
  if not found then
  begin
    MessageDlg('Helper Programs', 'This block was filled by "' + hr.Caption + '" of ' + hr.Helper +
      ', which is not among your helper programs.', mtInformation, [mbOK], 0);
    exit;
  end;
  if sheetNo <> FCurrent then ShowSheet(sheetNo);
  if not FHelperNoAsk and not IsTrusted(QueryDir, HelperPrint(hr)) then
  begin
    if MessageDlg('Run this helper?', 'This workbook wants to run "' + hr.Caption + '" of your helper program "' + info.Name +
      '" with data kept in the file. Run it only if you trust where the file came from.', mtWarning, [mbYes, mbNo], 0) <> mrYes then exit;
    Trust(QueryDir, HelperPrint(hr));
  end;
  request := hr.Sent;
  if request = '' then
    request := HelperRequest(sh, FBook.Names[sheetNo],
      NormRange(hr.InR, hr.InC, hr.InR + hr.InRows - 1, hr.InC + hr.InCols - 1), hr.Action);
  if not CallHelper(info, request, hr.Action, res) then exit;
  if res.Cancelled or (sheetNo <> FCurrent) then exit;
  if (hr.R + res.Height - 1 > MaxRow) or (hr.C + res.Width - 1 > MaxCol) then
  begin
    MessageDlg(info.Name, 'The result does not fit on the sheet here.', mtError, [mbOK], 0);
    exit;
  end;
  if (hr.Sent = '') and (hr.InR < hr.R + res.Height) and (hr.InR + hr.InRows > hr.R) and
     (hr.InC < hr.C + res.Width) and (hr.InC + hr.InCols > hr.C) then
  begin
    MessageDlg(info.Name, 'The result is now so large that it would replace its own input cells.', mtError, [mbOK], 0);
    exit;
  end;
  { what would be written over outside the block that is there }
  over := 0;
  for i := hr.R to hr.R + res.Height - 1 do
    for j := hr.C to hr.C + res.Width - 1 do
      if (i >= hr.R + hr.Rows) or (j >= hr.C + hr.Cols) then
      begin
        cell := sh.Find(i, j);
        if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then Inc(over);
      end;
  if (over > 0) and not FHelperNoAsk then
    if MessageDlg(info.Name, 'The result now fills ' + IntToStr(res.Height) + ' rows by ' + IntToStr(res.Width) +
      ' columns and replaces ' + IntToStr(over) + ' cells that hold something. Continue?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes then exit;
  Remember('Run Again', hr.R - 1, hr.C - 1, hr.R + Max(hr.Rows, res.Height) - 2, hr.C + Max(hr.Cols, res.Width) - 2);
  for i := hr.R to hr.R + hr.Rows - 1 do
    for j := hr.C to hr.C + hr.Cols - 1 do
      if sh.Find(i, j) <> nil then sh.Put(i, j, '');
  err := PutHelperReply(sh, hr.R, hr.C, res);
  if err <> '' then
  begin
    MessageDlg(info.Name, err, mtError, [mbOK], 0);
    exit;
  end;
  hr.Rows := res.Height;
  hr.Cols := res.Width;
  sh.Layout.AddRun(hr);
  ShowHelperBlock(hr.R, hr.C, res);
  Result := True;
end;

function TMainForm.SetHelperInput(sheetNo, idx: Integer; const area: string): string;
var
  sh: TSheet;
  hr: THelperRun;
  g: TRange;
begin
  sh := FBook[sheetNo];
  hr := sh.Layout.HelperRun(idx);
  if not ParseRangeText(sh, StringReplace(Trim(area), ':', '..', []), g) then exit('Write the cells like D1 or D1:E5.');
  g := NormRange(g.R1, g.C1, g.R2, g.C2);
  if (g.R1 < hr.R + hr.Rows) and (g.R2 >= hr.R) and (g.C1 < hr.C + hr.Cols) and (g.C2 >= hr.C) then
    exit('The input cells must be outside the block the helper fills.');
  Remember('Input Cells', hr.R - 1, hr.C - 1, hr.R - 1, hr.C - 1);
  hr.InR := g.R1; hr.InC := g.C1; hr.InRows := g.R2 - g.R1 + 1; hr.InCols := g.C2 - g.C1 + 1;
  hr.Sent := '';
  sh.Layout.AddRun(hr);
  Trust(QueryDir, HelperPrint(hr));
  Touch;
  Result := '';
end;

procedure TMainForm.DoHelperInput;
var
  idx: Integer;
  hr: THelperRun;
  s, why: string;
begin
  CloseFlatPopups;
  if not HelperBlockAtCursor(idx) then exit;
  hr := ActiveSheet.Layout.HelperRun(idx);
  s := '';
  if hr.Sent = '' then
  begin
    s := ColName(hr.InC) + IntToStr(hr.InR);
    if (hr.InRows > 1) or (hr.InCols > 1) then s := s + ':' + ColName(hr.InC + hr.InCols - 1) + IntToStr(hr.InR + hr.InRows - 1);
  end;
  if InputQuery('Input Cells', 'Run Again reads these cells:', s) then
  begin
    why := SetHelperInput(FCurrent, idx, s);
    if why <> '' then MessageDlg('Input Cells', why, mtError, [mbOK], 0);
  end;
  FGrid.SetFocus;
end;

{ '' when the key can be used for the action Who }
function TMainForm.HelperKeyCheck(const Combo, Who: string): string;
var
  vk: Word;
  sh: TShiftState;
  cmd, h, a: Integer;
begin
  Result := '';
  if not ParseShortcut(Combo, vk, sh) then Exit('not a key; use Ctrl, Alt or Shift with a letter, digit or F1-F12');
  if FMenu.FindShortcut(vk, sh, cmd) then
  begin
    { the key the action has now is not a conflict with itself }
    for h := 0 to High(FHelpers) do
      for a := 0 to High(FHelpers[h].Actions) do
        if (cmd = HelperCmdBase + h * 100 + a) and (FHelpers[h].Name + '/' + FHelpers[h].Actions[a].Id = Who) then Exit;
    Exit('already used by a menu item');
  end;
  if (sh = [ssCtrl]) and (vk in [VK_C, VK_V, VK_X, VK_Z, VK_Y, VK_A]) then Exit('a standard editing key');
end;

procedure TMainForm.ManageHelpers;
var
  cmds, keys: TStringList;
begin
  cmds := TStringList.Create;
  keys := TStringList.Create;
  try
    cmds.Assign(FHelperCmds);
    keys.Assign(FHelperKeys);
    if HelperDialog(Self, cmds, keys, @HelperKeyCheck) then
    begin
      WriteHelperConfig(HelpersPath, cmds, keys);
      LoadHelpers;
      FStatus.RightText := IntToStr(Length(FHelpers)) + ' helper(s) in the Helpers menu';
    end;
  finally
    cmds.Free;
    keys.Free;
  end;
  FGrid.SetFocus;
end;

{ an entry that breaks a validation rule: the message; True when the user goes on anyway }
function TMainForm.EntryRefused(const Rule: TValRule; const Msg: string): Boolean;
var
  title: string;
begin
  title := Rule.Title;
  if title = '' then title := 'Invalid entry';
  case Rule.Style of
    1: Result := MessageDlg(title, Msg + #10#10'Keep it anyway?', mtWarning, [mbYes, mbNo], 0) = mrYes;
    2: Result := MessageDlg(title, Msg, mtInformation, [mbOK, mbCancel], 0) = mrOk;
  else
    begin
      MessageDlg(title, Msg, mtError, [mbOK], 0);
      Result := False;
    end;
  end;
end;

{ Data > Validation: the rule of the cells under the cursor, or a new one for the selection }
procedure TMainForm.DoValidation;
var
  sel: TRect;
  rule: TValRule;
  idx: Integer;
  remove: Boolean;
  lay: TSheetLayout;
  before: TSheetSnap;
begin
  sel := Trimmed(FGrid.Selection);
  lay := ActiveSheet.Layout;
  idx := lay.ValAt(sel.Top + 1, sel.Left + 1);
  if idx >= 0 then rule := lay.Val(idx)
  else
  begin
    rule := NewValRule(NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), 0, 0, '0', '100');
  end;
  if ValidationDialog(Self, ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), idx >= 0, rule, remove) then
  begin
    before := FUndo.LayoutSnap(ActiveSheet);
    if remove then
    begin
      if idx >= 0 then lay.DeleteVal(idx);
    end
    else if idx >= 0 then lay.SetVal(idx, rule)
    else lay.AddVal(rule);
    FUndo.Keep('Validation', ActiveSheet, before);
    Model.Changed;
    Touch;
  end;
  FGrid.SetFocus;
end;

{ ---------------------------------------------------------------- charts }

{ Insert > Chart: of the selection, or of the block of data around the cell }
{ the cells a new table would be made of; False when there is nothing in them }
function TMainForm.TableCells(out g: TRange): Boolean;
var
  sel: TRect;
  lastRow, lastCol, r, c: Integer;
  cell: TCell;
begin
  sel := FGrid.Selection;
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
  else
  begin
    g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
    { whole columns or rows: only as far as there is anything }
    Model.UsedExtent(lastRow, lastCol);
    if g.R2 - g.R1 > 1000 then g.R2 := Max(g.R1, Min(g.R2, lastRow + 1));
    if g.C2 - g.C1 > 100 then g.C2 := Max(g.C1, Min(g.C2, lastCol + 1));
  end;
  for r := g.R1 to g.R2 do
    for c := g.C1 to g.C2 do
    begin
      cell := ActiveSheet.Find(r, c);
      if (cell <> nil) and ((cell.Formula <> nil) or (cell.Raw <> '')) then exit(True);
    end;
  Result := False;
end;

function TMainForm.MakeTableHere(hasHeader: Boolean): string;
var
  g: TRange;
  sh: TSheet;
  n, i: Integer;
  called: string;
begin
  if not TableCells(g) then exit('There is nothing here to make a table of');
  n := 1;
  repeat
    called := 'Table' + IntToStr(n);
    Inc(n);
  until not FBook.FindTable(called, sh, i);
  Result := CanMakeTable(ActiveSheet, g, hasHeader);
  if Result <> '' then exit;
  RememberAll('Make table');
  { putting a header row in moves cells other sheets may refer to }
  if not hasHeader then RememberReferring('Make table', ActiveSheet);
  Result := MakeTable(ActiveSheet, g, hasHeader, called);
  if Result <> '' then
  begin
    DoUndo(False);         { the cells below could not be moved: everything goes back }
    exit;
  end;
  Touch;
  FCalc.Recalc;
  Model.Changed;
  FGrid.SelectCell(g.R1 - 1, g.C1 - 1);
  FGrid.Invalidate;
  UpdateBar;
  UpdateStatus;
  FStatus.RightText := called + ' made';
end;

procedure TMainForm.DoMakeTable;
var
  g: TRange;
  answer: Integer;
  msg: string;
begin
  if not TableCells(g) then
  begin
    FStatus.RightText := 'There is nothing here to make a table of';
    Exit;
  end;
  answer := MessageDlg(AppName_, 'Make a table of ' + CellAddress(g.R1 - 1, g.C1 - 1) + ':' + CellAddress(g.R2 - 1, g.C2 - 1) + '.' +
    LineEnding + LineEnding + 'Does its first row hold the column names?' + LineEnding +
    '(With No, a row of names is put in above it.)', mtConfirmation, [mbYes, mbNo, mbCancel], 0);
  if (answer <> mrYes) and (answer <> mrNo) then Exit;
  msg := MakeTableHere(answer = mrYes);
  if msg <> '' then MessageDlg(AppName_, msg + '.', mtInformation, [mbOK], 0);
end;

{ a formula with a [ in it: it may name a table }
procedure SeekBracket(cell: TCell; data: Pointer);
begin
  if (cell.Formula <> nil) and (Pos('[', cell.Raw) > 0) then PBoolean(data)^ := True;
end;

function TMainForm.TableHere(out s: TTableSettings): Integer;
begin
  s := Default(TTableSettings);
  Result := ActiveSheet.Layout.TableAt(FGrid.Row + 1, FGrid.Col + 1);
  if Result < 0 then exit;
  with ActiveSheet.Layout.Tables[Result] do
  begin
    s.Name := Name;
    s.Style := Style;
    s.Totals := Totals;
    s.RowStripes := RowStripes;
    s.ColumnStripes := ColumnStripes;
    s.FirstColumn := FirstColumn;
    s.LastColumn := LastColumn;
  end;
end;

{ before a change that rewrites formulas: this sheet whole, and the others that name a table }
procedure TMainForm.RememberTableChange(const what: string);
var
  i: Integer;
  has: Boolean;
begin
  if FUndo = nil then Exit;
  RememberAll(what);
  for i := 0 to FBook.Count - 1 do
  begin
    if FBook[i] = ActiveSheet then continue;
    has := False;
    FBook[i].EachCell(@SeekBracket, @has);
    if has then FUndo.Keep(what, FBook[i], TSheetSnap.TakeAll(FBook[i]), True);
  end;
end;

function TMainForm.ApplyTableSettings(const s: TTableSettings): string;
var
  t: Integer;
  now: TTableSettings;
  lay: TSheetLayout;
begin
  t := TableHere(now);
  if t < 0 then exit('The cursor is not in a table');
  lay := ActiveSheet.Layout;
  RememberTableChange('Table settings');
  Result := FBook.RenameTable(ActiveSheet, t, s.Name);
  if (Result = '') and (s.Totals <> now.Totals) then Result := SetTableTotals(ActiveSheet, t, s.Totals);
  if Result <> '' then
  begin
    DoUndo(False);         { all or nothing }
    exit;
  end;
  lay.Tables[t].Style := s.Style;
  lay.Tables[t].RowStripes := s.RowStripes;
  lay.Tables[t].ColumnStripes := s.ColumnStripes;
  lay.Tables[t].FirstColumn := s.FirstColumn;
  lay.Tables[t].LastColumn := s.LastColumn;
  Touch;
  FCalc.Recalc;
  Model.Changed;
  FGrid.Invalidate;
  UpdateBar;
  UpdateStatus;
end;

procedure TMainForm.ConvertTableHere;
var
  t: Integer;
  s: TTableSettings;
begin
  t := TableHere(s);
  if t < 0 then Exit;
  RememberTableChange('Convert to cells');
  FBook.ConvertTable(ActiveSheet, t);
  Touch;
  FCalc.Recalc;
  Model.Changed;
  FGrid.Invalidate;
  UpdateBar;
  UpdateStatus;
  FStatus.RightText := s.Name + ' is plain cells now';
end;

procedure TMainForm.DoTableSettings;
var
  t: Integer;
  s: TTableSettings;
  msg: string;
begin
  t := TableHere(s);
  if t < 0 then
  begin
    FStatus.RightText := 'Put the cursor in a table first';
    Exit;
  end;
  with ActiveSheet.Layout.Tables[t] do msg := CellAddress(R1 - 1, C1 - 1) + ':' + CellAddress(R2 - 1, C2 - 1);
  case TableDialog(Self, msg, s) of
    tcApply:
      begin
        msg := ApplyTableSettings(s);
        if msg <> '' then MessageDlg(AppName_, msg + '.', mtInformation, [mbOK], 0);
      end;
    tcConvert: ConvertTableHere;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoInsertChart;
var
  sel, vis: TRect;
  g: TRange;
  d: TChartDef;
  inRows, firstRow, firstCol: Boolean;
  i, lastR, lastC: Integer;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  sel := Trimmed(FGrid.Selection);
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
  else g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  if (sel.Left <> sel.Right) or (sel.Top <> sel.Bottom) then
  begin
    { whole rows or columns were selected: as far as there is something }
    Model.UsedExtent(lastR, lastC);
    g := NormRange(sel.Top + 1, sel.Left + 1, Max(sel.Top, Min(sel.Bottom, lastR)) + 1, Max(sel.Left, Min(sel.Right, lastC)) + 1);
  end;
  d := NewChart(ckColumn);
  GuessChartBlock(ActiveSheet, g, inRows, firstRow, firstCol);
  ChartFromBlock(ActiveSheet, g, inRows, firstRow, firstCol, d);
  if not ChartDialog(Self, FBook, ActiveSheet, d, True) then begin FGrid.SetFocus; Exit; end;
  d.Name := ActiveSheet.Layout.NewChartName;
  { beside the data when that can be seen, else under it }
  d.Row := g.R1;
  d.Col := g.C2 + 2;
  d.DX := 0;
  d.DY := 0;
  FUndo.RememberCharts('Insert chart', ActiveSheet);
  ActiveSheet.Layout.AddChart(d);
  i := ActiveSheet.Layout.ChartCount - 1;
  Model.Changed;
  vis := FGrid.ObjectRect(i);
  if (vis.Left > FGrid.Width - S_(200)) or (vis.Top > FGrid.Height - S_(120)) then
  begin
    d.Row := g.R2 + 2;
    d.Col := g.C1;
    ActiveSheet.Layout.SetChart(i, d);
    FGrid.ShowCell(Min(MaxRow - 1, d.Row + 8), d.Col - 1);
    Model.Changed;
  end;
  FGrid.SetFocus;
  FGrid.SelectedObject := i;
  Touch;
end;

procedure TMainForm.EditControl(index: Integer);
var
  list: TFormButtonArray;
  b: TFormButton;
begin
  list := ActiveSheet.Layout.ButtonList;
  b := list[index];
  if not ControlDialog(Self, b, False) then exit;
  RememberAll('Change control');
  list[index] := b;
  ActiveSheet.Layout.SetButtonList(list);
  Model.Changed;
  Touch;
  FGrid.SetFocus;
end;

procedure TMainForm.EditChart(Sender: TObject; Index: Integer);
var
  d: TChartDef;
begin
  if Model.ButtonOf(Index) >= 0 then
  begin
    EditControl(Model.ButtonOf(Index));
    FGrid.SelectedObject := Index;
    exit;
  end;
  if Index >= ActiveSheet.Layout.ChartCount then exit;       { a picture or a slicer has nothing to set }
  d := ActiveSheet.Layout.Chart(Index);
  if ChartDialog(Self, FBook, ActiveSheet, d, False) then
  begin
    FUndo.RememberCharts('Change chart', ActiveSheet);
    ActiveSheet.Layout.SetChart(Index, d);
    Model.Changed;
    Touch;
  end;
  FGrid.SetFocus;
  FGrid.SelectedObject := Index;
end;

procedure TMainForm.DeleteObject(index: Integer);
begin
  DeleteChart(nil, index);
end;

procedure TMainForm.DeleteChart(Sender: TObject; Index: Integer);
var
  slicers: TSlicerArray;
  all: TStringList;
  i: Integer;
  list: TFormButtonArray;
begin
  if Model.SlicerOf(Index) >= 0 then
  begin
    RememberAll('Delete slicer');
    slicers := ActiveSheet.Layout.SlicerList;
    { what it left out shows again, as there would be nothing to bring it back with }
    all := TStringList.Create;
    if SlicerItems(FBook, slicers[Model.SlicerOf(Index)], all) then
    begin
      FGrid.SelectedObject := -1;
      if SlicerFiltering(FBook, slicers[Model.SlicerOf(Index)]) then ChooseInSlicer(Model.SlicerOf(Index), all);
    end;
    all.Free;
    Delete(slicers, Model.SlicerOf(Index), 1);
    FGrid.SelectedObject := -1;
    ActiveSheet.Layout.SetSlicerList(slicers);
    Model.Changed;
    Touch;
    exit;
  end;
  if Model.ButtonOf(Index) >= 0 then
  begin
    RememberAll('Delete control');
    list := ActiveSheet.Layout.ButtonList;
    Delete(list, Model.ButtonOf(Index), 1);
    FGrid.SelectedObject := -1;
    ActiveSheet.Layout.SetButtonList(list);
    Model.Changed;
    Touch;
    exit;
  end;
  if Index < ActiveSheet.Layout.ChartCount then FUndo.RememberCharts('Delete chart', ActiveSheet)
  else FUndo.RememberCharts('Delete picture', ActiveSheet);
  FGrid.SelectedObject := -1;
  if Index < ActiveSheet.Layout.ChartCount then ActiveSheet.Layout.DeleteChart(Index)
  else
  begin
    i := PictureIndex(ActiveSheet.Layout, Index - ActiveSheet.Layout.ChartCount);
    if i >= 0 then Delete(ActiveSheet.Layout.Kept, i, 1);
  end;
  Model.Changed;
  Touch;
end;

procedure TMainForm.BeforeChartMove(Sender: TObject);
begin
  FUndo.RememberCharts('Move chart', ActiveSheet);
end;

{ the mark a copied chart leaves on the clipboard, so that a later copy elsewhere takes its place }
function TMainForm.ChartFormat: TClipboardFormat;
begin
  Result := RegisterClipboardFormat('application/x-mkcalc-chart');
end;

{ the chart for pasting here, and a picture of it for other programs }
procedure TMainForm.CopyOneChart(Index: Integer; Cut: Boolean);
var
  d: TChartDef;
  pic: TBGRABitmap;
  mark: TMemoryStream;
  w, h: Integer;
begin
  if Index >= ActiveSheet.Layout.ChartCount then
  begin
    CopyPicture(Index - ActiveSheet.Layout.ChartCount);
    if Cut then DeleteChart(Self, Index);
    Exit;
  end;
  FPicClip := Default(TKeptItem);
  d := ActiveSheet.Layout.Chart(Index);
  FChartClip := CopyChart(d);
  FChartData := TakeChartData(FBook, ActiveSheet, d);
  FChartBook := FBook;
  FHasChartClip := True;
  FClipSheet := nil;
  w := Round(ChartPx(d.W));
  h := Round(ChartPx(d.H));
  pic := TBGRABitmap.Create(w, h, BGRAWhite);
  mark := TMemoryStream.Create;
  try
    PaintChart(pic, Rect(0, 0, w, h), 1.0, FBook, ActiveSheet, d);
    Clipboard.Clear;
    Clipboard.Assign(pic.Bitmap);
    mark.WriteByte(1);
    mark.Position := 0;
    Clipboard.AddFormat(ChartFormat, mark);
  finally
    mark.Free;
    pic.Free;
  end;
  if Cut then DeleteChart(Self, Index);
end;

{ at the cell under the cursor; a little aside when the chart it was copied from is still there }
procedure TMainForm.PasteChart;
var
  d: TChartDef;
  i: Integer;
  other: TChartDef;
  sh: TSheet;
  dataName: string;
begin
  if FPicClip.Xml <> '' then
  begin
    PasteKeptPicture;
    Exit;
  end;
  d := CopyChart(FChartClip);
  d.Name := ActiveSheet.Layout.NewChartName;
  if (FGrid.SelectedObject >= 0) and (FGrid.SelectedObject < ActiveSheet.Layout.ChartCount) then
  begin
    other := ActiveSheet.Layout.Chart(FGrid.SelectedObject);
    d.Row := other.Row; d.Col := other.Col;
    d.DX := other.DX + 12; d.DY := other.DY + 12;
  end
  else
  begin
    d.Row := FGrid.Row + 1; d.Col := FGrid.Col + 1;
    d.DX := 0; d.DY := 0;
  end;
  { in another workbook the chart gets a copy of its figures, on a sheet of their own }
  if FBook <> FChartBook then
  begin
    dataName := 'Chart Data';
    i := 1;
    while FBook.Find(dataName) <> nil do
    begin
      Inc(i);
      dataName := 'Chart Data ' + IntToStr(i);
    end;
    sh := FBook.Add(dataName);
    if sh = nil then Exit;
    PutChartData(sh, d, FChartData);
    FUndo.AddedSheet('Paste chart data', sh);
    RebuildSheets(FCurrent);
    FCalc.Recalc;
    FStatus.RightText := 'The chart''s figures are on the sheet ' + dataName;
  end;
  FUndo.RememberCharts('Paste chart', ActiveSheet);
  ActiveSheet.Layout.AddChart(d);
  i := ActiveSheet.Layout.ChartCount - 1;
  Model.Changed;
  FGrid.SelectedObject := i;
  Touch;
end;

procedure TMainForm.CopyPicture(n: Integer);
var
  pic: TBGRABitmap;
  mark: TMemoryStream;
  row, col: Integer;
  dx, dy, w, h: Double;
begin
  FPicClip := ActiveSheet.Layout.Kept[PictureIndex(ActiveSheet.Layout, n)];
  FChartClip := Default(TChartDef);
  FHasChartClip := True;
  FClipSheet := nil;
  PicturePlace(ActiveSheet.Layout, FPicClip, row, col, dx, dy, w, h);
  pic := TBGRABitmap.Create(Max(1, Round(ChartPx(w))), Max(1, Round(ChartPx(h))), BGRAWhite);
  mark := TMemoryStream.Create;
  try
    PaintPicture(pic, Rect(0, 0, pic.Width, pic.Height), PictureData(FPicClip));
    Clipboard.Clear;
    Clipboard.Assign(pic.Bitmap);
    mark.WriteByte(1);
    mark.Position := 0;
    Clipboard.AddFormat(ChartFormat, mark);
  finally
    mark.Free;
    pic.Free;
  end;
end;

{ the copied picture at the cell under the cursor }
procedure TMainForm.PasteKeptPicture;
var
  k: TKeptItem;
  row, col: Integer;
  dx, dy, w, h: Double;
begin
  k := FPicClip;
  PicturePlace(ActiveSheet.Layout, k, row, col, dx, dy, w, h);
  SetPicturePlace(k, FGrid.Row + 1, FGrid.Col + 1, 0, 0, w, h);
  AddPicture(k, 'Paste picture');
end;

procedure TMainForm.AddPicture(const k: TKeptItem; const what: string);
var
  n: Integer;
begin
  FUndo.RememberCharts(what, ActiveSheet);
  n := Length(ActiveSheet.Layout.Kept);
  SetLength(ActiveSheet.Layout.Kept, n + 1);
  ActiveSheet.Layout.Kept[n] := k;
  Model.Changed;
  FGrid.SelectedObject := ActiveSheet.Layout.ChartCount + PictureCount(ActiveSheet.Layout) - 1;
  Touch;
end;

{ Insert > Picture: a PNG or JPEG file, at the cell under the cursor }
function TMainForm.InsertPictureFile(const fn: string): string;
var
  s: TFileStream;
  data: RawByteString;
  bmp: TBGRABitmap;
  ext: string;
  w, h, most: Double;
begin
  Result := '';
  ext := LowerCase(Copy(ExtractFileExt(fn), 2, MaxInt));
  if (ext <> 'png') and (ext <> 'jpg') and (ext <> 'jpeg') then exit('Choose a PNG or JPEG picture.');
  try
    s := TFileStream.Create(fn, fmOpenRead or fmShareDenyNone);
    try
      if s.Size > 20 * 1024 * 1024 then exit('That picture is too large (over 20 MB).');
      SetLength(data, s.Size);
      if s.Size > 0 then s.ReadBuffer(data[1], s.Size);
    finally
      s.Free;
    end;
    bmp := TBGRABitmap.Create(fn);
    try
      w := bmp.Width * 72 / 96;
      h := bmp.Height * 72 / 96;
    finally
      bmp.Free;
    end;
  except
    on e: Exception do exit('The picture cannot be read: ' + e.Message);
  end;
  { a large one comes in no wider than the eye can take in; the file keeps all of it }
  most := 480;
  if (w > most) or (h > most) then
  begin
    if w > h then begin h := h * most / w; w := most; end
    else begin w := w * most / h; h := most; end;
  end;
  AddPicture(NewPicture(data, ext, PictureCount(ActiveSheet.Layout) + 1, FGrid.Row + 1, FGrid.Col + 1, w, h), 'Insert picture');
end;

procedure TMainForm.DoInsertPicture;
var
  d: TOpenDialog;
  msg: string;
begin
  d := TOpenDialog.Create(Self);
  try
    d.Title := 'Insert Picture';
    d.Filter := 'Pictures (PNG, JPEG)|*.png;*.jpg;*.jpeg;*.PNG;*.JPG;*.JPEG|All files|*';
    d.Options := d.Options + [ofFileMustExist];
    if not d.Execute then exit;
    msg := InsertPictureFile(d.FileName);
    if msg <> '' then MessageForm(Self, 'Insert Picture', msg, ['OK'])
    else if (FFile <> '') and (LowerCase(ExtractFileExt(FFile)) <> '.xlsx') and (LowerCase(ExtractFileExt(FFile)) <> '.xlsm') then
      FStatus.RightText := 'Pictures are kept in .xlsx files';
  finally
    d.Free;
    FGrid.SetFocus;
  end;
end;

{ Insert > Note: the note of the cell under the cursor }
procedure TMainForm.DoNote;
var
  noteText: string;
  before: TSheetSnap;
begin
  noteText := ActiveSheet.Layout.NoteAt(FGrid.Row + 1, FGrid.Col + 1);
  if NoteDialog(Self, ColName(FGrid.Col + 1) + IntToStr(FGrid.Row + 1), noteText) then
  begin
    before := FUndo.LayoutSnap(ActiveSheet);
    ActiveSheet.Layout.SetNote(FGrid.Row + 1, FGrid.Col + 1, noteText);
    FUndo.Keep('Note', ActiveSheet, before);
    Model.Changed;
    Touch;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoCondFormat;
var
  sel: TRect;
  before: TSheetSnap;
begin
  sel := FGrid.Selection;
  before := FUndo.LayoutSnap(ActiveSheet);
  if not CondListDialog(Self, ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1)) then before.Free
  else
  begin
    FUndo.Keep('Conditional formatting', ActiveSheet, before);
    Model.Changed;
    Touch;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoNames;
var
  sel: TRect;
  namesChanged: Boolean;
  jump: TRange;
  before: TSheetSnap;
begin
  sel := FGrid.Selection;
  before := FUndo.LayoutSnap(ActiveSheet);
  if NamesDialog(Self, FBook, ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), namesChanged, jump) and (jump.R1 > 0) then
  begin
    FGrid.SelectCell(jump.R1 - 1, jump.C1 - 1);
    FGrid.SelectCell(jump.R2 - 1, jump.C2 - 1, True);
  end;
  if not namesChanged then before.Free
  else
  begin
    FUndo.Keep('Range names', ActiveSheet, before);
    Inc(ActiveSheet.NamesVersion);
    FCalc.Recalc;
    Model.Changed;
    Touch;
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoSort(cmd: TCmd);
var
  sel: TRect;
  g: TRange;
  keys: array[0..2] of TSortKeySpec;
  n: Integer;
  header: Boolean;
  names: TStringList;
  msg: string;
begin
  sel := Trimmed(FGrid.Selection);
  if (sel.Left = sel.Right) and (sel.Top = sel.Bottom) then g := CurrentRegion(ActiveSheet, FGrid.Row + 1, FGrid.Col + 1)
  else g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  if g.R2 <= g.R1 then begin FStatus.RightText := 'There is nothing to sort here'; Exit; end;
  header := GuessHeader(ActiveSheet, g);
  FSortRange := g;
  n := 0;
  if cmd = cmSort then
  begin
    names := TStringList.Create;
    try
      SortLabels(header, names);
      if not SortDialog(Self, g.C1, names, @SortLabels, header, keys, n) then Exit;
    finally
      names.Free;
    end;
  end
  else
  begin
    if (FGrid.Col + 1 < g.C1) or (FGrid.Col + 1 > g.C2) then begin FStatus.RightText := 'The cell is not in the data'; Exit; end;
    keys[0].Col := FGrid.Col + 1;
    keys[0].Descending := cmd = cmSortDesc;
    n := 1;
  end;
  Remember('Sort', g.R1 - 1, g.C1 - 1, g.R2 - 1, g.C2 - 1);
  msg := SortBlock(ActiveSheet, g, Slice(keys, n), header);
  if msg <> '' then begin FStatus.RightText := msg; Exit; end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
end;

function AnyFilteredOut(sh: TSheet; r1, r2: Integer): Boolean;
var
  r: Integer;
begin
  for r := r1 to r2 do
    if FilteredOut(sh, r) then exit(True);
  Result := False;
end;

{ Fill Down through a filtered list: the top row goes into the rows still shown }
function TMainForm.FillShown(const g: TRange): string;
var
  r, c: Integer;
begin
  Result := '';
  for r := g.R1 + 1 to g.R2 do
    if not FilteredOut(ActiveSheet, r) then
      for c := g.C1 to g.C2 do
      begin
        Result := CopyBetween(ActiveSheet, NormRange(g.R1, c, g.R1, c), ActiveSheet, r, c, False, False);
        if Result <> '' then exit;
        ActiveSheet.Layout.SetStyleIndex(r, c, ActiveSheet.Layout.StyleIndex(g.R1, c));
      end;
end;

procedure TMainForm.DoFill(cmd: TCmd);
var
  sel: TRect;
  g: TRange;
  msg: string;
begin
  sel := Trimmed(FGrid.Selection);
  g := NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1);
  RememberSel('Fill');
  case cmd of
    cmFillDown:
      if AnyFilteredOut(ActiveSheet, g.R1, g.R2) then msg := FillShown(g)
      else msg := FillDown(ActiveSheet, g);
    cmFillRight: msg := FillRight(ActiveSheet, g);
  else
    msg := FillSeries(ActiveSheet, g, g.R2 = g.R1);
  end;
  if msg <> '' then begin FStatus.RightText := msg; Exit; end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  QueueEvent(meChange, FGrid.Selection);
end;

procedure TMainForm.GridClear(Sender: TObject);
begin
  ClearSelection;
end;

procedure TMainForm.ApplyStyle(Cmd: TCmd);
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st: TCellStyle;
  want: Boolean;
  first: TCellStyle;
begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then
  begin
    MessageDlg('Format', 'That is too many cells to format in one go.', mtInformation, [mbOK], 0);
    Exit;
  end;
  RememberSel('Format');
  first := ActiveSheet.Layout.StyleOf(FGrid.Row + 1, FGrid.Col + 1);
  case Cmd of
    cmBold: want := not first.Bold;
    cmItalic: want := not first.Italic;
    cmUnderline: want := not first.Underline;
  else
    want := True;
  end;
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        case Cmd of
          cmBold: st.Bold := want;
          cmItalic: st.Italic := want;
          cmUnderline: st.Underline := want;
          cmAlignLeft: st.HAlign := haLeft;
          cmAlignCenter: st.HAlign := haCenter;
          cmAlignRight: st.HAlign := haRight;
        end;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  Model.Changed;
  Touch;
  UpdateBar;
end;

procedure TMainForm.ApplyNumberFormat(const code: string);
var
  sel: TRect;
  areas: TAreaList;
  r, c: Integer;
  st: TCellStyle;
begin
  areas := SelAreas(1000);
  if AreasTooBig(areas, 200000) then
  begin
    MessageDlg('Format', 'That is too many cells to format in one go.', mtInformation, [mbOK], 0);
    Exit;
  end;
  RememberSel('Number format');
  for sel in areas do
    for r := sel.Top to sel.Bottom do
      if not FilteredOut(ActiveSheet, r + 1) then
      for c := sel.Left to sel.Right do
      begin
        st := ActiveSheet.Layout.StyleOf(r + 1, c + 1);
        st.NumFmt := code;
        ActiveSheet.Layout.SetStyle(r + 1, c + 1, st);
      end;
  Model.Changed;
  Touch;
end;

type
  TNameSought = record Name: string; Found: Boolean; end;
  PNameSought = ^TNameSought;

procedure SeekName(cell: TCell; data: Pointer);
begin
  if (cell.Formula <> nil) and (Pos(PNameSought(data)^.Name, UpperCase(cell.Raw)) > 0) then PNameSought(data)^.Found := True;
end;

{ the other sheets whose formulas name sh: moving its cells rewrites them, so they are part of the same step }
procedure TMainForm.RememberReferring(const what: string; sh: TSheet);
var
  i: Integer;
  f: TNameSought;
begin
  if FUndo = nil then Exit;
  f.Name := UpperCase(StringReplace(FBook.Names[FBook.IndexOf(sh)], '''', '''''', [rfReplaceAll]));
  for i := 0 to FBook.Count - 1 do
  begin
    if FBook[i] = sh then continue;
    f.Found := False;
    FBook[i].EachCell(@SeekName, @f);
    if f.Found then FUndo.Keep(what, FBook[i], TSheetSnap.TakeAll(FBook[i]), True);
  end;
end;

procedure TMainForm.InsertDelete(Cmd: TCmd);
var
  sel: TRect;
  msg: string;
  at: array of Integer;
  i, j, v, n: Integer;
  rows: Boolean;
begin
  sel := FGrid.Selection;
  RememberAll('Insert or delete');
  RememberReferring('Insert or delete', ActiveSheet);
  if (FGrid.AreaCount > 1) and (Cmd in [cmInsertRow, cmInsertCol, cmDeleteRow, cmDeleteCol]) then
  begin
    { the rows (columns) of all the areas, from the far end back so the ones still to do stay where they are }
    rows := Cmd in [cmInsertRow, cmDeleteRow];
    at := nil;
    n := 0;
    for i := 0 to FGrid.AreaCount - 1 do
    begin
      sel := Trimmed(FGrid.AreaAt(i));
      if rows then v := sel.Top else v := sel.Left;
      if rows then j := sel.Bottom else j := sel.Right;
      for v := v to j do
      begin
        if n >= Length(at) then SetLength(at, n * 2 + 16);
        at[n] := v;
        Inc(n);
      end;
      if n > 100000 then begin n := 0; Break; end;
    end;
    for i := 1 to n - 1 do
    begin
      v := at[i];
      j := i - 1;
      while (j >= 0) and (at[j] < v) do begin at[j + 1] := at[j]; Dec(j); end;
      at[j + 1] := v;
    end;
    msg := '';
    for i := 0 to n - 1 do
    begin
      if (i > 0) and (at[i] = at[i - 1]) then Continue;
      case Cmd of
        cmInsertRow: msg := InsertRows(ActiveSheet, at[i] + 1, 1);
        cmInsertCol: msg := InsertCols(ActiveSheet, at[i] + 1, 1);
        cmDeleteRow: msg := DeleteRows(ActiveSheet, at[i] + 1, at[i] + 1);
      else
        msg := DeleteCols(ActiveSheet, at[i] + 1, at[i] + 1);
      end;
      if msg <> '' then Break;
    end;
    FGrid.SelectCell(FGrid.Row, FGrid.Col);
  end
  else if (FGrid.AreaCount > 1) and not OneAreaOnly('Inserting or deleting cells') then
  begin
    DoUndo(False);
    Exit;
  end
  else
  case Cmd of
    cmInsertRow: msg := InsertRows(ActiveSheet, sel.Top + 1, sel.Bottom - sel.Top + 1);
    cmInsertCol: msg := InsertCols(ActiveSheet, sel.Left + 1, sel.Right - sel.Left + 1);
    cmDeleteRow: msg := DeleteRows(ActiveSheet, sel.Top + 1, sel.Bottom + 1);
    cmDeleteCol: msg := DeleteCols(ActiveSheet, sel.Left + 1, sel.Right + 1);
    cmInsertDown, cmInsertRight:
      msg := InsertCells(ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), Cmd = cmInsertDown);
    cmDeleteUp, cmDeleteLeft:
      msg := DeleteCells(ActiveSheet, NormRange(sel.Top + 1, sel.Left + 1, sel.Bottom + 1, sel.Right + 1), Cmd = cmDeleteUp);
  end;
  if msg <> '' then begin MessageDlg('mkcalc', msg, mtInformation, [mbOK], 0); DoUndo(False); Exit; end;
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
end;

{ ---------------------------------------------------------------- files }

function TMainForm.Confirm: Boolean;
var
  answer: TModalResult;
  what: string;
begin
  Result := True;
  if not FModified then Exit;
  answer := FCloseAnswer;
  if answer = mrNone then
  begin
    what := 'Save changes first?';
    if FDocs.Count > 1 then what := 'Save changes to ' + DocCaption(FDoc) + ' first?';
    answer := MessageDlg(AppName_, what, mtConfirmation, [mbYes, mbNo, mbCancel], 0);
  end;
  case answer of
    mrYes: Result := SaveDoc(False);
    mrNo: Result := True;
  else
    Result := False;
  end;
end;

function TMainForm.SaveDoc(asNew: Boolean): Boolean;
var
  d: TSaveDialog;
  fn, ext: string;
  txt: TStringList;
begin
  Result := False;
  if not EventBeforeSave(asNew or (FFile = '')) then
  begin
    FStatus.RightText := 'Not saved: a macro of the workbook cancelled it';
    Exit;
  end;
  fn := FFile;
  if asNew or (fn = '') or (LowerCase(ExtractFileExt(fn)) = '.wk1') then
  begin
    d := TSaveDialog.Create(Self);
    try
      d.Filter := 'OpenDocument spreadsheet (*.ods)|*.ods|Excel workbook (*.xlsx)|*.xlsx|Excel workbook with macros (*.xlsm)|*.xlsm|Comma separated text (*.csv)|*.csv|Tab separated text (*.tsv)|*.tsv';
      d.DefaultExt := 'ods';
      if FBook.Macros <> '' then begin d.FilterIndex := 3; d.DefaultExt := 'xlsm'; end;
      d.Options := d.Options + [ofOverwritePrompt];
      if fn <> '' then d.FileName := ChangeFileExt(ExtractFileName(fn), '');
      d.InitialDir := GetSetting('dir', GetUserDir);
      if not d.Execute then Exit;
      fn := d.FileName;
    finally
      d.Free;
    end;
  end;
  Result := WriteFile(fn);
end;

{ is anything held from an Excel file that only an .xlsx file takes? }
function HoldsForExcel(book: TWorkbook): Boolean;
var
  i, k: Integer;
begin
  Result := Length(book.KeptNames) > 0;
  for i := 0 to book.Count - 1 do
    Result := Result or (Length(book[i].Layout.Kept) > 0) or (Length(book[i].Layout.ButtonList) > 0) or
      (Length(book[i].Layout.SlicerList) > 0);
  for i := 0 to book.Count - 1 do
    for k := 0 to High(book[i].Layout.Pivots) do Result := Result or PivotUsesCalcs(book[i].Layout.Pivots[k]);
end;

function HasTables(book: TWorkbook): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to book.Count - 1 do Result := Result or (Length(book[i].Layout.Tables) > 0);
end;

function HasPivots(book: TWorkbook): Boolean;
var
  i: Integer;
begin
  Result := False;
  for i := 0 to book.Count - 1 do Result := Result or (Length(book[i].Layout.Pivots) > 0);
end;

function FileBytes(const fn: string): string;
var
  f: TFileStream;
begin
  f := TFileStream.Create(fn, fmOpenRead or fmShareDenyNone);
  try
    Result := '';
    SetLength(Result, f.Size);
    if f.Size > 0 then f.ReadBuffer(Result[1], f.Size);
  finally
    f.Free;
  end;
end;

{ written beside the file and moved over it }
procedure WriteBytes(const fn, data: string);
var
  path, temp: string;
  f: TFileStream;
begin
  path := SaveTarget(fn);
  temp := TempBeside(path);
  try
    f := TFileStream.Create(temp, fmCreate);
    try
      if data <> '' then f.WriteBuffer(data[1], Length(data));
    finally
      f.Free;
    end;
    PutInPlace(temp, path);
  except
    DeleteFile(temp);
    raise;
  end;
end;

type
  TFound = record
    Formulas, Cells: Integer;
  end;
  PFound = ^TFound;

procedure CountCell(cell: TCell; data: Pointer);
begin
  if cell.Raw = '' then exit;
  Inc(PFound(data)^.Cells);
  { TRUE and FALSE are held as formulas, and are written as they are }
  if (cell.Formula <> nil) and not SameText(cell.Raw, '=TRUE()') and not SameText(cell.Raw, '=FALSE()') then
    Inc(PFound(data)^.Formulas);
end;

function TMainForm.TextFileDrops: string;
var
  i, others: Integer;
  found, here: TFound;
begin
  others := 0;
  here := Default(TFound);
  for i := 0 to FBook.Count - 1 do
  begin
    found := Default(TFound);
    FBook[i].EachCell(@CountCell, @found);
    if FBook[i] = ActiveSheet then here := found
    else if found.Cells > 0 then Inc(others);
  end;
  Result := '';
  if here.Formulas > 0 then Result := 'Formulas are saved as their results.';
  if others > 0 then
  begin
    if Result <> '' then Result := Result + LineEnding;
    Result := Result + 'Only the sheet "' + FBook.Names[FCurrent] + '" is saved, not the others.';
  end;
end;

function TMainForm.WriteFile(const fn0: string): Boolean;
var
  k: Integer;
  fn, ext: string;
  style: TCsvStyle;
  drops, agreed: string;
begin
  Result := False;
  fn := fn0;
  ext := LowerCase(ExtractFileExt(fn));
  if (FBook.Macros <> '') and (ext <> '.xlsm') and (not FQueryNoAsk) and
     (MessageDlg('Save', 'This workbook has macros. Only a .xlsm file keeps them; saved as this kind of file they are lost.' +
       LineEnding + LineEnding + 'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes) then Exit;
  if (ext <> '.ods') and (ext <> '.xlsx') and (ext <> '.xlsm') and HasPivots(FBook) and (not FQueryNoAsk) and
     (MessageDlg('Save', 'Only .ods and .xlsx files keep pivot tables. In this kind of file their cells are saved, but they can no ' +
       'longer be refreshed.' + LineEnding + LineEnding + 'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes) then Exit;
  if (ext <> '.xlsx') and (ext <> '.xlsm') and HoldsForExcel(FBook) and (not FQueryNoAsk) and
     (MessageDlg('Save', 'The Excel file this came from holds things mkcalc can only write back to .xlsx (links, pictures, form controls, slicers, calculated pivot fields or names that are not cells); ' +
       'saved as this kind of file they are lost.' + LineEnding + LineEnding + 'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes) then Exit;
  if (ext <> '.xlsx') and (ext <> '.xlsm') and HasTables(FBook) and (not FQueryNoAsk) and
     (MessageDlg('Save', 'This workbook has Excel tables, which only .xlsx keeps. Saved as this kind of file, formulas are written ' +
       'with the cells they mean and the tables are gone.' + LineEnding + LineEnding + 'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes) then Exit;
  if (ext <> '.xlsx') and (ext <> '.xlsm') and (FBook.FilePassword <> '') and (not FQueryNoAsk) and
     (MessageDlg('Save', 'Only .xlsx and .xlsm files are protected by the password. This kind of file can be read by anyone.' +
       LineEnding + LineEnding + 'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes) then Exit;
  if ((ext = '.csv') or (ext = '.tsv')) and not FQueryNoAsk then
  begin
    drops := TextFileDrops;
    agreed := ExpandFileName(fn) + LineEnding + drops;
    k := High(FDropsAgreed);
    while (k >= 0) and (FDropsAgreed[k] <> agreed) do Dec(k);
    { said once for a file, and again if there is more to lose }
    if (drops <> '') and (k < 0) then
    begin
      if MessageDlg('Save', 'A text file holds values only.' + LineEnding + LineEnding + drops + LineEnding + LineEnding +
         'Save anyway?', mtWarning, [mbYes, mbNo], 0) <> mrYes then Exit;
      SetLength(FDropsAgreed, Length(FDropsAgreed) + 1);
      FDropsAgreed[High(FDropsAgreed)] := agreed;
    end;
  end;
  try
    FCalc.Recalc;
    for k := 0 to FBook.Count - 1 do FBook[k].Layout.ActiveTab := k = FCurrent;
    if (ext = '.xlsx') or (ext = '.xlsm') then SaveXlsx(FBook, fn)
    else if (ext = '.csv') or (ext = '.tsv') then
    begin
      { as the file it came from was written; a recovered one says so itself }
      if not TextStyleFor(fn, style) and not ((FFile <> '') and TextStyleFor(FFile, style)) then
        if (fn = FFile) and FileExists(fn) then
          style := CsvStyleOf(FileBytes(fn), UsualImport(fn).Options, ceAuto);
      if ext = '.tsv' then style.Delimiter := #9
      else if style.Delimiter = #9 then style.Delimiter := ',';
      WriteBytes(fn, SheetToText(ActiveSheet, style));
      KeepTextStyle(fn, style);
    end
    else
    begin
      if ext = '' then fn := fn + '.ods';
      SaveOds(FBook, fn);
    end;
  except
    on E: Exception do begin MessageDlg('Save', E.Message, mtError, [mbOK], 0); Exit; end;
  end;
  FFile := fn;
  PutSetting('dir', ExtractFilePath(fn));
  RecentAdd(fn);
  FModified := False;
  if FRecovery <> nil then
  begin
    DropRecovery(TDocState(FDocs[FDoc]));
    TDocState(FDocs[FDoc]).RecoveryNo := 0;
  end;
  DropSources(fn);
  RefreshLinks;                       { others may read it under its new name }
  UpdateTitle;
  Result := True;
end;

{ what an Excel file holds that was not read, in words; '' nothing }
function LeftOutText(left: TStrings): string;
var
  i: Integer;
  n, what: string;
begin
  Result := '';
  for i := 0 to left.Count - 1 do
  begin
    what := left.Names[i];
    n := left.ValueFromIndex[i];
    Result := Result + LineEnding + '   ' + what;
    if n <> '1' then Result := Result + ' (' + n + ')';
  end;
end;

procedure TMainForm.SayLeftOut(data: PtrInt);
begin
  if FLeftOut = '' then Exit;
  MessageDlg('Open', 'This Excel workbook holds things mkcalc does not keep or cannot use:' + LineEnding + FLeftOut + LineEnding + LineEnding +
    'Saving over the file would remove them or change them. To keep the original, use Save As with a new name.', mtWarning, [mbOK], 0);
end;

{ reads an Excel file, asking for its password when it has one; EAbort when it is not given }
procedure TMainForm.LoadProtected(book: TWorkbook; const fn: string; skipped: TStrings);
var
  password, ask: string;
begin
  if not IsEncryptedFile(fn) then
  begin
    LoadXlsx(book, fn, skipped);
    exit;
  end;
  ask := ExtractFileName(fn) + ' is protected. Its password:';
  repeat
    password := FPasswordAnswer;
    if (password = '') and not AskPassword(Self, 'Open', ask, False, password) then Abort;
    try
      LoadXlsx(book, fn, skipped, password);
      exit;
    except
      on EWrongPassword do
      begin
        if FPasswordAnswer <> '' then raise;
        ask := 'That is not the password of ' + ExtractFileName(fn) + '. Try again:';
      end;
    end;
  until False;
end;

procedure TMainForm.DoPassword;
var
  password, ask: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  password := FPasswordAnswer;
  if FBook.FilePassword = '' then ask := 'A password to open the file with. It cannot be recovered if it is forgotten.'
  else ask := 'This workbook is protected. A new password, or nothing to take the protection off:';
  if (password = #0) then password := ''
  else if (password = '') and not AskPassword(Self, 'Password', ask, True, password) then Exit;
  if password = FBook.FilePassword then Exit;
  FBook.FilePassword := password;
  FModified := True;
  Inc(FEdits);
  UpdateTitle;
  if password = '' then FStatus.RightText := 'No password; save to take it off the file'
  else if (LowerCase(ExtractFileExt(FFile)) <> '.xlsx') and (LowerCase(ExtractFileExt(FFile)) <> '.xlsm') then
    FStatus.RightText := 'Save as .xlsx to protect the file with it'
  else FStatus.RightText := 'Save to protect the file with it';
end;

{ the workbook a file holds; note: what of an Excel file was not read }
function TMainForm.ReadBook(const fn: string; out note: string; import: PTextImport): TWorkbook;
var
  ext: string;
  skipped: TStringList;
  how: TTextImport;
  calc: TCalc;
begin
  note := '';
  ext := LowerCase(ExtractFileExt(fn));
  Result := TWorkbook.Create;
  Result.Add('Sheet1');
  try
    if (ext = '.xlsx') or (ext = '.xlsm') then
    begin
      skipped := TStringList.Create;
      try
        LoadProtected(Result, fn, skipped);
        note := LeftOutText(skipped);
      finally
        skipped.Free;
      end;
    end
    else if ext = '.ods' then LoadOds(Result, fn)
    else
    begin
      if import <> nil then how := import^ else how := UsualImport(fn);
      calc := TCalc.CreateBook(Result);
      try
        LoadCsvText(Result[0], DecodeText(FileBytes(fn), how.Encoding), how.Options);
      finally
        calc.Free;
      end;
    end;
  except
    Result.Free;
    raise;
  end;
end;

{ more lines than a sheet has rows: the rest would be lost by saving over the file }
function TooLong(const bytes: string): Boolean;
var
  i, n: Integer;
begin
  n := 0;
  for i := 1 to Length(bytes) do
    if bytes[i] = #10 then Inc(n);
  Result := n > HardMaxRow;
end;

function TMainForm.TextStyleFor(const fn: string; out style: TCsvStyle): Boolean;
var
  i: Integer;
begin
  for i := 0 to High(FStyleNames) do
    if FStyleNames[i] = ExpandFileName(fn) then
    begin
      style := FStyles[i];
      exit(True);
    end;
  style := DefaultCsvStyle;
  Result := False;
end;

procedure TMainForm.KeepTextStyle(const fn: string; const style: TCsvStyle);
var
  i: Integer;
begin
  i := 0;
  while (i <= High(FStyleNames)) and (FStyleNames[i] <> ExpandFileName(fn)) do Inc(i);
  if i > High(FStyleNames) then
  begin
    SetLength(FStyleNames, i + 1);
    SetLength(FStyles, i + 1);
    FStyleNames[i] := ExpandFileName(fn);
  end;
  FStyles[i] := style;
end;

procedure TMainForm.OpenUser(const fn: string; asked: Boolean);
var
  book: TWorkbook;
  note: string;
  i: Integer;
  have, ext, keep: string;
  how: TTextImport;
  chosen: PTextImport;
  ask, textFile: Boolean;
  bytes: string;
  style: TCsvStyle;
begin
  { a file that is open is gone to }
  if not FSingle then
    for i := 0 to FDocs.Count - 1 do
    begin
      if i = FDoc then have := FFile else have := TDocState(FDocs[i]).FileName;
      if (have <> '') and (ExpandFileName(have) = ExpandFileName(fn)) then
      begin
        SelectDocument(i);
        Exit;
      end;
    end;
  if FGrid.Editing then FGrid.CommitEdit;
  ext := LowerCase(ExtractFileExt(fn));
  keep := fn;
  chosen := nil;
  if (ext <> '.xlsx') and (ext <> '.xlsm') and (ext <> '.ods') then
  begin
    { only a .csv or .tsv is saved back as what it was: any other text file is left as it is }
    if (ext <> '.csv') and (ext <> '.tsv') then keep := '';
    ask := GetSetting('csvask', '1') = '1';
    if (asked or ask) and not FQueryNoAsk and FileExists(fn) then
    try
      how := UsualImport(fn);
      if not ImportDialog(Self, fn, FileBytes(fn), how, ask) then Exit;
      PutSetting('csvask', IntToStr(Ord(ask)));
      chosen := @how;
    except
      on E: Exception do begin MessageDlg('Open', E.Message, mtError, [mbOK], 0); Exit; end;
    end;
  end;
  textFile := ((ext = '.csv') or (ext = '.tsv')) and FileExists(fn);
  if textFile then
  try
    if chosen = nil then how := UsualImport(fn);
    bytes := FileBytes(fn);
    style := CsvStyleOf(bytes, how.Options, how.Encoding);
    { with lines or columns left out it is no longer the file: saving must not write over it }
    if (how.Options.FirstLine > 1) or TooLong(bytes) then keep := '';
    for i := 0 to High(how.Options.Columns) do
      if how.Options.Columns[i] = ccSkip then keep := '';
    bytes := '';
    chosen := @how;
  except
    on E: Exception do begin MessageDlg('Open', E.Message, mtError, [mbOK], 0); Exit; end;
  end;
  try
    book := ReadBook(fn, note, chosen);
    if not FSingle and not Untouched then
    begin
      FBook.Activate;                 { what is half typed is put where it was typed }
      AddDocumentSlot;
    end;
    book.Activate;
    SetDocument(book, keep);
    if textFile and (keep <> '') then KeepTextStyle(keep, style);
    if (ext <> '.xlsx') and (ext <> '.xlsm') and (ext <> '.ods') then WidenImported;
    QueueEvent(meOpen, Rect(0, 0, 0, 0));
    DropSources(fn);
    RefreshLinks;
    UpdateTitle;
    PutSetting('dir', ExtractFilePath(fn));
    RecentAdd(fn);
    FLeftOut := note;
    { said once the window shows the file; also when it was named on the command line }
    if (note <> '') and not FQueryNoAsk then Application.QueueAsyncCall(@SayLeftOut, 0);
  except
    on E: Exception do
    begin
      if FBook <> nil then
      begin
        FBook.Activate;
        FGrid.Model := Model;
      end;
      if not (E is EAbort) then MessageDlg('Open', E.Message, mtError, [mbOK], 0);
    end;
  end;
end;

{ a text file holds no widths: columns too narrow for their numbers and dates (#####) are widened, going by the first
  lines.  Nothing of the file is changed by that }
procedure TMainForm.WidenImported;
var
  r, c, lr, lc: Integer;
begin
  Model.UsedExtent(lr, lc);
  for r := 0 to Min(lr, 199) do
    for c := 0 to Min(lc, 99) do FGrid.WidenForFigure(r, c);
  FModified := False;
  UpdateTitle;
end;

procedure TMainForm.DoImportText;
var
  d: TOpenDialog;
begin
  if FSingle and not (EventBeforeClose and Confirm) then Exit;
  d := TOpenDialog.Create(Self);
  try
    d.Title := 'Import Text File';
    d.Filter := 'Text files (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|All files|*';
    d.InitialDir := GetSetting('dir', GetUserDir);
    if d.Execute then OpenUser(d.FileName, True);
  finally
    d.Free;
  end;
end;

{ a text file named on the command line, once the window is up: it may ask how to read it }
procedure TMainForm.OpenArgument(data: PtrInt);
begin
  OpenUser(ParamStr(1));
end;

procedure TMainForm.DoOpen;
var
  d: TOpenDialog;
begin
  if FSingle and not (EventBeforeClose and Confirm) then Exit;
  d := TOpenDialog.Create(Self);
  try
    d.Filter := 'Spreadsheets (*.ods;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)|*.ods;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt|All files|*';
    d.InitialDir := GetSetting('dir', GetUserDir);
    if d.Execute then OpenUser(d.FileName);
  finally
    d.Free;
  end;
end;

procedure TMainForm.CloseQuery(Sender: TObject; var CanClose: Boolean);
var
  i: Integer;
begin
  CanClose := EventBeforeClose and Confirm;
  { then each of the others that has changes, shown while it is asked about }
  i := 0;
  while CanClose and (i < FDocs.Count) do
  begin
    if (i <> FDoc) and (TDocState(FDocs[i]).Modified or (TDocState(FDocs[i]).Events = 1)) then
    begin
      SelectDocument(i);
      CanClose := EventBeforeClose and Confirm;
    end;
    Inc(i);
  end;
end;

{ ---------------------------------------------------------------- commands }

procedure TMainForm.Run(Cmd: TCmd);
var
  s: string;
  i: Integer;
  sh: TSheet;
begin
  { formats and the shape of a protected sheet stay as they are }
  if (Cmd in [cmBold, cmItalic, cmUnderline, cmStrike, cmFormatCells, cmMerge, cmUnmerge, cmPainter, cmInsertRow, cmInsertCol,
    cmDeleteRow, cmDeleteCol, cmSort, cmSortAsc, cmSortDesc, cmHideRows, cmHideCols, cmUnhide, cmColWidth, cmRowHeight,
    cmFitCols, cmFitRows, cmCondFormat, cmClearFormats, cmInsertCopied, cmSubtotals, cmLink, cmRemoveLink, cmValidation, cmNote, cmTable, cmChart, cmPivot, cmGroup, cmUngroup, cmTextColumns,
    cmRemoveDups]) and (Model <> nil) and ActiveSheet.Layout.IsProtected then
  begin
    Refuse(nil);
    Exit;
  end;
  try
  case Cmd of
    cmTabColor: ShowPalette(cmTabColor, nil);
    cmProtect:
      begin
        s := '';
        if ActiveSheet.Layout.IsProtected then FStatus.RightText := 'The sheet is protected already'
        else if InputQuery('Protect Sheet', 'Password to unprotect it (may be left empty):', True, s) then SetProtection(True, s);
      end;
    cmUnprotect:
      begin
        s := '';
        if not ActiveSheet.Layout.IsProtected then FStatus.RightText := 'The sheet is not protected'
        else if (not HasPassword(ActiveSheet.Layout.Protection)) or InputQuery('Unprotect Sheet', 'Password:', True, s) then
          SetProtection(False, s);
      end;
    cmGroup: GroupLines(True);
    cmUngroup: GroupLines(False);
    cmHideDetail: FoldDetail(True);
    cmShowDetail: FoldDetail(False);
    cmNew:
      if FSingle then begin if EventBeforeClose and Confirm then NewDocument; end
      else
      begin
        AddDocumentSlot;
        NewDocument;
      end;
    cmClose: CloseDocument(FDoc);
    cmUpdateLinks: UpdateLinks;
    cmMoveSheet: MoveSheetCommand;
    cmNextBook: SelectDocument((FDoc + 1) mod FDocs.Count);
    cmOpen: DoOpen;
    cmImportText: DoImportText;
    cmNewWindow: StartWindow('');
    cmOpenWindow: DoOpenWindow;
    cmPrint: DoPrint;
    cmPreview: DoPreview;
    cmZoomCustom:
      begin
        s := IntToStr(FGrid.Zoom);
        if InputQuery('Zoom', 'Percent (25 to 400):', s) then SetZoomText(s);
        FGrid.SetFocus;
      end;
    cmRecent1..cmRecent8: RecentOpen(Ord(Cmd) - Ord(cmRecent1));
    cmSave: SaveDoc(False);
    cmSaveAs: SaveDoc(True);
    cmExportJson: DoExportJson;
    cmPassword: DoPassword;
    cmQuit: Close;
    cmAutoSum: DoAutoSum;
    cmSort, cmSortAsc, cmSortDesc: DoSort(TCmd(Cmd));
    cmAutoFilter: DoAutoFilter;
    cmValidation: DoValidation;
    cmHelpers: ManageHelpers;
    cmHelperAgain:
      begin
        if HelperBlockAtCursor(i) then RunHelperAgain(FCurrent, i);
        FGrid.SetFocus;
      end;
    cmHelperInput: DoHelperInput;
    cmNote: DoNote;
    cmChart: DoInsertChart;
    cmSlicer: DoInsertSlicer;
    cmControls: ChooseControl;
    cmCtlButton..cmCtlLabel: DoInsertControl(ctButton + Ord(cmd) - Ord(cmCtlButton));
    cmTable: DoMakeTable;
    cmTableSettings: DoTableSettings;
    cmPivot: DoPivot;
    cmPivotRefresh: DoPivotRefresh;
    cmPivotRemove: DoPivotRemove;
    cmQuery: DoQueryNew;
    cmQueryEdit: DoQueryEdit;
    cmQueryRefresh: DoQueryRefresh;
    cmQueryRefreshAll: DoQueryRefreshAll;
    cmQueryRemove: DoQueryRemove;
    cmDbConnections: begin ConnectionsDialog(Self, QueryDir); FGrid.SetFocus; end;
    cmNames: DoNames;
    cmCondFormat: DoCondFormat;
    cmRunMacro: DoRunMacro;
    cmFunction2: DoFunctionWizard;
    cmFilter, cmShowAllRows, cmHideRows, cmHideCols, cmUnhide: DoFilter(TCmd(Cmd));
    cmColWidth: AskSize(True);
    cmRowHeight: AskSize(False);
    cmFitCols: FitSizes(True);
    cmFitRows: FitSizes(False);
    cmContextKey: ContextAtCell;
    cmInsertAsk: AskShift(False);
    cmFormatCells: AskFormat;
    cmStrike: ToggleStrike;
    cmPainter: StartPainting;
    cmRemoveDups: DoRemoveDuplicates;
    cmGoTo:
      begin
        { the name box takes an address, a range or a name }
        if FGrid.Editing then FGrid.CommitEdit;
        FName.SetFocus;
        FName.SelectAll;
      end;
    cmShowFormulas:
      begin
        FShowFormulas := not FShowFormulas;
        Model.ShowFormulas := FShowFormulas;
        Model.Changed;
      end;
    cmSpill:
      begin
        FSpill := not FSpill;
        PutSetting('spill', IntToStr(Ord(FSpill)));
        FMenu.SetChecked(Ord(cmSpill), FSpill);
        for i := 0 to FModels.Count - 1 do TSheetModel(FModels[i]).Spill := FSpill;
      end;
    cmTextColumns: DoTextColumns;
    cmMerge: MergeCells(True, True);
    cmUnmerge: MergeCells(False, True);
    cmDecMore: ShiftDecimals(1);
    cmDecLess: ShiftDecimals(-1);
    cmDeleteAsk: AskShift(True);
    cmFillDown, cmFillRight, cmFillSeries: DoFill(TCmd(Cmd));
    cmInsertDate: InsertNow(True);
    cmInsertTime: InsertNow(False);
    cmFind: OpenFind(False);
    cmReplace: OpenFind(True);
    cmFindNext, cmFindPrev:
      if (FFindForm = nil) or (FFindForm.FindText = '') then OpenFind(False)
      else GoFind(Cmd = cmFindPrev, FFindForm.Options, True);
    cmUndo: DoUndo(False);
    cmRedo: DoUndo(True);
    cmCut: CopySelection(True);
    cmCopy: CopySelection(False);
    cmPaste: PasteClipboard;
    cmPasteSpecial: PasteSpecial;
    cmPasteValues: PasteSpecialWith(pwValues, False);
    cmClearFormats: ClearFormats;
    cmInsertCopied: InsertCopied;
    cmGoalSeek: DoGoalSeek;
    cmTracePrec: DoTrace(True);
    cmTraceDeps: DoTrace(False);
    cmTraceClear: ClearTrace;
    cmPicture: DoInsertPicture;
    cmFlashFill: DoFlashFill;
    cmSpelling: DoSpelling;
    cmConsolidate: DoConsolidate;
    cmDataTable: DoDataTable;
    cmScenarios: DoScenarios;
    cmSparklines: DoSparklines;
    cmRemoveSparklines: DoRemoveSparklines;
    cmLink: EditLink;
    cmOpenLink: FollowLink;
    cmRemoveLink: RemoveLink;
    cmSubtotals: DoSubtotals;
    cmGridlines:
      begin
        FUndo.RememberAll('Gridlines', ActiveSheet);
        ActiveSheet.Layout.HideGrid := not ActiveSheet.Layout.HideGrid;
        Model.Changed;
        Touch;
      end;
    cmPageBreak, cmNoPageBreak:
      begin
        { a new page above and left of the cell; a whole row or column selected breaks that way only }
        FUndo.RememberAll('Page Break', ActiveSheet);
        if WholeSelection <> 2 then ActiveSheet.Layout.SetBreak(True, FGrid.Row + 1, Cmd = cmPageBreak);
        if WholeSelection <> 1 then ActiveSheet.Layout.SetBreak(False, FGrid.Col + 1, Cmd = cmPageBreak);
        Touch;
        if Cmd = cmPageBreak then FStatus.RightText := 'Printed pages now break above and left of this cell'
        else FStatus.RightText := 'The page break is removed';
      end;
    cmClear: ClearSelection;
    cmSelectAll: FGrid.SelectAll;
    cmInsertRow, cmInsertCol, cmDeleteRow, cmDeleteCol, cmInsertDown, cmInsertRight, cmDeleteUp, cmDeleteLeft: InsertDelete(Cmd);
    cmPrintArea, cmPrintAreaClear, cmRepeatRows, cmRepeatCols, cmRepeatClear: PrintSetting(TCmd(Cmd));
    cmInsertSheet:
      begin
        sh := FBook.Add('');
        if sh <> nil then
        begin
          FUndo.AddedSheet('Insert sheet', sh);
          RebuildSheets(FBook.Count - 1);
          Touch;
        end;
      end;
    cmDeleteSheet: DeleteSheetAt(FCurrent);
    cmHideSheet: HideSheet;
    cmUnhideSheet: UnhideSheet;
    cmRenameSheet:
      begin
        s := FBook.Names[FCurrent];
        if InputQuery('Rename Sheet', 'Name:', s) then RenameSheetTo(s);
      end;
    cmBold, cmItalic, cmUnderline, cmAlignLeft, cmAlignCenter, cmAlignRight: ApplyStyle(Cmd);
    cmWrap: ToggleWrap;
    cmBorderBox: ApplyBorders(6);
    cmBorderNone: ApplyBorders(4);
    cmFmtGeneral: ApplyNumberFormat('');
    cmFmtNumber: ApplyNumberFormat('0.00');
    cmFmtThousands: ApplyNumberFormat('#,##0.00');
    cmFmtPercent: ApplyNumberFormat('0.0%');
    cmFmtMoney: ApplyNumberFormat('#,##0.00');
    cmFmtDate: ApplyNumberFormat('yyyy-mm-dd');
    cmFmtTime: ApplyNumberFormat('hh:mm:ss');
    cmFreeze:
      begin
        RememberAll('Freeze');
        { frozen titles take the place of a split }
        ActiveSheet.Layout.SplitRows := 0;
        ActiveSheet.Layout.SplitCols := 0;
        ActiveSheet.Layout.FreezeRows := FGrid.Row;
        ActiveSheet.Layout.FreezeCols := FGrid.Col;
        Model.Changed;
        Touch;
      end;
    cmUnfreeze:
      begin
        RememberAll('Unfreeze');
        ActiveSheet.Layout.FreezeRows := 0;
        ActiveSheet.Layout.FreezeCols := 0;
        Model.Changed;
        Touch;
      end;
    cmSplit:
      begin
        RememberAll('Split');
        if (ActiveSheet.Layout.FreezeRows > 0) or (ActiveSheet.Layout.FreezeCols > 0) then
        begin
          ActiveSheet.Layout.FreezeRows := 0;
          ActiveSheet.Layout.FreezeCols := 0;
          Model.Changed;
        end;
        FGrid.ToggleSplit;
        Model.Changed;
        Touch;
      end;
    cmAbout:
      begin
        CloseFlatPopups;
        AboutDialog(Self, VERSION, 'mkcalc', 'github.com/mythicalkingdom/mkcalc',
          'A spreadsheet that saves OpenDocument (.ods) and reads and writes Excel (.xlsx, .xlsm), CSV and tab separated text. ' +
          'OpenFormula, with the engine of mkspread (mksheet). Drawn with BGRABitmap on Lazarus.');
      end;
    cmZoomIn, cmZoomOut, cmZoom50, cmZoom75, cmZoom100, cmZoom125, cmZoom150, cmZoom200:
      begin
        case Cmd of
          cmZoomIn: FGrid.Zoom := NextZoom(FGrid.Zoom, True);
          cmZoomOut: FGrid.Zoom := NextZoom(FGrid.Zoom, False);
          cmZoom50: FGrid.Zoom := 50;
          cmZoom75: FGrid.Zoom := 75;
          cmZoom100: FGrid.Zoom := 100;
          cmZoom125: FGrid.Zoom := 125;
          cmZoom150: FGrid.Zoom := 150;
          cmZoom200: FGrid.Zoom := 200;
        end;
      end;
    cmDark:
      begin
        PutSetting('dark', IntToStr(1 - StrToIntDef(GetSetting('dark', '0'), 0)));
        MessageDlg(AppName_, 'The colours change the next time the program starts.', mtInformation, [mbOK], 0);
      end;
  end;
  if Cmd in [cmPaste, cmPasteSpecial, cmPasteValues, cmCut] then QueueEvent(meChange, FGrid.Selection);
  if (Cmd in [cmBold, cmItalic, cmUnderline, cmAlignLeft, cmAlignCenter, cmAlignRight, cmFreeze, cmUnfreeze, cmSplit, cmWrap, cmBorderBox, cmBorderNone, cmFmtGeneral, cmFmtNumber, cmFmtThousands, cmFmtPercent, cmFmtMoney, cmFmtDate, cmFmtTime, cmCopy, cmPaste, cmPasteSpecial, cmPasteValues, cmClearFormats, cmCut, cmClear]) and not FGrid.Editing then FGrid.SetFocus;
  except
    on EAbort do ;      { refused: the message is on the status bar }
  end;
end;

{ ---------------------------------------------------------------- database queries }

function TMainForm.QueryDir: string;
begin
  if SettingsDir <> '' then Result := SettingsDir else Result := GetAppConfigDir(False);
end;

{ what the status line says about a query }
function TMainForm.QueryNotes(sheetNo, idx: Integer): string;
var
  q: TQueryDef;
  names: TStringList;
  values: TQueryValues;
  native, err: string;
begin
  q := FBook[sheetNo].Layout.Query(idx);
  Result := 'Query "' + q.Name + '"';
  if q.Rows = 0 then exit(Result + ' has not been run: Data > Refresh Query');
  names := TStringList.Create;
  try
    if PrepareSql(q.Sql, DialectOf(q.Kind), native, names, err) then
      if not ParamValues(FBook, FBook.Names[sheetNo], q, names, values, err) or (ValuesText(values) <> q.Used) then
        Result := Result + ' is out of date';
  finally
    names.Free;
  end;
  if q.Incomplete then Result := Result + ' is incomplete (row limit)';
  Result := Result + ': changes typed into it are lost on refresh';
end;

procedure TMainForm.QueryCancelClick(Sender: TObject);
begin
  FQueryCancel := True;
end;

{ asked while a query runs: the window stays painted, and after a moment there is a Cancel button }
function TMainForm.QueryCancelCheck: Boolean;
begin
  if (FQueryWait = nil) and (GetTickCount64 - FQueryStart > 700) then
  begin
    FQueryWait := TForm.CreateNew(Self);
    FQueryWait.Scaled := False;
    FQueryWait.Caption := 'Database Query';
    FQueryWait.BorderStyle := bsDialog;
    FQueryWait.Position := poOwnerFormCenter;
    FQueryWait.FormStyle := fsStayOnTop;
    FQueryWait.ClientWidth := S_(300);
    FQueryWait.ClientHeight := S_(110);
    ThemeDialog(FQueryWait);
    FlatLabel(FQueryWait, 'Running the query...', S_(20), S_(20));
    FlatButton(FQueryWait, 'Cancel', S_(190), S_(60), S_(90), False).OnClick := @QueryCancelClick;
    FQueryWait.Show;
  end;
  Application.ProcessMessages;
  Result := FQueryCancel;
end;

{ gtk2 takes the keyboard from the sheet when its window is disabled, and the LCL does not notice: asking for
  it again does nothing until something else has had it }
procedure TMainForm.TakeKeyboardBack;
begin
  ActiveControl := nil;
  if FGrid.CanFocus then FGrid.SetFocus;
end;

{ the window takes no input while the database is at work }
procedure TMainForm.QueryBusy(busy: Boolean);
begin
  if busy then
  begin
    FQueryStart := GetTickCount64;
    FHelperBusy := True;
    Enabled := False;
    Screen.Cursor := crHourGlass;
  end
  else
  begin
    Screen.Cursor := crDefault;
    FreeAndNil(FQueryWait);
    Enabled := True;
    FHelperBusy := False;
    TakeKeyboardBack;
  end;
end;

{ '' and the rows, or why not.  used: the parameter values, to tell later whether they changed }
function TMainForm.FetchQuery(const q: TQueryDef; const conn: TDbConn; out res: TQueryResult; out used: string): string;
var
  names: TStringList;
  values: TQueryValues;
  native: string;
  sheetName: string;
begin
  res := Default(TQueryResult);
  used := '';
  sheetName := FBook.Names[FCurrent];
  names := TStringList.Create;
  try
    if not PrepareSql(q.Sql, DialectOf(conn.Kind), native, names, Result) then exit;
    if not ParamValues(FBook, sheetName, q, names, values, Result) then exit;
  finally
    names.Free;
  end;
  used := ValuesText(values);
  FQueryCancel := False;
  res := RunWithPassword(Self, conn, native, values, DefaultRowLimit, @QueryCancelCheck, @QueryBusy);
  if res.Cancelled then Result := 'The query was cancelled.' else Result := res.Error;
end;

function TMainForm.PreviewQuery(const q: TQueryDef; out res: TQueryResult): string;
var
  list: TDbConnArray;
  used: string;
  i: Integer;
begin
  list := LoadConnections(QueryDir);
  i := FindConnection(list, q.Conn);
  if i < 0 then exit('There is no connection ' + q.Conn);
  Result := FetchQuery(q, list[i], res, used);
end;

{ the connection a query asks for; offers to set it up when the user has none of that name }
function TMainForm.QueryConnection(const q: TQueryDef; out conn: TDbConn): Boolean;
var
  list: TDbConnArray;
  i: Integer;
begin
  Result := False;
  list := LoadConnections(QueryDir);
  i := FindConnection(list, q.Conn);
  if (i < 0) and not FQueryNoAsk then
    if MessageDlg('Database Query', 'The query "' + q.Name + '" needs a database connection called "' + q.Conn +
      '", which you have not set up. Set it up now?', mtConfirmation, [mbYes, mbNo], 0) = mrYes then
    begin
      ConnectionsDialog(Self, QueryDir, q.Conn, q.Kind, q.Database);
      list := LoadConnections(QueryDir);
      i := FindConnection(list, q.Conn);
    end;
  if i < 0 then
  begin
    FQueryError := 'There is no connection called "' + q.Conn + '".';
    exit;
  end;
  if (q.Kind <> '') and (list[i].Kind <> q.Kind) then
  begin
    FQueryError := 'The query is written for ' + q.Kind + ', but the connection "' + q.Conn + '" is ' + list[i].Kind + '.';
    exit;
  end;
  conn := list[i];
  Result := True;
end;

function TMainForm.ApplyQuery(sheetNo, idx: Integer; const q: TQueryDef; const what: string; var firstUndo: Boolean): Boolean;
var
  sh: TSheet;
  conn: TDbConn;
  res: TQueryResult;
  old, def: TQueryDef;
  used, err: string;
  moved: Boolean;
  over, i, j: Integer;
  area: TRange;

  procedure RememberArea(const g: TRange);
  begin
    if firstUndo then FUndo.Remember(what, sh, g) else FUndo.RememberAlso(what, sh, g);
    firstUndo := False;
  end;

  { the definition is kept although nothing was filled, so that it can be put right }
  procedure KeepDefinition;
  var
    d: TQueryDef;
  begin
    if what = 'Refresh Query' then exit;
    d := q;
    if idx >= 0 then
    begin
      d.R := old.R; d.C := old.C; d.Rows := old.Rows; d.Cols := old.Cols;
      d.Used := old.Used; d.Incomplete := old.Incomplete; d.ColNames := old.ColNames;
    end;
    RememberArea(NormRange(d.R, d.C, d.R, d.C));
    if idx >= 0 then sh.Layout.SetQuery(idx, d) else sh.Layout.AddQuery(d);
    Model.Changed;
    Touch;
  end;

begin
  Result := False;
  FQueryError := '';
  sh := FBook[sheetNo];
  old := Default(TQueryDef);
  if idx >= 0 then old := sh.Layout.Query(idx);
  if not QueryConnection(q, conn) then begin KeepDefinition; exit; end;
  { FetchQuery reads parameter cells without a sheet name from the current sheet }
  if sheetNo <> FCurrent then SelectSheet(sheetNo);
  err := FetchQuery(q, conn, res, used);
  if err <> '' then
  begin
    FQueryError := err;
    KeepDefinition;
    exit;
  end;
  if res.Truncated and not FQueryNoAsk then
    if MessageDlg('Database Query', 'The query "' + q.Name + '" returns more than ' + IntToStr(DefaultRowLimit) +
      ' rows. A part of a result gives wrong totals. Fill the first ' + IntToStr(DefaultRowLimit) + ' anyway?',
      mtWarning, [mbYes, mbNo], 0) <> mrYes then
    begin
      KeepDefinition;
      exit;
    end;
  moved := (idx >= 0) and ((old.R <> q.R) or (old.C <> q.C));
  def := q;
  def.Rows := 0;
  def.Cols := 0;
  if (idx >= 0) and not moved then begin def.Rows := old.Rows; def.Cols := old.Cols; end;
  over := QueryOverwrites(sh, def, res);
  if (over > 0) and not FQueryNoAsk then
    if MessageDlg('Database Query', 'The result fills ' + IntToStr(Length(res.Rows) + 1) + ' rows by ' + IntToStr(Length(res.Columns)) +
      ' columns and replaces ' + IntToStr(over) + ' cells that hold something. Continue?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes then
    begin
      KeepDefinition;
      exit;
    end;
  area := NormRange(def.R, def.C, Min(MaxRow, def.R + Max(Length(res.Rows), def.Rows - 1)),
    Min(MaxCol, def.C + Max(Length(res.Columns), def.Cols) - 1));
  RememberArea(area);
  if moved and (old.Rows > 0) then
  begin
    RememberArea(NormRange(old.R, old.C, old.R + old.Rows - 1, old.C + old.Cols - 1));
    for i := old.R to old.R + old.Rows - 1 do
      for j := old.C to old.C + old.Cols - 1 do
        if sh.Find(i, j) <> nil then sh.Put(i, j, '');
  end;
  err := PutQueryResult(sh, def, res);
  if err <> '' then
  begin
    FQueryError := err;
    exit;
  end;
  def.Used := used;
  if idx >= 0 then sh.Layout.SetQuery(idx, def) else sh.Layout.AddQuery(def);
  FCalc.Recalc;
  Model.Changed;
  Touch;
  UpdateBar;
  UpdateStatus;
  Result := True;
end;

{ runs a query again as it is, asking first when it is one the user has not agreed to run }
function TMainForm.RefreshQuery(sheetNo, idx: Integer; var firstUndo: Boolean): Boolean;
var
  q: TQueryDef;
  conn: TDbConn;
begin
  Result := False;
  FQueryError := '';
  q := FBook[sheetNo].Layout.Query(idx);
  if not QueryConnection(q, conn) then exit;
  if not FQueryNoAsk and not QueryTrusted(QueryDir, q, conn) then
  begin
    if MessageDlg('Run this query?', 'This workbook wants to run this query on your connection "' + conn.Name +
      '". Run it only if you trust where the file came from.' + LineEnding + LineEnding + Copy(q.Sql, 1, 1500),
      mtWarning, [mbYes, mbNo], 0) <> mrYes then exit;
    TrustQuery(QueryDir, q, conn);
  end;
  Result := ApplyQuery(sheetNo, idx, q, 'Refresh Query', firstUndo);
end;

function TMainForm.QueryAtCursor(out idx: Integer): Boolean;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  idx := ActiveSheet.Layout.QueryAt(FGrid.Row + 1, FGrid.Col + 1);
  Result := idx >= 0;
  if not Result then
    MessageDlg('Database Query', 'Put the cursor in the result of a query first.', mtInformation, [mbOK], 0);
end;

procedure TMainForm.DoQueryNew;
var
  q: TQueryDef;
  conn: TDbConn;
  n, i: Integer;
  taken, first: Boolean;
begin
  CloseFlatPopups;
  if FGrid.Editing then FGrid.CommitEdit;
  if ActiveSheet.Layout.QueryAt(FGrid.Row + 1, FGrid.Col + 1) >= 0 then
  begin
    DoQueryEdit;
    Exit;
  end;
  q := Default(TQueryDef);
  q.R := FGrid.Row + 1;
  q.C := FGrid.Col + 1;
  n := 0;
  repeat
    Inc(n);
    q.Name := 'query' + IntToStr(n);
    taken := False;
    for i := 0 to ActiveSheet.Layout.QueryCount - 1 do
      if SameText(ActiveSheet.Layout.Query(i).Name, q.Name) then taken := True;
  until not taken;
  if QueryDialog(Self, QueryDir, q, @PreviewQuery) then
  begin
    if QueryConnection(q, conn) then TrustQuery(QueryDir, q, conn);
    first := True;
    if not ApplyQuery(FCurrent, -1, q, 'Database Query', first) and (FQueryError <> '') then
      MessageDlg('Database Query', FQueryError, mtError, [mbOK], 0);
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoQueryEdit;
var
  q: TQueryDef;
  conn: TDbConn;
  idx: Integer;
  first: Boolean;
begin
  CloseFlatPopups;
  if not QueryAtCursor(idx) then Exit;
  q := ActiveSheet.Layout.Query(idx);
  if QueryDialog(Self, QueryDir, q, @PreviewQuery) then
  begin
    if QueryConnection(q, conn) then TrustQuery(QueryDir, q, conn);
    first := True;
    if not ApplyQuery(FCurrent, idx, q, 'Edit Query', first) and (FQueryError <> '') then
      MessageDlg('Database Query', FQueryError, mtError, [mbOK], 0);
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoQueryRefresh;
var
  idx: Integer;
  first: Boolean;
begin
  if not QueryAtCursor(idx) then Exit;
  first := True;
  if not RefreshQuery(FCurrent, idx, first) and (FQueryError <> '') then
    MessageDlg('Database Query', FQueryError, mtError, [mbOK], 0);
  FGrid.SetFocus;
end;

procedure TMainForm.DoQueryRefreshAll;
var
  s, i, home: Integer;
  first: Boolean;
  failed: string;
begin
  if FGrid.Editing then FGrid.CommitEdit;
  home := FCurrent;
  first := True;           { all of them are one step to undo }
  failed := '';
  for s := 0 to FBook.Count - 1 do
    for i := 0 to FBook[s].Layout.QueryCount - 1 do
      if not RefreshQuery(s, i, first) and (FQueryError <> '') then
        failed := failed + FBook[s].Layout.Query(i).Name + ': ' + FQueryError + LineEnding;
  if home <> FCurrent then SelectSheet(home);
  if failed <> '' then MessageDlg('Database Query', failed, mtError, [mbOK], 0);
  FGrid.SetFocus;
end;

{ the query goes; what it filled stays as ordinary cells }
procedure TMainForm.DoQueryRemove;
var
  idx: Integer;
  q: TQueryDef;
begin
  if not QueryAtCursor(idx) then Exit;
  q := ActiveSheet.Layout.Query(idx);
  FUndo.Remember('Remove Query', ActiveSheet, NormRange(q.R, q.C, q.R, q.C));
  ActiveSheet.Layout.DeleteQuery(idx);
  Model.Changed;
  Touch;
  UpdateStatus;
  FGrid.SetFocus;
end;

function TMainForm.PivotHere(out idx: Integer): Boolean;
begin
  idx := ActiveSheet.Layout.PivotAt(FGrid.Row + 1, FGrid.Col + 1);
  Result := idx >= 0;
  if not Result then MessageDlg('Pivot Table', 'Select a cell of the pivot table first.', mtInformation, [mbOK], 0);
end;

{ fills the table idx of the current sheet (-1: a new one here) from def; False when it was not done }
{ as other spreadsheets do, a column of the standard width makes room for a date typed into it (0-based) }
procedure TMainForm.FigureEntered(r, c: Integer);
begin
  if not ActiveSheet.Layout.ColWidthIsSet(c + 1) then FGrid.WidenForFigure(r, c);
end;

function TMainForm.ApplyPivot(idx: Integer; const def: TPivotDef; const what: string; keepUndo: Boolean): Boolean;
var
  sh: TSheet;
  d, old: TPivotDef;
  g: TPivotGrid;
  err: string;
  over, n: Integer;
  list: TPivotDefArray;
  area: TRange;
begin
  Result := False;
  sh := ActiveSheet;
  d := def;
  old := Default(TPivotDef);
  if idx >= 0 then old := sh.Layout.Pivots[idx];
  d.Rows := 0;
  d.Cols := 0;
  if (idx >= 0) and (old.R = d.R) and (old.C = d.C) then begin d.Rows := old.Rows; d.Cols := old.Cols; end;
  err := PivotCompute(FBook, d, g);
  if err <> '' then
  begin
    MessageDlg('Pivot Table', err, mtError, [mbOK], 0);
    Exit;
  end;
  over := PivotOverwrites(sh, d, g);
  if (over > 0) and (not FQueryNoAsk) and (MessageDlg('Pivot Table', 'The table fills ' + IntToStr(Length(g)) + ' rows by ' +
    IntToStr(Length(g[0])) + ' columns and replaces ' + IntToStr(over) + ' cells that hold something. Continue?',
    mtConfirmation, [mbYes, mbNo], 0) <> mrYes) then Exit;
  area := NormRange(d.R, d.C, Min(MaxRow, d.R + Max(Length(g), d.Rows) - 1), Min(MaxCol, d.C + Max(Length(g[0]), d.Cols) - 1));
  { on a sheet made for it, undoing the sheet is all there is to undo }
  if keepUndo then FUndo.Remember(what, sh, area);
  { a table that moved leaves its old cells }
  if (idx >= 0) and ((old.R <> d.R) or (old.C <> d.C)) and (old.Rows > 0) then
  begin
    FUndo.RememberAlso(what, sh, NormRange(old.R, old.C, old.R + old.Rows - 1, old.C + old.Cols - 1));
    PivotClear(sh, old);
  end;
  err := PivotWrite(sh, d, g);
  if err <> '' then
  begin
    MessageDlg('Pivot Table', err, mtError, [mbOK], 0);
    Exit;
  end;
  list := Copy(sh.Layout.Pivots);
  n := idx;
  if n < 0 then begin n := Length(list); SetLength(list, n + 1); end;
  list[n] := d;
  sh.Layout.Pivots := list;
  Model.Changed;
  { its dates are given room (other figures shorten themselves) }
  for over := 0 to High(g) do
    for n := 0 to High(g[over]) do
      if (g[over][n].Kind = pcNumber) and (g[over][n].NumFmt <> '') then FigureEntered(d.R - 1 + over, d.C - 1 + n);
  Touch;
  UpdateBar;
  UpdateStatus;
  Result := True;
end;

{ edits the table the cursor is in, or makes a new one from the selection or the block around the cursor }
procedure TMainForm.DoPivot;
var
  idx, i, j, n: Integer;
  def: TPivotDef;
  newSheet, taken: Boolean;
  g: TRange;
  sh: TSheet;
begin
  idx := ActiveSheet.Layout.PivotAt(FGrid.Row + 1, FGrid.Col + 1);
  if idx >= 0 then
  begin
    def := ActiveSheet.Layout.Pivots[idx];
    PivotGrowSource(FBook, def);          { the window shows the data as it is now }
  end
  else
  begin
    def := Default(TPivotDef);
    g := NormRange(FGrid.Selection.Top + 1, FGrid.Selection.Left + 1, FGrid.Selection.Bottom + 1, FGrid.Selection.Right + 1);
    if (g.R1 = g.R2) and (g.C1 = g.C2) then g := CurrentRegion(ActiveSheet, g.R1, g.C1);
    if g.R2 > g.R1 then
    begin
      def.SourceSheet := ActiveSheet.SheetId;
      def.SR1 := g.R1; def.SC1 := g.C1; def.SR2 := g.R2; def.SC2 := g.C2;
    end;
    n := 0;
    repeat
      Inc(n);
      def.Name := 'Pivot ' + IntToStr(n);
      taken := False;
      for i := 0 to FBook.Count - 1 do
        for j := 0 to High(FBook[i].Layout.Pivots) do
          if SameText(FBook[i].Layout.Pivots[j].Name, def.Name) then taken := True;
    until not taken;
    def.R := 1;
    def.C := 1;
  end;
  if not PivotDialog(Self, FBook, FCurrent, def, newSheet, idx >= 0) then begin FGrid.SetFocus; Exit; end;
  if newSheet then
  begin
    sh := FBook.Add('');
    if sh <> nil then
    begin
      FUndo.AddedSheet('Pivot Table', sh);
      RebuildSheets(FBook.Count - 1);
      { Excel shows the filters above a table: the rows for them are left free }
      if PivotPageCount(def) > 0 then def.R := PivotPageCount(def) + 2 else def.R := 1;
      def.C := 1;
      ApplyPivot(-1, def, 'Pivot Table', False);
    end;
  end
  else ApplyPivot(idx, def, 'Pivot Table');
  FGrid.SetFocus;
end;

procedure TMainForm.DoPivotRefresh;
var
  idx, added: Integer;
  d: TPivotDef;
begin
  if PivotHere(idx) then
  begin
    d := ActiveSheet.Layout.Pivots[idx];
    added := PivotGrowSource(FBook, d);
    if ApplyPivot(idx, d, 'Refresh Pivot Table') and (added > 0) and (not FQueryNoAsk) then
      MessageDlg('Pivot Table', 'Rows added below the data were taken in: ' + IntToStr(added) + '.' + LineEnding +
        'The data now ends at row ' + IntToStr(d.SR2) + '.', mtInformation, [mbOK], 0);
  end;
  FGrid.SetFocus;
end;

procedure TMainForm.DoPivotRemove;
var
  idx: Integer;
  d: TPivotDef;
  list: TPivotDefArray;
begin
  if not PivotHere(idx) then Exit;
  d := ActiveSheet.Layout.Pivots[idx];
  FUndo.Remember('Remove Pivot Table', ActiveSheet, NormRange(d.R, d.C, d.R + Max(1, d.Rows) - 1, d.C + Max(1, d.Cols) - 1));
  PivotClear(ActiveSheet, d);
  list := Copy(ActiveSheet.Layout.Pivots);
  Delete(list, idx, 1);
  ActiveSheet.Layout.Pivots := list;
  Model.Changed;
  Touch;
  UpdateStatus;
  FGrid.SetFocus;
end;

end.

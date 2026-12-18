(*
 * Copyright (c) 2026 Sebastian Jaenicke (github.com/jaenicke)
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *)
unit Expert.AutoImport;

// "Add unit for a missing symbol" (auto-import), driven by DelphiLSP's own
// diagnostics: an undeclared identifier is reported as code E2003, from which
// we take the identifier, look it up in the background unit index, and add the
// declaring unit to the file's uses clause.
//
// Two entry points:
//   AddUnitForIdentifierAtCursor - resolves the identifier under the caret,
//     showing a small caret-anchored chooser popup (VS-like) when there is
//     more than one candidate unit or section choice.
//   ResolveMissingUnits          - a batch dialog listing every unresolved
//     identifier in the file with its suggested unit + target section.
//
// Live indicator ("lightbulb"): StartAutoImportLive watches the active
// buffer. Diagnostics come from TWO COMPLEMENTARY sources that merge:
//   * IDE: Expert.StructureErrors pushes the IDE's own Error Insight
//     results (Structure view notifier) via LiveReportErrorDiags - fast,
//     but ERRORS only.
//   * Both hosts: a low-frequency poller runs our own LSP diagnostics in
//     the background once per idle buffer state (all ToolsAPI access on
//     the main thread; the worker only waits on LSP). This is the only
//     source of HINT fixes (H2443/H2164); its result is the superset and
//     replaces the structure result for the same buffer state.
// When the caret sits on a line with a missing identifier whose unit is
// known, a small non-focus-stealing button appears just below the caret;
// clicking it opens the chooser popup. The hint is bound to the error line:
// it hides when the caret moves elsewhere, the line scrolls out of view or
// the buffer changes.

interface

uses
  System.SysUtils, Lsp.Protocol, Expert.UsesEditor, Expert.UnitIndex;

type
  TQuickFixKind = (qfAddUnit, qfRenameIdent, qfFixUsesName, qfRemoveUses,
    qfAlignHeader, qfRemoveVar, qfInsertSemi, qfInitVar, qfRemoveAssign,
    qfAddReintroduce, qfImplStub, qfClassStub, qfRemoveToken,
    qfRemovePrivate, qfDeclareVar, qfDeclareInlineVar, qfImplIntfMethod,
    qfAlignDeclToImpl, qfStringCast);

  /// <summary>The span a string cast has to go around. 0-based lines, and
  ///  0-based columns where EndCol is INCLUSIVE.</summary>
  TStringCastSpan = record
    StartLine, StartCol, EndLine, EndCol: Integer;
  end;

  /// <summary>One concrete, applicable fix action derived from a compiler
  ///  diagnostic. See ResolveQuickFixes for the providers.</summary>
  TQuickFix = record
    Kind: TQuickFixKind;
    Line: Integer;              // 0-based line the fix anchors to
    Caption: string;            // short hint-label text
    // token replacement / marker anchor:
    Col: Integer;               // 0-based start column of the token
    TokenLen: Integer;
    NewText: string;            // replacement / generated text (kind-specific)
    // uses handling:
    Identifier: string;         // affected identifier (kind-specific)
    UnitNames: TArray<string>;  // qfAddUnit: candidate units (deduped)
    Section: TUsesSection;      // target section for uses additions
    FollowUpUnit: string;       // qfRenameIdent: unit to add after renaming
    OldUnit: string;            // qfRemoveUses: unit to remove
    AuxLine: Integer;           // qfInitVar: 0-based line of the routine's 'begin';
                                //  qfAlignHeader / qfAlignDeclToImpl anchored at a
                                //  DECLARATION: its implementation line (> 0)
    // The diagnostic this fix answers - stamped centrally in
    // ResolveQuickFixes, so a caller (the MCP tools since 2026-09-24) can
    // judge a fix by its CAUSE and not only by its caption.
    DiagCode: string;
    DiagMessage: string;
    DiagLine: Integer;          // 0-based
    DiagCol: Integer;           // 0-based
  end;

/// <summary>Turns compiler diagnostics into concrete quick fixes. Pure
///  function of (content, diagnostics) plus the immutable unit-index
///  snapshot - safe on any thread. Providers: E2003 (add unit / "did you
///  mean" rename), F2613/F2063 (fix or remove a uses entry), E2037 (align
///  the implementation header with the declaration), H2443 (add the unit
///  the hint names to uses), H2164 (remove an unused variable),
///  E2029/E2066 (insert a missing ';'), W1036 (initialize a variable with
///  Default at the routine's begin), H2077 (remove a dead assignment),
///  W1010 (add reintroduce), E2065 (generate an empty implementation for
///  an unsatisfied forward - method, routine, or class forward
///  declaration stub).</summary>
function ResolveQuickFixes(const AContent: string;
  const ADiags: TArray<TLspErrorDiag>): TArray<TQuickFix>;

/// <summary>Identifier of an E2003 diagnostic. Prefers the QUOTED name from
///  the (localized) message - for generic types the compiler reports
///  'TList<>' while the range points at/into the type ARGUMENTS, so the
///  token at the range would be 'Integer' (or a type parameter). Falls back
///  to the token at the range position. '' when nothing usable; ACol0/ALen
///  anchor the identifier on its line (markers, rename replacement).</summary>
function E2003IdentFromDiag(const ALines: TArray<string>;
  const D: TLspErrorDiag; out ACol0, ALen: Integer): string;

/// <summary>True when the identifier at ACol0/ALen (0-based col) is
///  followed by '<' - a generic instantiation ("TList<Integer>").</summary>
function IsGenericUseAt(const ALine: string; ACol0, ALen: Integer): Boolean;

/// <summary>True when AIdent is visibly DECLARED somewhere in AContent -
///  as a parameter, local/global variable or field ('X: Typ', or
///  'var/const/out X'). An E2003 "undeclared identifier" for such an
///  identifier is an Error-Insight false positive (frequent around
///  anonymous-method parameters) or a stale diagnostic: neither
///  "add unit" nor "did you mean" makes sense then.</summary>
function IdentDeclaredInFile(const AContent, AIdent: string): Boolean;

/// <summary>Drops candidate units whose declaration FORM cannot satisfy
///  the use form: "TList<...>" is never System.Classes' non-generic TList,
///  a bare "TList" never the generic one. Only filters when at least one
///  matching-form candidate exists - otherwise all hits are kept.</summary>
function FilterHitsByGenericUse(const AHits: TArray<TFindUnitHit>;
  AGenericUse: Boolean): TArray<TFindUnitHit>;

/// <summary>The type an assignment's right-hand side gives away without
///  a compiler: "TList<Integer>.Create" -> 'TList<Integer>' (any
///  Create* constructor, generic or qualified types), string / integer /
///  float / Boolean literals. '' when it cannot be told from the text.</summary>
/// <summary>Generic type uses on a source line: identifiers directly
///  followed by '<' and a type argument ("TList<Integer>" -> 'TList' at
///  its 0-based column). Strings and comments are skipped, qualified names
///  ("Generics.Collections.TList<") too - they name their unit.</summary>
function GenericUseTokens(const ALine: string; out ACols: TArray<Integer>): TArray<string>;

function InferAssignedType(const ARhs: string): string;

/// <summary>The type an assignment gives away when the unit's own text
///  may be consulted: InferAssignedType's rules first (a constructor
///  call, a literal), then the DECLARATION the right-hand side names -
///  the result type of an unqualified call ("Card := GetCardInfo(X);" ->
///  what GetCardInfo returns) and the declared type of a bare identifier
///  ("Card := FCurrent;"). A method of the enclosing type counts, and so
///  does a routine declared at the unit's own level; anything else
///  answers ''.
///  Deliberately THIS UNIT ONLY - no index, no file reads - so it stays
///  as cheap as the rest of the resolver and safe on its worker
///  thread.</summary>
function InferAssignedTypeIn(const AContent: string;
  const ALines, AMasked: TArray<string>; AUseLine0: Integer;
  const ARhs: string): string;

/// <summary>The declaration part a local for a use at AUSELINE0 belongs
///  to, as the 0-based line its header stands on: the enclosing
///  CLOSURE's when the use is inside an anonymous method - its locals
///  are not the outer routine's, and one declared there would be
///  CAPTURED, i.e. shared by every invocation - and -1 for the enclosing
///  routine itself. The resolver and the applier ask THIS, so a preview
///  and the write that follows it cannot disagree.</summary>
function LocalDeclScopeLine(const ALines: TArray<string>;
  AUseLine0: Integer): Integer;

/// <summary>Where a local declaration "AIdent: AType;" for a use at
///  AUseLine0 goes: before the enclosing routine's 'begin', inside its
///  var section, or with a new 'var' line when the last section is none
///  or const/type/label. AText is raw text incl. line breaks, to insert
///  at the START of line AInsertLine0. False without an enclosing routine
///  (a nested routine before the body is skipped whole - the declaration
///  then goes after it, which Delphi allows in any order).</summary>
function PlanLocalVarDecl(const ALines: TArray<string>; AUseLine0: Integer;
  const AIdent, AType: string; out AInsertLine0: Integer;
  out AText: string): Boolean; overload;

/// <summary>Same, into the scope ASCOPEFIRST0 names (see
///  LocalDeclScopeLine); -1 is the enclosing routine.</summary>
function PlanLocalVarDecl(const ALines: TArray<string>; AUseLine0: Integer;
  AScopeFirst0: Integer; const AIdent, AType: string;
  out AInsertLine0: Integer; out AText: string): Boolean; overload;

/// <summary>The same for ANY declaration section of the enclosing routine:
///  AKeyword is 'var' / 'const' / 'type', ABody the declaration itself
///  ("X: Integer" / "CMax = 100"). The body is appended to an existing
///  section only when THAT keyword's section is the last one before
///  'begin' - otherwise a new section line is written, because a 'const'
///  cannot be added under a 'var'. PlanLocalVarDecl is this with
///  'var'.</summary>
function PlanLocalDecl(const ALines: TArray<string>; AUseLine0: Integer;
  const AKeyword, ABody: string; out AInsertLine0: Integer;
  out AText: string): Boolean;

/// <summary>Executes one quick fix. AUnitChoice picks the candidate unit
///  for qfAddUnit (index into UnitNames).</summary>
function ApplyQuickFix(const AFile: string; const AFix: TQuickFix;
  AUnitChoice: Integer): Boolean;

/// <summary>The content AFix would produce - the SINGLE source of truth
///  for the line-local fixes: ApplyQuickFix writes exactly this, and the
///  MCP tools show it before anything is written (user request
///  2026-09-24). False when the kind generates code from elsewhere in the
///  file (implementation stub, interface method, align header) or when the
///  buffer no longer matches what the fix was resolved for.</summary>
/// <summary>How many rows one fix contributes to the quick-fix popup:
///  one per candidate unit for an add-unit fix, one for every other kind.
///  NEVER zero for a kind that carries a caption - a fix the resolver
///  produced has to be offerable, and a popup that lists nothing is what a
///  missing case branch looked like: the hint said a fix was there and the
///  list was empty (reported with a screenshot, 2.20.1).</summary>
function QuickFixActionCount(const AFix: TQuickFix): Integer;

/// <summary>The text of ONE row of the quick-fix popup. AUNITCHOICE picks
///  the candidate unit of an add-unit fix and is -1 for every other kind;
///  those answer with the caption the RESOLVER wrote, which is why a new
///  kind needs nothing here.</summary>
function QuickFixActionCaption(const AFix: TQuickFix; AUnitChoice: Integer;
  ASection: TUsesSection): string;

/// <summary>The type a W1058/W1057 says the value was converted TO: the
///  LAST quoted name of the message, which is where the German ("von 'X'
///  zu 'Y'") and the English ("from 'X' to 'Y'") wording both put it - so
///  this keys on the position and not on a word. '' when the message has
///  no two quoted parts or the name is no identifier.</summary>
function StringCastTargetType(const AMessage: string): string;

/// <summary>Delimits the expression a W1058 refers to, so a cast can be
///  put around it.
///  MEASURED (three scratch_analyze probes against the IDE's own DelphiLSP,
///  2026-11-07): the position the compiler reports is the token that
///  FOLLOWS the enclosing expression context - the ';' of the statement,
///  or the ')' / ',' of an argument list - and NOT the end of the converted
///  sub-expression. "B := A = U;" reports at the ';', not behind the 'A'
///  that was converted, and "if A = U then" reports at the 'then'.
///  So the span runs BACKWARDS from there to the boundary that opened the
///  context, and the walk may only cross what a string expression is made
///  of at depth 0: names, literals, bracket groups, '.', '^' and '+' (the
///  only string-valued operator). Everything else is REFUSED with its
///  reason - above all a comparison, where the converted value is ONE
///  OPERAND and the message does not say which.
///  AMASKED is ALINES through MaskCommentsAndStrings; the boundaries are
///  read from it so a ';' inside a string or a comment cannot end an
///  expression, while both ends of the span come from the raw line.</summary>
function PlanStringCastSpan(const ALines, AMasked: TArray<string>;
  ADiagLine, ADiagCol: Integer; out ASpan: TStringCastSpan;
  out AWhy: string): Boolean;

function PlanQuickFixText(const AContent: string; const AFix: TQuickFix;
  AUnitChoice: Integer; out ANewContent: string): Boolean;

type
  /// <summary>Asked before each fix of a batch; return '' to apply it or
  ///  the reason why not (the MCP bridge refuses what needs a dialog).</summary>
  TQuickFixBatchCheck = reference to function(const AFix: TQuickFix): string;

/// <summary>Order in which a batch is applied: fixes that edit AT their
///  own line bottom-up (a fix never moves the lines above it), then the
///  uses-clause fixes, which work by unit NAME and not by position. Pure.</summary>
function OrderFixesForBatch(const AFixes: TArray<TQuickFix>): TArray<TQuickFix>;

/// <summary>Where the line AAnchor (the fix line's text when the batch
///  started) is now: AOldLine when it is still there, else AOldLine +
///  ADelta (the change of the line count so far), else the NEAREST equal
///  line within 60 lines; -1 when it is gone (the fix is skipped, never
///  applied somewhere else). Pure.</summary>
function RelocateFixLine(const ALines: TArray<string>; const AAnchor: string;
  AOldLine, ADelta: Integer): Integer;

/// <summary>Applies several fixes of ONE file (see OrderFixesForBatch /
///  RelocateFixLine). A qfAddUnit fix is applied only with exactly one
///  candidate unit - several need a choice. ACheck may refuse single
///  fixes. Returns the number applied; AReport lists the skipped ones
///  with their reason.</summary>
function ApplyQuickFixBatch(const AFile: string; const AFixes: TArray<TQuickFix>;
  const ACheck: TQuickFixBatchCheck; out AReport: string): Integer;

/// <summary>Human-readable kind of a fix ("Remove unused variable").</summary>
function QuickFixKindText(AKind: TQuickFixKind): string;

/// <summary>E2037 fix: rewrites the implementation header at/around ALine0
///  (0-based) so parameters and return type match the declaration, keeping
///  the implementation's parameter names. False when the declaration is
///  not found or ambiguous (overloads).</summary>
function AlignImplHeaderToDecl(const AFile: string; ALine0: Integer): Boolean;

procedure AddUnitForIdentifierAtCursor;
procedure ResolveMissingUnits;

procedure StartAutoImportLive;
procedure StopAutoImportLive;

/// <summary>True when the live checker holds FRESH results (matching the
///  current buffer content) for AFile; ACount is then the number of missing
///  identifiers with at least one known unit. Used by menus to enable /
///  annotate their quick-fix entry. False = no live data (caller should
///  keep the entry enabled and let the on-demand path decide).</summary>
function LiveFreshInfo(const AFile: string; out ACount: Integer): Boolean;

/// <summary>Tags for the diagnostics sources. WHICH source produced the
///  current result decides what an empty payload means: from the SAME
///  source it is a retraction ("re-evaluated, the error is gone") and the
///  fixes go away at once; from a DIFFERENT one it is just silence and
///  the existing fixes stay.</summary>
const
  SrcLsp = 'lsp';
  SrcStructure = 'structure';
  SrcCompiler = 'compiler';

/// <summary>Feeds the live checker with error diagnostics obtained from an
///  EXTERNAL source - in the IDE that is the Structure view, which mirrors
///  Delphi's own Error Insight (see Expert.StructureErrors). AContent must
///  be the buffer content the diagnostics refer to. These fast, errors-only
///  results are published immediately; the complementary LSP pass (which
///  adds the hint fixes) still runs for the same buffer state and replaces
///  them as the superset. Main thread only.</summary>
procedure LiveReportErrorDiags(const AFile, AContent: string;
  const ADiags: TArray<TLspErrorDiag>; const ASource: string = SrcStructure);

/// <summary>Opens the quick-fix chooser popup for the fixes on the CARET
///  line, taken from the FRESH live results of AFile. False when there is
///  no fresh fix there. Used by the Structure-view double-click
///  integration (the IDE navigates to the error first).</summary>
function LiveShowFixAtCaret(const AFile: string): Boolean;

/// <summary>True while the live checker is still resolving (or has a
///  resolve queued) - a False from LiveShowFixAtCaret then means "not
///  ready yet", not "nothing to fix"; the caller may retry shortly.</summary>
function LiveResolveBusy: Boolean;

/// <summary>The FRESH quick fixes anchored to the 0-based line ALine0 of
///  AFile - read-only access for the editor line markers
///  (Expert.QuickFixMarkers). Empty when the live results are stale or
///  belong to another file. Main thread only.</summary>
function LiveFixesForLine(const AFile: string; ALine0: Integer): TArray<TQuickFix>;

/// <summary>ALL quick fixes the live check resolved for AFile - only when
///  the results are FRESH for the active buffer state (False otherwise).
///  Main thread only.</summary>
function LiveAllFixes(const AFile: string; out AFixes: TArray<TQuickFix>): Boolean;

/// <summary>True when AUnit is already usable from ASection of AContent
///  (an interface-clause entry serves both sections, an implementation
///  entry only the implementation). The guard that tells a STALE
///  add-unit diagnostic - our LSP can lag one edit behind - from a real
///  one.</summary>
function UnitReachableFrom(const AContent, AUnit: string;
  ASection: TUsesSection): Boolean;

/// <summary>Drops every published live result. Called when the active
///  PROJECT changes: the results are keyed by (file, content hash), so
///  an untouched buffer would otherwise keep showing fixes resolved for
///  the old project context (stale diagnostics survive a reopen).
///  State only - the next poll tick hides the hint.</summary>
procedure LiveResetResults;

/// <summary>Snapshot of the live checker for the status window: the
///  watched buffer, whether an analysis/resolution is in flight, how many
///  fixes the last completed analysis produced and which source answered
///  (our LSP session = incl. hints, or the Structure view = errors only).
///  Reads UI-thread state only - call it from a timer tick.</summary>
procedure LiveStatusInfo(out AFile: string; out AAnalysing, AResolving,
  AFromLsp, AFresh: Boolean; out AFixCount: Integer);

/// <summary>Why the live checker stopped itself ('' while it runs). A
///  feature that switches itself off has to SAY so - that is what the
///  status window is for (audit #37, M28).</summary>
function LiveStoppedReason: string;

/// <summary>ESTIMATED heap bytes the live checker holds: the last pending
///  buffer copy with its diagnostics and the published fixes. MAIN THREAD.</summary>
function LiveMemoryBytes: Int64;

type
  /// <summary>Record describing one private member that H2219 flagged and
  ///  that we could remove: where it is declared, where it is implemented
  ///  and whether that implementation actually does anything.</summary>
  TPrivateMember = record
    Name: string;
    TypeName: string;
    DeclLine: Integer;        // 0-based, the declaration inside the class
    DeclText: string;         // exact text - stale check at apply time
    ImplFirst: Integer;       // 0-based, header line ( -1 = none: a field )
    ImplLast: Integer;        // 0-based, its final "end;"
    BodyEmpty: Boolean;       // no statements between begin and end
    BodyLines: Integer;       // statements the user would lose
  end;

/// <summary>Locates the private member AName of the type enclosing
///  ADeclLine plus its implementation. False when it cannot be removed
///  safely - a virtual/override/abstract/message method, an overload, a
///  name used elsewhere in the unit, or an implementation that cannot be
///  delimited. Pure and testable; the caller decides about the body.</summary>
function FindRemovablePrivate(const AContent: string; ADeclLine0: Integer;
  const AName: string; out AInfo: TPrivateMember): Boolean;

/// <summary>The first line of the XML doc comment block directly above
///  ALine0 - ALine0 itself when there is none. A '///' block documents
///  what FOLLOWS it, so whatever removes a declaration takes it along:
///  safe delete always did, the quick fix left it behind pointing at
///  nothing (forum #225).</summary>
function DocCommentStart(const ALines: TArray<string>; ALine0: Integer): Integer;

/// <summary>Content with AInfo's declaration AND implementation removed -
///  each with the doc comment block above it.</summary>
function RemovePrivateMemberText(const AContent: string;
  const AInfo: TPrivateMember): string;

type
  /// <summary>Asked before a non-empty body is deleted. Unassigned means
  ///  "no UI available" - the fix then REFUSES rather than deleting code
  ///  silently (that is also what keeps the console tests non-modal).</summary>
  TRemoveConfirmFunc = reference to function(const AInfo: TPrivateMember): Boolean;

var
  /// <summary>Set by the IDE / standalone startup to a themed dialog.</summary>
  RemovePrivateConfirm: TRemoveConfirmFunc = nil;

/// <summary>Why the LAST ResolveQuickFixes call did not turn a
///  diagnostic into a fix ('' when it did). Thread-local, so the worker
///  that ran the resolution reads its OWN reason right after the call.
///  "1 diag, 1 fixable -> 0 fix" is otherwise a dead end.</summary>
function LastResolveNote: string;

/// <summary>Bare member name out of an H2219 message. The compiler
///  quotes what it knows - "Test", "Test&lt;T&gt;" for a generic method, or the
///  qualified "TForm4.Test" - so the type prefix and the generic
///  parameter list are cut off. '' when nothing usable remains.</summary>
function H2219NameFromMessage(const AMessage: string): string;

/// <summary>False when a ';' can never be missing at the END of ALine:
///  the line closes with a block opener (begin/then/else/do/of/try/...),
///  an operator or a separator. A missing semicolon always follows a
///  STATEMENT. Guards against a stale diagnostic - after the offending
///  line is deleted the source still reports the old position for a
///  while, and the fix would then offer to insert ';' after 'begin'.</summary>
function CanTakeSemicolon(const ALine: string): Boolean;

/// <summary>True when the statement starting on line ALine0 is the SOLE
///  statement of a control structure: the previous code token (comments
///  skipped, also multi-line ones) is THEN, ELSE, DO or a label/case
///  colon. Deleting such a statement would make the FOLLOWING statement
///  conditional ("if not FCached then" / "  FRetries := 0;" / "Load;").</summary>
function IsSoleBranchStatement(const ALines: TArray<string>; ALine0: Integer): Boolean;

/// <summary>The body line of a generated implementation stub (E2065 /
///  DFM handler): '' for ordinary routines; for an instance CONSTRUCTOR or
///  DESTRUCTOR the inherited call - a constructor stub without it compiles
///  and fails much later, far from the cause. 'override' or a destructor ->
///  'inherited;'; a new constructor of a TObject descendant ->
///  'inherited Create;'; any other parent -> a TODO comment (the right
///  ancestor constructor cannot be guessed); records -> nothing.
///  ADeclText = the declaration's text incl. directives, AOpenerLine = the
///  enclosing type's "TFoo = class(TBar)" line.</summary>
function StubBodyLine(const AKind: string; AIsClassMethod: Boolean;
  const ADeclText, AOpenerLine: string): string;

/// <summary>E2291 "Missing implementation of interface method IFoo.Bar":
///  the interface and method named by the (localized) message - the LAST
///  dotted identifier in it, quotes ignored. False when there is none.</summary>
function E2291MethodFromMessage(const AMessage: string; out AIntf, AMethod: string): Boolean;

/// <summary>The class-side declaration for the interface method declared
///  at ADeclLine0 of AIntfLines: "procedure Bar(const A: Integer);" plus the
///  calling convention it carries (stdcall/safecall/cdecl/pascal/register -
///  it is part of the interface contract). False for an overloaded method
///  (the diagnostic cannot say which overload is missing) or an unreadable
///  header.</summary>
function InterfaceMethodDecl(const AIntfLines: TArray<string>; ADeclLine0: Integer;
  out ADecl: string): Boolean;

/// <summary>Where ADecls go into the class declared at AClassLine0: the end
///  of its (last) PUBLIC section, or a new "public" section before the
///  class's 'end;'. AText is ready for InsertTextAtLineStart(AInsLine),
///  AFirstDeclLine the 0-based line the first declaration will occupy.
///  False when the class body cannot be delimited.</summary>
function PlanInterfaceMethodInsertion(const ALines: TArray<string>; AClassLine0: Integer;
  const ADecls: TArray<string>; out AInsLine: Integer; out AText: string;
  out AFirstDeclLine: Integer): Boolean;

/// <summary>The same, into the visibility section ASECTION ('private',
///  'strict private', 'protected', 'public', 'published'): the end of its
///  last such section, or a new one before the class's 'end;'. An exact
///  match of the section line wins over a looser one, so "private" does not
///  land inside a "strict private" block when a plain one exists. Written
///  for "Edit methods", where the user picks the section (2026-10-03);
///  PlanInterfaceMethodInsertion is this with 'public'.</summary>
function PlanMemberInsertion(const ALines: TArray<string>; AClassLine0: Integer;
  const ASection: string; const ADecls: TArray<string>; out AInsLine: Integer;
  out AText: string; out AFirstDeclLine: Integer): Boolean;

// ---- shared Pascal line helpers (also used by Expert.SafeDeletePlan) -------

/// <summary>AContent split into lines (CRLF / LF).</summary>
function SplitContentLines(const AContent: string): TArray<string>;
/// <summary>The exact INVERSE of SplitContentLines: joined with the line
///  break AOLDCONTENT uses and with none of its own, because the trailing
///  empty element the split keeps for the file's final break produces it.
///  A TStringList.Text gets both wrong - it appends a break (so the
///  trailing element becomes a new blank line and every rewrite grows the
///  file at its end; measured on "Remove unused private", 2026-10-26) and
///  it joins with sLineBreak, which would turn an LF-only unit into a CRLF
///  one. Expert.MethodEdit.JoinPlannedLines is this function; the rule
///  lives here because SplitContentLines does.</summary>
function JoinContentLines(const ALines: TArray<string>;
  const AOldContent: string): string;
/// <summary>0-based line of the 'implementation' keyword, or MaxInt when none.</summary>
function ImplementationLineOf(const ALines: TArray<string>): Integer;
/// <summary>S is a routine header: procedure / function / constructor /
///  destructor, optionally with 'class ' - and 'class operator', which is
///  the ONLY spelling an operator overload has. A BARE 'operator' is
///  deliberately NOT accepted: it is a legal Delphi identifier
///  (System.VarCmplx declares a parameter named Operator) and two callers
///  act on this answer without parsing the header afterwards. The
///  indentation does not matter, and neither does a name - an anonymous
///  'procedure (Sender: TObject)' is accepted too.</summary>
function IsHeaderLine(const S: string; out AKind: string;
  out AIsClassMethod: Boolean): Boolean;
/// <summary>Joins lines from AStart up to the first ';' outside brackets
///  (the signature); AEndLine = last joined line. '' when none.</summary>
function CollectHeader(const ALines: TArray<string>; AStart: Integer;
  out AEndLine: Integer): string;
/// <summary>Name (possibly qualified), parameter text and result type of a
///  collected header.</summary>
function ParseHeader(const AHeader, AKind: string;
  out AQualified, AParams, ARetType: string): Boolean;
/// <summary>0-based line of the IMPLEMENTATION header that belongs to the
///  routine declared at ADeclLine0 (method: "Container.Name", free routine:
///  "Name" at column 0), matched by NAME only - so it is also found when
///  the two signatures differ, which is exactly the case it exists for.
///  -1 when there is none.</summary>
function FindImplementationOfDecl(const ALines: TArray<string>; ADeclLine0: Integer): Integer;
/// <summary>ALines with the declaration at ADeclLine0 rewritten to the
///  signature of the implementation header at AImplLine0: kind, parameters
///  and result type from the implementation, the declaration's own name,
///  'class ' prefix and directives kept, and default values kept for every
///  parameter that survives unchanged (defaults live in the declaration).
///  False when either header cannot be read, the implementation header has
///  NO parameter list (legal Delphi, it matches any declaration - nothing to
///  align) or nothing would change.</summary>
function PlanDeclToImplAlign(const ALines: TArray<string>; ADeclLine0, AImplLine0: Integer;
  out ANewLines: TArray<string>): Boolean;
/// <summary>The type body opener "&lt;Name&gt; = class / record / object /
///  interface / dispinterface" with its KEYWORD - the ONE place that
///  question is answered, after three parsers had disagreed about it
///  ('packed', a leading 'type', generic arguments). A one-line alias, a
///  forward declaration ("TFoo = class;") and a metaclass ("= class of X")
///  open no body; 'class helper', 'class abstract' and 'class sealed' do.
///  The generic signature STAYS part of the name ('TFoo&lt;T&gt;'), which is
///  what a qualified implementation header needs.</summary>
function TypeOpenerName(const ATrimmed: string; out AKeyword: string): string;
/// <summary>The nesting path of the type bodies that enclose ALINE0 -
///  'TOuter.TInner' - with the keyword of the INNERMOST one; '' when none.
///  Reads the MASKED text, so an 'end; { TFoo }' really is counted and an
///  opener inside a block comment is not. Counts ALL FIVE kinds of body:
///  a nested interface's 'end;' used to close the class around it, which
///  is what made the rename of a parameter answer "this routine has one
///  header" for a method of that class and change one of two names Delphi
///  requires to be identical (issue #54). A second opener of the name
///  already found is the other branch of a CONDITIONAL declaration
///  ({$IF} TControl = class(TComponent, IControl) {$ELSE} TControl =
///  class(TComponent)), not a container of it.</summary>
function EnclosingTypePath(const AMasked: TArray<string>; ALine0: Integer;
  out AInnerKeyword: string): string;
/// <summary>'TFoo' for a trimmed "TFoo = class(...)" / "= record" opener that
///  opens a BODY; '' for anything else (forward, metaclass, alias). The
///  CLASS/RECORD half of TypeOpenerName - what this function's callers
///  mean by a container.</summary>
function ClassOpenerName(const ATrimmed: string): string;
/// <summary>The (possibly nested, then qualified 'TOuter.TInner') class or
///  record whose declaration body encloses ALine0; '' = none.</summary>
function EnclosingContainerName(const ALines: TArray<string>; ALine0: Integer): string;
/// <summary>AWord occurs in S as a whole word (case-insensitive).</summary>
function HasWholeWordCI(const S, AWord: string): Boolean;
/// <summary>0-based line an implementation block goes BEFORE: the
///  initialization/finalization keyword, else the final 'end.'; -1 for a
/// <summary>The last line of the top-level section AKEYWORD ('type',
///  'const', ...) inside [AFROM, ATO], or -1. A section ends at the next
///  top-level keyword - a routine implementation included, constructors and
///  destructors among them (issue #57) - and the comment lines in front of
///  that keyword belong to IT, not to the section. Lives here with the
///  other "where does a declaration
///  go" helpers, because three features ask it now: declare-as-constant,
///  and the extraction when its target unit already exists.</summary>
function UnitSectionEnd(const ALines: TArray<string>; const AKeyword: string;
  AFrom, ATo: Integer): Integer;

/// <summary>Where a NEW top-level section goes in [AFROM, ATO]: before the
///  first type / var / routine, and after the section's own uses clause.
///  That is also where a constant must stand when a type below it uses
///  it.</summary>
function UnitSectionAnchor(const ALines: TArray<string>;
  AFrom, ATo: Integer): Integer;

///  file without implementation section.</summary>
function ImplInsertLine(const ALines: TArray<string>): Integer;

/// <summary>True for diagnostic codes a quick-fix provider handles.
///  Everything else can never produce a fix (E2250 & co).</summary>
function IsHandledDiagCode(const ACode: string): Boolean;

/// <summary>Pipeline counters of the last completed resolution for the
///  status window: how many diagnostics the resolver SAW, how many of
///  them carry a code we have a provider for, and where they came from.
///  Turns a bare "0 fixes" into an answer to WHY.</summary>
procedure LiveDiagStats(out ASeen, AHandled: Integer; out ACodes: string);

/// <summary>Why the last resolution turned a FIXABLE diagnostic into no
///  fix at all ('' when it did produce one). See LastResolveNote.</summary>
function LiveDeclineNote: string;

/// <summary>One line per diagnostics source describing its LAST pass -
///  how many diagnostics it saw, how many fixes came out and whether the
///  result was published or dropped. This is what tells "the source never
///  ran" apart from "it ran and its result was discarded".</summary>
procedure LiveSourceStats(out AStructure, ALsp: string);

/// <summary>Class name of the popup that currently keeps the hint
///  hidden ('' when none) - the status window names it, so a wrong
///  suppression can be identified instead of guessed at.</summary>
function LiveHintBlocker: string;

/// <summary>Menu entry point: modal overview of EVERY quick fix in the
///  active unit (line-sorted, sortable columns). Selecting one jumps to
///  its line and opens the regular fix popup there. Waits briefly for a
///  fresh live analysis when none is available yet.</summary>
procedure ShowAllQuickFixes;

var
  /// <summary>Set by Expert.QuickFixMarkers: invoked from the poll TICK
  ///  (safe WM_TIMER context) whenever the published live results change,
  ///  so the markers can invalidate the editor. Never called from
  ///  notifier/queue contexts.</summary>
  GLiveRepaintHook: TProc = nil;

/// <summary>Called after a REAL compile (IOTAIDENotifier50.AfterCompile,
///  not code-insight): re-arms ONE LSP analysis of the active buffer even
///  though the Structure view already answered it. The compiler's full
///  message set - including hints like H2443, which never reach the
///  Structure view and whose window has no read API - is only obtainable
///  through the plugin's own LSP session. State-only (notifier context);
///  the poll tick performs the analysis.</summary>
procedure LiveRefreshAfterCompile;

implementation

uses
  Expert.WorkerLatch,
  Expert.ResourceMonitor,
  System.Classes, System.Types, System.UITypes,
  System.Generics.Collections, System.Generics.Defaults,
  System.IOUtils, System.Math, System.StrUtils,
  System.Hash, System.JSON, System.SyncObjs,
  Winapi.Windows,
  Vcl.Forms, Vcl.Controls, Vcl.StdCtrls, Vcl.ComCtrls, Vcl.ExtCtrls,
  Vcl.Graphics, Vcl.Dialogs,
  Lsp.Client, Lsp.Uri, Expert.LspManager,
  Expert.EditorHelperIntf, Expert.UnitAvailability, Expert.DiagStore,
  Expert.DfmEventCheck,   // MergeParamNames (shared with the DFM auto-fix)
  Expert.DialogHelper, Expert.IdeThemes, Expert.ListViewSort,
  Delphi.FileEncoding, Expert.PascalScanner,
  Expert.SignatureEdit,    // ParseParamList / FormatParamList (align declaration)
  Expert.SignatureCheck;   // TSignatureChecker.ReplaceSignature

type
  TMissingIdent = record
    Identifier: string;         // bare name (compared to the word at cursor)
    GenericUse: Boolean;        // use site is "Name<...>" - display as "Name<>"
    Line: Integer;        // 0-based (from the diagnostic range)
    Section: TUsesSection;// smart default (interface if used above impl)
    Units: TArray<TFindUnitHit>;
  end;

// ---------------------------------------------------------------------------
//  Engine
// ---------------------------------------------------------------------------

function SplitContentLines(const AContent: string): TArray<string>;
begin
  Result := AContent.Replace(#13#10, #10).Replace(#13, #10).Split([#10]);
end;

function JoinContentLines(const ALines: TArray<string>;
  const AOldContent: string): string;
var
  LB: string;
begin
  if Pos(#13#10, AOldContent) > 0 then LB := #13#10
  else if Pos(#10, AOldContent) > 0 then LB := #10
  else LB := sLineBreak;
  Result := string.Join(LB, ALines);
end;

// 0-based line index of the 'implementation' keyword, or MaxInt if none.
function ImplementationLineOf(const ALines: TArray<string>): Integer;
var I: Integer;
begin
  for I := 0 to High(ALines) do
    if SameText(Trim(ALines[I]), 'implementation') then Exit(I);
  Result := MaxInt;
end;

// The same unit name is often found under several paths (3rd-party libs
// typically ship duplicate source dirs). For a uses clause only the NAME
// matters, so collapse the hits to one per unit name (first hit wins -
// Lookup lists the project scope first).
function DedupeByUnitName(const AHits: TArray<TFindUnitHit>): TArray<TFindUnitHit>;
var
  Seen: TDictionary<string, Boolean>;
  Res: TList<TFindUnitHit>;
begin
  if Length(AHits) <= 1 then Exit(AHits);
  Seen := TDictionary<string, Boolean>.Create;
  Res := TList<TFindUnitHit>.Create;
  try
    for var H in AHits do
      if not Seen.ContainsKey(UpperCase(H.UnitName)) then
      begin
        Seen.Add(UpperCase(H.UnitName), True);
        Res.Add(H);
      end;
    Result := Res.ToArray;
  finally
    Res.Free;
    Seen.Free;
  end;
end;

// Used to drop STALE add-unit diagnostics: our LSP (and Error Insight)
// can lag one edit behind, so right after the user added the unit the
// very same E2003 is reported again - without this guard the fix stuck
// to the now-correct buffer state forever.
function UnitReachableFrom(const AContent, AUnit: string;
  ASection: TUsesSection): Boolean;
begin
  Result := UnitInUsesSection(AContent, AUnit, usInterface)
    or ((ASection = usImplementation)
        and UnitInUsesSection(AContent, AUnit, usImplementation));
end;

function ReadCurrentContent(const AFile: string; out AContent: string): Boolean;
begin
  Result := (Editor <> nil) and Editor.ReadEditorContent(AFile, AContent);
  if not Result then
  begin
    if not TFile.Exists(AFile) then Exit(False);
    try AContent := TFile.ReadAllText(AFile); Result := True; except Result := False; end;
  end;
end;

// ---- shared Pascal-header helpers (E2037 align + E2065 stub) --------------

function IsHeaderLine(const S: string; out AKind: string;
  out AIsClassMethod: Boolean): Boolean;
var
  T: string;
begin
  Result := False;
  AKind := '';
  T := Trim(S);
  AIsClassMethod := StartsText('class ', T);
  if AIsClassMethod then T := Trim(Copy(T, 7, MaxInt));
  for var KW in ['procedure', 'function', 'constructor', 'destructor',
    'operator'] do
    if StartsText(KW + ' ', T) and ((KW <> 'operator') or AIsClassMethod) then
    begin
      AKind := KW;
      Exit(True);
    end;
end;

// Joins lines from AStart until the first ';' outside parentheses;
// AEndLine returns the last joined line. '' when no terminator found.
function CollectHeader(const ALines: TArray<string>; AStart: Integer;
  out AEndLine: Integer): string;
var
  I, J, Depth: Integer;
  L: string;
begin
  Result := '';
  Depth := 0;
  for I := AStart to Min(AStart + 11, High(ALines)) do
  begin
    L := StripLineComment(ALines[I]);
    for J := 1 to Length(L) do
    begin
      case L[J] of
        '(', '[': Inc(Depth);
        ')', ']': if Depth > 0 then Dec(Depth);
        ';': if Depth = 0 then
          begin
            AEndLine := I;
            Exit(Trim(Result + ' ' + Copy(L, 1, J)));
          end;
      end;
    end;
    Result := Result + ' ' + L;
  end;
  Result := '';
end;

// Splits a collected header into name / params / return type.
function ParseHeader(const AHeader, AKind: string;
  out AQualified, AParams, ARetType: string): Boolean;
var
  T: string;
  P, Depth, I, OpenP, CloseP, ColonP: Integer;
begin
  Result := False;
  T := Trim(AHeader);
  if StartsText('class ', T) then T := Trim(Copy(T, 7, MaxInt));
  if not StartsText(AKind + ' ', T) then Exit;
  T := Trim(Copy(T, Length(AKind) + 2, MaxInt));
  // Name runs until '(' / ':' / ';'.
  P := 1;
  while (P <= Length(T)) and not CharInSet(T[P], ['(', ':', ';']) do Inc(P);
  AQualified := Trim(Copy(T, 1, P - 1));
  if AQualified = '' then Exit;
  AParams := '';
  ARetType := '';
  OpenP := 0; CloseP := 0; Depth := 0;
  for I := 1 to Length(T) do
    case T[I] of
      '(': begin if Depth = 0 then OpenP := I; Inc(Depth); end;
      ')': begin Dec(Depth); if Depth = 0 then begin CloseP := I; Break; end; end;
    end;
  if (OpenP > 0) and (CloseP > OpenP) then
    AParams := Trim(Copy(T, OpenP + 1, CloseP - OpenP - 1));
  // Return type: ':' after the params (or after the name) up to ';'.
  ColonP := 0; Depth := 0;
  for I := Max(1, CloseP + 1) to Length(T) do
    case T[I] of
      '(', '[': Inc(Depth);
      ')', ']': if Depth > 0 then Dec(Depth);
      ':': if Depth = 0 then begin ColonP := I; Break; end;
      ';': if Depth = 0 then Break;
    end;
  if ColonP > 0 then
  begin
    I := ColonP + 1;
    while (I <= Length(T)) and (T[I] <> ';') do Inc(I);
    ARetType := Trim(Copy(T, ColonP + 1, I - ColonP - 1));
  end;
  Result := True;
end;


function StripGenericArgs(const S: string): string;
var
  Depth: Integer;
begin
  Result := '';
  Depth := 0;
  for var C in S do
    if C = '<' then Inc(Depth)
    else if C = '>' then begin if Depth > 0 then Dec(Depth); end
    else if Depth = 0 then Result := Result + C;
  Result := StringReplace(Result, ' ', '', [rfReplaceAll]);
end;

function FindImplementationOfDecl(const ALines: TArray<string>; ADeclLine0: Integer): Integer;
var
  Kind, Q, P, R, Target: string;
  IsCM: Boolean;
  E: Integer;
begin
  Result := -1;
  if (ADeclLine0 < 0) or (ADeclLine0 > High(ALines)) then Exit;
  if not IsHeaderLine(Trim(StripLineComment(ALines[ADeclLine0])), Kind, IsCM) then Exit;
  if not ParseHeader(CollectHeader(ALines, ADeclLine0, E), Kind, Q, P, R) then Exit;
  // the declared name is never qualified; the implementation's is
  var Container := EnclosingContainerName(ALines, ADeclLine0);
  if Container <> '' then Target := Container + '.' + Q else Target := Q;
  Target := UpperCase(StripGenericArgs(Target));
  var From := ImplementationLineOf(ALines);
  if (From = MaxInt) or (From < 0) then Exit;
  for var I := From + 1 to High(ALines) do
  begin
    var Raw := ALines[I];
    // a free routine's implementation starts at column 0; an indented
    // header with the same plain name is a NESTED routine of another one
    if (Container = '') and (Raw <> '') and CharInSet(Raw[1], [' ', #9]) then Continue;
    var K2: string;
    var C2: Boolean;
    if not IsHeaderLine(Trim(StripLineComment(Raw)), K2, C2) then Continue;
    var Q2, P2, R2: string;
    var E2: Integer;
    if not ParseHeader(CollectHeader(ALines, I, E2), K2, Q2, P2, R2) then Continue;
    if UpperCase(StripGenericArgs(Q2)) = Target then Exit(I);
  end;
end;

function PlanDeclToImplAlign(const ALines: TArray<string>; ADeclLine0, AImplLine0: Integer;
  out ANewLines: TArray<string>): Boolean;
var
  DKind, IKind, DQ, DP, DR, IQ, IP, IR, IHeader, NewSig: string;
  DCM, ICM: Boolean;
  DE, IE: Integer;
begin
  Result := False;
  ANewLines := nil;
  if (ADeclLine0 < 0) or (ADeclLine0 > High(ALines)) or
     (AImplLine0 < 0) or (AImplLine0 > High(ALines)) then Exit;
  if not IsHeaderLine(Trim(StripLineComment(ALines[ADeclLine0])), DKind, DCM) then Exit;
  if not IsHeaderLine(Trim(StripLineComment(ALines[AImplLine0])), IKind, ICM) then Exit;
  if not ParseHeader(CollectHeader(ALines, ADeclLine0, DE), DKind, DQ, DP, DR) then Exit;
  IHeader := CollectHeader(ALines, AImplLine0, IE);
  if not ParseHeader(IHeader, IKind, IQ, IP, IR) then Exit;
  // "procedure TFoo.Bar;" without a parameter list fits ANY declaration -
  // aligning to it would throw the declaration's parameters away
  if (IP = '') and (Pos('(', IHeader) = 0) and (DP <> '') then Exit;
  var Params := ParseParamList(IP);
  var Old := ParseParamList(DP);
  // default values belong to the declaration: keep them where the
  // parameter itself is unchanged
  for var I := 0 to High(Params) do
    for var O in Old do
      if (O.DefaultText <> '') and SameText(O.Name, Params[I].Name) and
         SameText(O.TypeText, Params[I].TypeText) and
         SameText(O.Modifier, Params[I].Modifier) then
      begin
        Params[I].DefaultText := O.DefaultText;
        Break;
      end;
  // Delphi allows default values only on a TRAILING run of parameters: a
  // kept default in front of a new parameter without one would not compile
  var SeenPlain := False;
  for var I := High(Params) downto 0 do
    if Params[I].DefaultText = '' then SeenPlain := True
    else if SeenPlain then Params[I].DefaultText := '';
  NewSig := IKind + ' ' + DQ;
  if Length(Params) > 0 then NewSig := NewSig + '(' + FormatParamList(Params) + ')';
  if IR <> '' then NewSig := NewSig + ': ' + IR;
  if not TSignatureChecker.ReplaceSignature(ALines, ADeclLine0, NewSig, ANewLines) then Exit;
  // nothing to do (a stale diagnostic) is no fix
  Result := string.Join(#10, ANewLines) <> string.Join(#10, ALines);
end;

// Turns the E2003 diagnostics for a buffer into missing-identifier records
// with candidate units. Pure function of (content, diagnostics) - safe on
// ANY thread (TUnitIndex.Lookup reads an immutable snapshot).
function ExtractMissing(const AContent: string;
  const ADiags: TArray<TLspErrorDiag>): TArray<TMissingIdent>;
var
  Lines: TArray<string>;
  Res: TList<TMissingIdent>;
  Seen: TDictionary<string, Boolean>;
  ImplLine: Integer;
begin
  Result := nil;
  Lines := SplitContentLines(AContent);
  ImplLine := ImplementationLineOf(Lines);

  Res := TList<TMissingIdent>.Create;
  Seen := TDictionary<string, Boolean>.Create;
  try
    for var D in ADiags do
    begin
      if not SameText(D.Code, 'E2003') then Continue;   // undeclared identifier
      if (D.Range.Start.Line < 0) or (D.Range.Start.Line > High(Lines)) then Continue;
      // Message-first extraction (generics: message says 'TList<>', the
      // range points at/into the type arguments).
      var ECol0, ELen: Integer;
      var Ident := E2003IdentFromDiag(Lines, D, ECol0, ELen);
      if Ident = '' then Continue;
      if IdentDeclaredInFile(AContent, Ident) then Continue;   // EI false positive
      if Seen.ContainsKey(UpperCase(Ident)) then Continue;
      Seen.Add(UpperCase(Ident), True);

      var EGenericUse := IsGenericUseAt(Lines[D.Range.Start.Line], ECol0, ELen);
      var Hits := DedupeByUnitName(FilterHitsByGenericUse(
        TUnitIndex.Instance.Lookup(Ident), EGenericUse));
      if Length(Hits) = 0 then Continue;   // nothing we can add - skip

      var M: TMissingIdent;
      M.Identifier := Ident;
      M.GenericUse := EGenericUse;
      M.Line := D.Range.Start.Line;
      if M.Line < ImplLine then M.Section := usInterface else M.Section := usImplementation;
      // Stale diagnostic? Every candidate already reachable -> nothing to add.
      var Usable: TArray<TFindUnitHit> := nil;
      for var H in Hits do
        if not UnitReachableFrom(AContent, H.UnitName, M.Section) then
          Usable := Usable + [H];
      if Length(Usable) = 0 then Continue;
      Hits := Usable;
      M.Units := Hits;
      Res.Add(M);
    end;
    Result := Res.ToArray;
  finally
    Res.Free;
    Seen.Free;
  end;
end;

// ---------------------------------------------------------------------------
//  Quick-fix model + resolver
// ---------------------------------------------------------------------------
//
// One diagnostic can yield several concrete FIX ACTIONS. Providers:
//   E2003 undeclared identifier  -> add declaring unit to uses (index hit),
//                                   or "did you mean" rename (fuzzy index)
//   F2613 unit not found         -> fix the unit name in uses (fuzzy) or
//                                   remove the entry
//   E2037 declaration differs    -> align the implementation header with
//                                   the declaration (DFM-fix style merge)
//   H2443 inline not expanded    -> add the unit named in the hint to uses
// ResolveQuickFixes is a pure function of (content, diagnostics) plus the
// immutable index snapshot - safe on any thread. (TQuickFix and the public
// entry points are declared in the interface section.)

// Token at the 1-based column ACol1 of ALine; identifier chars, optionally
// including '.' (for dotted unit names). 0-based start col out.
function TokenAt(const ALine: string; ACol1: Integer; AAllowDots: Boolean;
  out AStartCol0, ALen: Integer): Boolean;

  function IsTokCh(C: Char): Boolean;
  begin
    Result := CharInSet(C, ['A'..'Z', 'a'..'z', '0'..'9', '_'])
      or (AAllowDots and (C = '.'));
  end;

var
  P, StartP, EndP: Integer;
begin
  Result := False;
  P := ACol1;
  if (P > Length(ALine)) or ((P >= 1) and not IsTokCh(ALine[P])) then
    P := ACol1 - 1;
  if (P < 1) or (P > Length(ALine)) or not IsTokCh(ALine[P]) then Exit;
  StartP := P;
  while (StartP > 1) and IsTokCh(ALine[StartP - 1]) do Dec(StartP);
  EndP := P;
  while (EndP < Length(ALine)) and IsTokCh(ALine[EndP + 1]) do Inc(EndP);
  // Trim stray dots at the edges and reject number literals.
  while (StartP <= EndP) and (ALine[StartP] = '.') do Inc(StartP);
  while (EndP >= StartP) and (ALine[EndP] = '.') do Dec(EndP);
  if (EndP < StartP) or CharInSet(ALine[StartP], ['0'..'9']) then Exit;
  AStartCol0 := StartP - 1;
  ALen := EndP - StartP + 1;
  Result := True;
end;

// First '...'-quoted token of a (localized) diagnostic message - for H2443
// that is the inline function's name (the marker anchor).
function FirstQuoted(const S: string): string;
var
  I, StartQ: Integer;
begin
  Result := '';
  StartQ := 0;
  for I := 1 to Length(S) do
    if S[I] = '''' then
    begin
      if StartQ = 0 then
        StartQ := I
      else
      begin
        Result := Copy(S, StartQ + 1, I - StartQ - 1);
        Exit;
      end;
    end;
end;

// Last '...'-quoted token of a (localized) diagnostic message - for H2443
// that is the unit name ("... because unit 'System.Math' is not ...").
function LastQuoted(const S: string): string;
var
  I, EndQ: Integer;
begin
  Result := '';
  EndQ := 0;
  for I := Length(S) downto 1 do
    if S[I] = '''' then
    begin
      if EndQ = 0 then
        EndQ := I
      else
      begin
        Result := Copy(S, I + 1, EndQ - I - 1);
        Exit;
      end;
    end;
end;

function LooksLikeUnitName(const S: string): Boolean;
var
  I: Integer;
begin
  Result := False;
  if (S = '') or CharInSet(S[1], ['0'..'9', '.']) then Exit;
  for I := 1 to Length(S) do
    if not CharInSet(S[I], ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) then Exit;
  Result := S[Length(S)] <> '.';
end;

function IdentDeclaredInFile(const AContent, AIdent: string): Boolean;
var
  Lines: TArray<string>;
  Raw, L, U, UIdent: string;
  P, AfterIdx, K: Integer;
begin
  Result := False;
  if (AContent = '') or (AIdent = '') then Exit;
  UIdent := UpperCase(AIdent);
  Lines := AContent.Replace(#13#10, #10).Replace(#13, #10).Split([#10]);
  for Raw in Lines do
  begin
    L := Trim(Raw);
    if (L = '') or L.StartsWith('//') then Continue;
    P := Pos('//', L);
    if P > 0 then L := TrimRight(Copy(L, 1, P - 1));
    U := UpperCase(L);
    P := Pos(UIdent, U);
    while P > 0 do
    begin
      AfterIdx := P + Length(UIdent);
      // whole word?
      if ((P = 1) or not CharInSet(U[P - 1], ['A'..'Z', '0'..'9', '_']))
        and ((AfterIdx > Length(U)) or not CharInSet(U[AfterIdx], ['A'..'Z', '0'..'9', '_'])) then
      begin
        // 'X : Typ' (not 'X :=') - parameter, var, field.
        K := AfterIdx;
        while (K <= Length(U)) and CharInSet(U[K], [' ', #9]) do Inc(K);
        if (K <= Length(U)) and (U[K] = ':')
          and ((K = Length(U)) or (U[K + 1] <> '=')) then
          Exit(True);
        // 'var X' / 'const X' / 'out X' immediately before (covers
        // 'for var X in ...' and untyped inline vars).
        K := P - 1;
        while (K >= 1) and CharInSet(U[K], [' ', #9]) do Dec(K);
        for var W in ['VAR', 'CONST', 'OUT'] do
          if (K >= Length(W)) and (Copy(U, K - Length(W) + 1, Length(W)) = W)
            and ((K - Length(W) = 0) or not CharInSet(U[K - Length(W)], ['A'..'Z', '0'..'9', '_'])) then
            Exit(True);
      end;
      P := PosEx(UIdent, U, P + 1);
    end;
  end;
end;

function IsGenericUseAt(const ALine: string; ACol0, ALen: Integer): Boolean;
var
  P: Integer;
begin
  P := ACol0 + ALen + 1;   // 1-based char after the token
  while (P <= Length(ALine)) and CharInSet(ALine[P], [' ', #9]) do
    Inc(P);
  Result := (P <= Length(ALine)) and (ALine[P] = '<');
end;

function FilterHitsByGenericUse(const AHits: TArray<TFindUnitHit>;
  AGenericUse: Boolean): TArray<TFindUnitHit>;
var
  HasMatchingForm: Boolean;
  H: TFindUnitHit;
begin
  HasMatchingForm := False;
  for H in AHits do
    if H.IsGeneric = AGenericUse then
    begin
      HasMatchingForm := True;
      Break;
    end;
  if not HasMatchingForm then Exit(AHits);
  Result := nil;
  for H in AHits do
    if H.IsGeneric = AGenericUse then
      Result := Result + [H];
end;

function E2003IdentFromDiag(const ALines: TArray<string>;
  const D: TLspErrorDiag; out ACol0, ALen: Integer): string;
var
  LnTxt, TokTxt: string;
  P, LtP, TCol0, TLen: Integer;
begin
  Result := '';
  ACol0 := 0; ALen := 0;
  if (D.Range.Start.Line < 0) or (D.Range.Start.Line > High(ALines)) then Exit;
  LnTxt := ALines[D.Range.Start.Line];

  // Quoted name from the message; everything from '<' on is the generic
  // arity marker ("TList<>", "TDictionary<,>").
  Result := FirstQuoted(D.Message);
  LtP := Pos('<', Result);
  if LtP > 0 then Result := Copy(Result, 1, LtP - 1);
  if not IsIdentifier(Result) then Result := '';

  TokTxt := '';
  if TokenAt(LnTxt, D.Range.Start.Character + 1, False, TCol0, TLen) then
    TokTxt := Copy(LnTxt, TCol0 + 1, TLen);

  if Result = '' then
  begin
    // No usable quote - the range token is all we have.
    Result := TokTxt;
    ACol0 := TCol0;
    ALen := TLen;
    Exit;
  end;
  if SameText(TokTxt, Result) then
  begin
    ACol0 := TCol0;
    ALen := TLen;
    Exit;
  end;
  // Range and message disagree (generics): anchor at the first whole-word
  // occurrence of the reported name on the line.
  ALen := Length(Result);
  ACol0 := D.Range.Start.Character;   // last resort for the markers
  P := 1;
  while P <= Length(LnTxt) - ALen + 1 do
  begin
    P := PosEx(UpperCase(Result), UpperCase(LnTxt), P);
    if P = 0 then Break;
    if ((P = 1) or not CharInSet(LnTxt[P - 1], ['A'..'Z', 'a'..'z', '0'..'9', '_']))
       and ((P + ALen > Length(LnTxt))
         or not CharInSet(LnTxt[P + ALen], ['A'..'Z', 'a'..'z', '0'..'9', '_'])) then
    begin
      ACol0 := P - 1;
      Exit;
    end;
    Inc(P);
  end;
  // The reported name is NOT on the diagnosed line. DelphiLSP / Error
  // Insight lag one edit behind: when the user deletes the offending
  // line, the old E2003 gets re-published for the NEW buffer - keyed to
  // the new hash it then sticks for good ("the fix stays although I
  // removed the line"). A diagnostic whose identifier no longer occurs
  // ANYWHERE in the content cannot be acted on - treat it as stale.
  for var LI := 0 to High(ALines) do
  begin
    P := 1;
    while P <= Length(ALines[LI]) - ALen + 1 do
    begin
      P := PosEx(UpperCase(Result), UpperCase(ALines[LI]), P);
      if P = 0 then Break;
      if ((P = 1) or not CharInSet(ALines[LI][P - 1], ['A'..'Z', 'a'..'z', '0'..'9', '_']))
         and ((P + ALen > Length(ALines[LI]))
           or not CharInSet(ALines[LI][P + ALen], ['A'..'Z', 'a'..'z', '0'..'9', '_'])) then
        Exit;   // still used somewhere - keep the fix (anchor stays rough)
      Inc(P);
    end;
  end;
  Result := '';
  ACol0 := 0;
  ALen := 0;
end;

threadvar
  GResolveNote: string;

function LastResolveNote: string;
begin
  Result := GResolveNote;
end;

// Records why a diagnostic produced no fix (status window).
procedure Decline(const ACode, AIdent, AWhy: string);
var
  S: string;
begin
  S := ACode;
  if AIdent <> '' then S := S + ' "' + AIdent + '"';
  S := S + ': ' + AWhy;
  if GResolveNote = '' then GResolveNote := S
  else if Length(GResolveNote) < 300 then GResolveNote := GResolveNote + '; ' + S;
end;

// ---------------------------------------------------------------------------
//  E2003 on an assignment target: declare the variable
// ---------------------------------------------------------------------------

function DvStripComment(const S: string): string;
var
  P: Integer;
begin
  Result := S;
  P := Pos('//', Result);
  if P > 0 then Result := Copy(Result, 1, P - 1);
end;

function GenericUseTokens(const ALine: string; out ACols: TArray<Integer>): TArray<string>;
var
  I, J, K, N: Integer;
begin
  Result := nil;
  ACols := nil;
  I := 1;
  while I <= Length(ALine) do
  begin
    if ALine[I] = '''' then
    begin
      Inc(I);
      while (I <= Length(ALine)) and (ALine[I] <> '''') do Inc(I);
      Inc(I);
      Continue;
    end;
    if (ALine[I] = '/') and (I < Length(ALine)) and (ALine[I + 1] = '/') then Break;
    if ALine[I] = '{' then Break;
    if CharInSet(ALine[I], ['A'..'Z', 'a'..'z', '_']) then
    begin
      J := I;
      while (J <= Length(ALine)) and CharInSet(ALine[J], ['A'..'Z', 'a'..'z', '0'..'9', '_']) do
        Inc(J);
      K := J;
      while (K <= Length(ALine)) and CharInSet(ALine[K], [' ', #9]) do Inc(K);
      // "Name<" followed by a type argument, ',' or '>' - and not qualified:
      // "Generics.Collections.TList<" names its unit already
      if (K <= Length(ALine)) and (ALine[K] = '<') and ((I = 1) or (ALine[I - 1] <> '.')) then
      begin
        N := K + 1;
        while (N <= Length(ALine)) and CharInSet(ALine[N], [' ', #9]) do Inc(N);
        if (N <= Length(ALine)) and CharInSet(ALine[N], ['A'..'Z', 'a'..'z', '_', ',', '>']) then
        begin
          Result := Result + [Copy(ALine, I, J - I)];
          ACols := ACols + [I - 1];
        end;
      end;
      I := J;
      Continue;
    end;
    Inc(I);
  end;
end;

function InferAssignedType(const ARhs: string): string;
var
  S, U, Member, T: string;
  I, Depth, LastDot, Dummy: Integer;
  D64: Int64;
begin
  Result := '';
  S := Trim(ARhs);
  if (S <> '') and (S[1] <> '''') then S := Trim(DvStripComment(S));
  if S.EndsWith(';') then S := Trim(Copy(S, 1, Length(S) - 1));
  if S = '' then Exit;
  U := UpperCase(S);
  if (U = 'TRUE') or (U = 'FALSE') then Exit('Boolean');
  if S[1] = '''' then Exit('string');
  if TryStrToInt(S, Dummy) then Exit('Integer');
  if TryStrToInt64(S, D64) then Exit('Int64');
  if CharInSet(S[1], ['0'..'9']) then
  begin
    var FS := TFormatSettings.Invariant;
    var Dbl: Double;
    if TryStrToFloat(S, Dbl, FS) then Exit('Double');
    Exit;
  end;
  // constructor call: "<type>.Create...", the type possibly generic
  // ("TDictionary<string, TList<Integer>>") or qualified
  Depth := 0;
  LastDot := 0;
  for I := 1 to Length(S) do
  begin
    case S[I] of
      '<': Inc(Depth);
      '>': Dec(Depth);
      '.': if Depth = 0 then LastDot := I;
    end;
    if S[I] = '(' then Break;
  end;
  if LastDot <= 1 then Exit;
  Member := Copy(S, LastDot + 1, MaxInt);
  I := Pos('(', Member);
  if I > 0 then Member := Copy(Member, 1, I - 1);
  Member := Trim(Member);
  // While TYPING the call is not complete yet: "TList<Integer>." or
  // "TStringList.Cre" (tester screenshot) - accepted as well, but then the
  // left part must LOOK like a type (generic arguments or the TXxx naming
  // convention), or "FList." would turn a variable into a type.
  var Partial := not StartsText('Create', Member);
  if Partial and not StartsText(Member, 'Create') then Exit;
  for I := 1 to Length(Member) do
    if not CharInSet(Member[I], ['A'..'Z', 'a'..'z', '0'..'9', '_']) then Exit;
  T := Trim(Copy(S, 1, LastDot - 1));
  if (T = '') or not CharInSet(T[1], ['A'..'Z', 'a'..'z', '_']) then Exit;
  Depth := 0;
  for I := 1 to Length(T) do
  begin
    if not CharInSet(T[I], ['A'..'Z', 'a'..'z', '0'..'9', '_', '.', '<', '>', ',', ' ']) then Exit;
    if T[I] = '<' then Inc(Depth);
    if T[I] = '>' then Dec(Depth);
    if Depth < 0 then Exit;
  end;
  if Depth <> 0 then Exit;
  if Partial then
  begin
    var Last := T;
    var LtP := Pos('<', Last);
    if LtP > 0 then Last := Copy(Last, 1, LtP - 1);
    Last := Trim(Last);
    var DotP := LastDelimiter('.', Last);
    if DotP > 0 then Last := Copy(Last, DotP + 1, MaxInt);
    if not ((LtP > 0) or ((Length(Last) >= 2) and (Last[1] = 'T')
      and CharInSet(Last[2], ['A'..'Z']))) then Exit;
  end;
  Result := T;
end;

// Same as PlanLocalDecl, but the declaration part may be a CLOSURE's own
// (AScopeFirst0 = its header line, -1 = the enclosing routine).
function PlanLocalDeclIn(const ALines: TArray<string>; AUseLine0: Integer;
  AScopeFirst0: Integer; const AKeyword, ABody: string;
  out AInsertLine0: Integer; out AText: string): Boolean; forward;

function InferAssignedTypeIn(const AContent: string;
  const ALines, AMasked: TArray<string>; AUseLine0: Integer;
  const ARhs: string): string;
var
  Name, T, Kind, Hdr, Q, Pr, Rt: string;
  IsCls: Boolean;
  P, E, First, Last: Integer;

  // Result type of the routine header starting at ALine0, or ''.
  function RetTypeAt(ALine0: Integer): string;
  var
    K, H, QQ, PP, RR: string;
    Cls: Boolean;
    Fin: Integer;
  begin
    Result := '';
    if (ALine0 < 0) or (ALine0 > High(ALines)) then Exit;
    if not IsHeaderLine(Trim(ALines[ALine0]), K, Cls) then Exit;
    if not SameText(K, 'function') then Exit;   // only a function has one
    H := CollectHeader(ALines, ALine0, Fin);
    if H = '' then Exit;
    if not ParseHeader(H, K, QQ, PP, RR) then Exit;
    Result := Trim(RR);
  end;

begin
  Result := InferAssignedType(ARhs);
  if Result <> '' then Exit;
  T := Trim(ARhs);
  while T.EndsWith(';') do T := Trim(Copy(T, 1, Length(T) - 1));
  if T = '' then Exit;

  // "GetCardInfo(CardNode)" -> the name before the bracket; a bare
  // identifier is the whole right-hand side. A QUALIFIED one is left
  // alone: deciding what "Foo.Bar(...)" returns needs Foo's type, which
  // is a different question (and a wrong type does not compile).
  P := Pos('(', T);
  if P > 0 then Name := Trim(Copy(T, 1, P - 1)) else Name := T;
  if (Name = '') or not IsIdentifier(Name) then Exit;

  // A BARE identifier is deliberately not answered. DeclaredTypeOfIdentifier
  // exists for member resolution, where a wrong answer merely fails to
  // resolve - here it would be written into a declaration. MEASURED on the
  // fixture of this round: for "CardNode" it answers 'Json', because the
  // routine around the line is the OUTER one (the closure's var section is
  // not its) and the fallback then reads "CardNode := Json.AsArray.O[0]"
  // as a type. "Card: Json;" does not compile.
  if P = 0 then Exit;

  // A member of the type the call stands in...
  if FindEnclosingRoutineRangeIn(ALines, AUseLine0, First, Last) then
  begin
    Q := OwnerTypeOfImplHeader(ALines[First]);
    if Q <> '' then
      for var L in FindMemberDeclarationLines(AContent, Q, Name) do
      begin
        Result := RetTypeAt(L);
        if Result <> '' then Exit;
      end;
  end;

  // ...or a routine of the unit itself. Only an UNINDENTED header counts:
  // a member of some other class would be a guess, and this answer ends
  // up in a declaration that has to compile.
  for var L := 0 to High(ALines) do
  begin
    if (ALines[L] = '') or CharInSet(ALines[L][1], [' ', #9]) then Continue;
    if not IsHeaderLine(ALines[L], Kind, IsCls) then Continue;
    Hdr := CollectHeader(ALines, L, E);
    if (Hdr = '') or not ParseHeader(Hdr, Kind, Q, Pr, Rt) then Continue;
    if Pos('.', Q) > 0 then Continue;        // a method implementation
    if not SameText(Trim(Q), Name) then Continue;
    Rt := Trim(Rt);
    if Rt <> '' then Exit(Rt);
  end;
end;

function LocalDeclScopeLine(const ALines: TArray<string>;
  AUseLine0: Integer): Integer;
var
  First, Last, Hdr1: Integer;
begin
  Result := -1;
  if not FindEnclosingRoutineRangeIn(ALines, AUseLine0, First, Last) then Exit;
  if EnclosingAnonymousBodyLine(ALines, First + 1, AUseLine0 + 1, Hdr1) > 0 then
    if (Hdr1 > 0) and (Hdr1 - 1 > First) then Result := Hdr1 - 1;
end;

function PlanLocalVarDecl(const ALines: TArray<string>; AUseLine0: Integer;
  const AIdent, AType: string; out AInsertLine0: Integer;
  out AText: string): Boolean;
begin
  Result := PlanLocalVarDecl(ALines, AUseLine0, -1, AIdent, AType,
    AInsertLine0, AText);
end;

function PlanLocalVarDecl(const ALines: TArray<string>; AUseLine0: Integer;
  AScopeFirst0: Integer; const AIdent, AType: string;
  out AInsertLine0: Integer; out AText: string): Boolean;
begin
  Result := False;
  AInsertLine0 := -1;
  AText := '';
  if (AIdent = '') or (AType = '') then Exit;
  Result := PlanLocalDeclIn(ALines, AUseLine0, AScopeFirst0, 'var',
    AIdent + ': ' + AType, AInsertLine0, AText);
end;

function PlanLocalDecl(const ALines: TArray<string>; AUseLine0: Integer;
  const AKeyword, ABody: string; out AInsertLine0: Integer;
  out AText: string): Boolean;
begin
  Result := PlanLocalDeclIn(ALines, AUseLine0, -1, AKeyword, ABody,
    AInsertLine0, AText);
end;

function PlanLocalDeclIn(const ALines: TArray<string>; AUseLine0: Integer;
  AScopeFirst0: Integer; const AKeyword, ABody: string;
  out AInsertLine0: Integer; out AText: string): Boolean;
var
  First, Last, HdrEnd, BeginLine, Bal, I: Integer;
  T, U, Indent, LastSect, Want: string;
begin
  Result := False;
  AInsertLine0 := -1;
  AText := '';
  if (AKeyword = '') or (Trim(ABody) = '') then Exit;
  Want := UpperCase(AKeyword);
  if (AUseLine0 < 0) or (AUseLine0 > High(ALines)) then Exit;
  if not FindEnclosingRoutineRangeIn(ALines, AUseLine0, First, Last) then Exit;
  // An ANONYMOUS method has its own declaration part, and that is where
  // its locals belong: the enclosing routine's var section would be
  // CAPTURED, i.e. one variable for every invocation of the closure
  // (audit #41, H13 found that shape in the with-rewriter). The caller
  // passes the closure's header line; -1 means the routine itself.
  if (AScopeFirst0 >= 0) and (AScopeFirst0 > First) and (AScopeFirst0 <= AUseLine0) then
    First := AScopeFirst0;
  // the header may wrap its parameter list - a "var X: Integer" parameter
  // line must not read as the routine's var section
  HdrEnd := First;
  Bal := 0;
  for I := First to Min(Last, First + 30) do
  begin
    T := DvStripComment(ALines[I]);
    Inc(Bal, T.CountChar('(') - T.CountChar(')'));
    if (Bal <= 0) and (Pos(';', T) > 0) then
    begin
      HdrEnd := I;
      Break;
    end;
  end;
  BeginLine := -1;
  LastSect := '';   // the keyword of the section standing closest to 'begin'
  I := HdrEnd + 1;
  while I <= Min(Last, AUseLine0) do
  begin
    T := Trim(DvStripComment(ALines[I]));
    U := UpperCase(T);
    if U = 'BEGIN' then
    begin
      BeginLine := I;
      Break;
    end;
    // A NESTED routine before the body is SKIPPED WHOLE - its own sections
    // and its 'begin' are not ours. Until 1.28.1 this refused outright, so
    // a routine with nested routines could not take a local declaration at
    // all (user 2026-10-16, KimSendMail). A bodyless one (a nested forward)
    // is only a line to step over.
    var K: string;
    var CM: Boolean;
    if IsHeaderLine(T, K, CM) then
    begin
      var NF, NL: Integer;
      if FindEnclosingRoutineRangeIn(ALines, I, NF, NL) and (NL > I) then
        I := NL;
      // A declaration part may hold sections in any order, so what follows
      // the nested routine is a NEW section - whatever stood before it has
      // been closed by that declaration.
      LastSect := '';
    end
    else if (U = 'VAR') or U.StartsWith('VAR ') then LastSect := 'VAR'
    else if (U = 'CONST') or U.StartsWith('CONST ') then LastSect := 'CONST'
    else if (U = 'TYPE') or U.StartsWith('TYPE ') then LastSect := 'TYPE'
    else if (U = 'LABEL') or U.StartsWith('LABEL ') then LastSect := 'LABEL';
    Inc(I);
  end;
  if (BeginLine < 0) or (BeginLine >= AUseLine0) then Exit;
  Indent := Copy(ALines[BeginLine], 1,
    Length(ALines[BeginLine]) - Length(TrimLeft(ALines[BeginLine])));
  if LastSect = Want then
    AText := Indent + '  ' + Trim(ABody) + ';' + sLineBreak
  else
    AText := Indent + LowerCase(AKeyword) + sLineBreak +
      Indent + '  ' + Trim(ABody) + ';' + sLineBreak;
  AInsertLine0 := BeginLine;
  Result := True;
end;


function ResolveQuickFixes(const AContent: string;
  const ADiags: TArray<TLspErrorDiag>): TArray<TQuickFix>;
var
  Lines: TArray<string>;
  ImplLine: Integer;
  Res: TList<TQuickFix>;
  Seen: TDictionary<string, Boolean>;
  FuzzyCache: TDictionary<string, TArray<TFindUnitHit>>;
  Snap: IUnitSnapshot;
  MaskedCache: TArray<string>;

  // Comments AND strings blanked, positions kept. Built once per call -
  // a provider that scans for an identifier must not count one inside a
  // string literal (that is what cost the declare-variable fix the whole
  // report of 2026-11-03).
  function MaskedLines: TArray<string>;
  begin
    if (Length(MaskedCache) = 0) and (Length(Lines) > 0) then
      MaskedCache := MaskCommentsAndStrings(Lines);
    Result := MaskedCache;
  end;

  function SectionFor(ALine0: Integer): TUsesSection;
  begin
    if ALine0 < ImplLine then Result := usInterface else Result := usImplementation;
  end;

  function DiagToken(const D: TLspErrorDiag; AAllowDots: Boolean;
    out ACol0, ALen: Integer; out AText: string): Boolean;
  var
    LnTxt: string;
  begin
    Result := False;
    if (D.Range.Start.Line < 0) or (D.Range.Start.Line > High(Lines)) then Exit;
    LnTxt := Lines[D.Range.Start.Line];
    Result := TokenAt(LnTxt, D.Range.Start.Character + 1, AAllowDots, ACol0, ALen);
    if Result then
      AText := Copy(LnTxt, ACol0 + 1, ALen);
  end;

  // E2003 for an identifier ASSIGNED TO as a statement of its own
  // ("Test := TList<Integer>.Create;") is almost always a variable that
  // was not declared yet - "add unit" makes no sense there (user report).
  // Offered FIRST: a local variable with the type read off the right-hand
  // side (constructor call or literal) and the inline "var X := ...",
  // which needs no type. The type's unit is added along when exactly one
  // unit declares it and it is not reachable yet.
  // E2029 "'(' expected but '>' found" (tester screenshot, line
  // "var Test := TList<Integer>."): with an UNKNOWN generic type Error
  // Insight never reports E2003 - "TList<Integer>" parses as
  // "TList < Integer >" and fails at the '>'. So every E2029 line is
  // searched for generic uses whose GENERIC declaration lives in a unit
  // that is not reachable yet; a reachable one means the error is
  // something else and nothing is offered.
  procedure AddGenericUnit(const D: TLspErrorDiag);
  var
    Cols: TArray<Integer>;
    Names: TArray<string>;
    F: TQuickFix;
  begin
    if (Snap = nil) or (D.Range.Start.Line < 0) or (D.Range.Start.Line > High(Lines)) then Exit;
    Names := GenericUseTokens(Lines[D.Range.Start.Line], Cols);
    for var I := 0 to High(Names) do
    begin
      var Key := 'I|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Names[I]);
      if Seen.ContainsKey(Key) then Continue;
      if IdentDeclaredInFile(AContent, Names[I]) then Continue;
      var Gen: TArray<TFindUnitHit> := nil;
      for var H in Snap.Lookup(Names[I]) do
        if H.IsGeneric then Gen := Gen + [H];
      Gen := DedupeByUnitName(Gen);
      if Length(Gen) = 0 then Continue;
      var Sect := SectionFor(D.Range.Start.Line);
      var Visible := False;
      var Usable: TArray<TFindUnitHit> := nil;
      for var H in Gen do
        if UnitReachableFrom(AContent, H.UnitName, Sect) then
          Visible := True
        else
          Usable := Usable + [H];
      if Visible or (Length(Usable) = 0) then Continue;
      Seen.Add(Key, True);
      F := Default(TQuickFix);
      F.Kind := qfAddUnit;
      F.Line := D.Range.Start.Line;
      F.Col := Cols[I];
      F.TokenLen := Length(Names[I]);
      F.Identifier := Names[I] + '<>';
      F.Caption := Format('Add unit for "%s"', [F.Identifier]);
      F.Section := Sect;
      for var H in Usable do
        F.UnitNames := F.UnitNames + [H.UnitName];
      Res.Add(F);
    end;
  end;

  function AddDeclareVar(ALine0, ACol0, ALen: Integer; const AIdent: string): Boolean;

    function HasWord(const S: string): Boolean;
    var
      P, E: Integer;
      US, UI: string;
    begin
      Result := False;
      US := UpperCase(S);
      UI := UpperCase(AIdent);
      P := Pos(UI, US);
      while P > 0 do
      begin
        E := P + Length(UI);
        if ((P = 1) or not CharInSet(US[P - 1], ['A'..'Z', '0'..'9', '_', '.']))
          and ((E > Length(US)) or not CharInSet(US[E], ['A'..'Z', '0'..'9', '_'])) then
          Exit(True);
        P := PosEx(UI, US, P + 1);
      end;
    end;

  var
    S, Rest, TypeText, FollowUp, DeclText: string;
    F: TQuickFix;
    First, Last, InsLine: Integer;
  begin
    Result := False;
    if (ALine0 < 0) or (ALine0 > High(Lines)) then Exit;
    S := Lines[ALine0];
    if Trim(Copy(S, 1, ACol0)) <> '' then Exit;              // must START the statement
    Rest := TrimLeft(Copy(S, ACol0 + ALen + 1, MaxInt));
    if not Rest.StartsWith(':=') then Exit;
    if not FindEnclosingRoutineRange(AContent, ALine0, First, Last) then Exit;
    // INSIDE AN ANONYMOUS METHOD the enclosing ROUTINE is the outer one,
    // and its scope is not the one that matters here: its locals are
    // captured, so a declaration put there is shared by every invocation
    // of the closure (audit #41, H13 found the same shape in the
    // with-rewriter). The anonymous body's own BEGIN is where this
    // identifier's scope starts.
    var ScopeLine := LocalDeclScopeLine(Lines, ALine0);
    var ScopeFirst := First;
    if ScopeLine >= 0 then ScopeFirst := ScopeLine;
    // The TYPE is what makes a normal local variable possible at all, and
    // what lets the inline form carry one ("var Card: T := ..."), which
    // is what the user asked for after 2.17.2: a bare "var Card := ..."
    // has the drawbacks of inferred inline variables. InferAssignedTypeIn
    // also reads the unit's own declarations - a call's result type, the
    // declared type of a plain identifier.
    TypeText := InferAssignedTypeIn(AContent, Lines, MaskedLines, ALine0,
      Copy(Rest, 3, MaxInt));
    var Sect := SectionFor(ALine0);

    FollowUp := '';
    if (TypeText <> '') and (Snap <> nil) then
    begin
      var Base := TypeText;
      var LtP := Pos('<', Base);
      var IsGen := LtP > 0;
      if IsGen then Base := Copy(Base, 1, LtP - 1);
      Base := Trim(Base);
      var DotP := LastDelimiter('.', Base);
      if DotP > 0 then Base := Copy(Base, DotP + 1, MaxInt);
      var BuiltIn := SameText(Base, 'string') or SameText(Base, 'Integer')
        or SameText(Base, 'Int64') or SameText(Base, 'Double') or SameText(Base, 'Boolean');
      if not BuiltIn then
      begin
        var Hits := DedupeByUnitName(FilterHitsByGenericUse(Snap.Lookup(Base), IsGen));
        var Reachable := False;
        for var H in Hits do
          if UnitReachableFrom(AContent, H.UnitName, Sect) then
          begin
            Reachable := True;
            Break;
          end;
        if (not Reachable) and (Length(Hits) = 1) then
          FollowUp := Hits[0].UnitName;
      end;
    end;

    if (TypeText <> '')
      and PlanLocalVarDecl(Lines, ALine0, ScopeLine, AIdent, TypeText,
            InsLine, DeclText) then
    begin
      F := Default(TQuickFix);
      F.Kind := qfDeclareVar;
      F.Line := ALine0;
      F.Col := ACol0;
      F.TokenLen := ALen;
      F.Identifier := AIdent;
      F.NewText := TypeText;
      F.Section := Sect;
      F.FollowUpUnit := FollowUp;
      F.Caption := Format('Declare local variable "%s: %s"', [AIdent, TypeText]);
      if FollowUp <> '' then
        F.Caption := F.Caption + Format('  (+ uses %s)', [FollowUp]);
      Res.Add(F);
      Result := True;
    end;

    // inline form: only at the FIRST use inside the SCOPE, and never as
    // the lone statement of a then/do/else ("if A then var X := 1;" does
    // not compile).
    // THE SCAN RUNS OVER THE MASKED TEXT: an occurrence inside a STRING
    // is no use of the identifier. "ALogText := '..., filter by card type
    // = ' + ..." earlier in the method counted as a first use of "Card"
    // and left the user with nothing but "Add unit for Card" (user
    // screenshot, 2026-11-03).
    var Mask := MaskedLines;
    for var I := ScopeFirst to ALine0 - 1 do
      if (I >= 0) and (I <= High(Mask)) and HasWord(Mask[I]) then Exit;
    for var I := ALine0 - 1 downto ScopeFirst do
    begin
      var P := UpperCase(Trim(DvStripComment(Lines[I])));
      if P = '' then Continue;
      if (P = 'THEN') or P.EndsWith(' THEN') or (P = 'DO') or P.EndsWith(' DO')
        or (P = 'ELSE') or P.EndsWith(' ELSE') then Exit;
      Break;
    end;
    F := Default(TQuickFix);
    F.Kind := qfDeclareInlineVar;
    F.Line := ALine0;
    F.Col := ACol0;
    F.TokenLen := ALen;
    F.Identifier := AIdent;
    F.NewText := TypeText;
    F.Section := Sect;
    F.FollowUpUnit := FollowUp;
    if TypeText <> '' then
      F.Caption := Format('Declare inline variable "var %s: %s := ..."',
        [AIdent, TypeText])
    else
      F.Caption := Format('Declare inline variable "var %s := ..."', [AIdent]);
    if FollowUp <> '' then
      F.Caption := F.Caption + Format('  (+ uses %s)', [FollowUp]);
    Res.Add(F);
    Result := True;
  end;

  procedure AddE2003(const D: TLspErrorDiag);
  var
    Col0, Len, MaxDist: Integer;
    Ident: string;
    Hits, Cands: TArray<TFindUnitHit>;
    F: TQuickFix;
  begin
    // Message-first extraction: for "TList<Integer>" the compiler reports
    // 'TList<>' but the range points at/into the type arguments, so the
    // token there would be 'Integer' (or a type parameter T).
    Ident := E2003IdentFromDiag(Lines, D, Col0, Len);
    if Ident = '' then
    begin
      Decline('E2003', '', 'identifier not found in the buffer (stale diagnostic)');
      Exit;
    end;
    // Error-Insight false positive / lag: the identifier IS declared in
    // this very file (typical: an anonymous-method parameter) - neither
    // add-unit nor did-you-mean applies.
    if IdentDeclaredInFile(AContent, Ident) then
    begin
      Decline('E2003', Ident, 'declared in this file - Error Insight false positive');
      Exit;
    end;
    // Semantic dedup: both diagnostic sources report one E2003 per
    // OCCURRENCE, so the same identifier twice on a line would otherwise
    // produce identical fixes. One fix per (identifier, line).
    if Seen.ContainsKey('I|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident)) then Exit;
    Seen.Add('I|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident), True);
    // An assignment target that can be declared here: "add unit" (some
    // unit declares an enum member / const of that name - tester got
    // "Add Winapi.Networking.NetworkOperators" for Test) and "did you
    // mean" (index identifiers, not locals) only get in the way.
    if AddDeclareVar(D.Range.Start.Line, Col0, Len, Ident) then Exit;

    if Snap = nil then
    begin
      Decline('E2003', Ident, 'identifier index not ready yet');
      Exit;
    end;
    // "TList<Integer>" must not offer System.Classes' non-generic TList
    // (and a bare "TList" not the generic one). Filter BEFORE the unit
    // dedupe so per-declaration genericity flags are still intact.
    var GenericUse := (D.Range.Start.Line >= 0)
      and (D.Range.Start.Line <= High(Lines))
      and IsGenericUseAt(Lines[D.Range.Start.Line], Col0, Len);
    Hits := DedupeByUnitName(FilterHitsByGenericUse(Snap.Lookup(Ident), GenericUse));
    var Sect := SectionFor(D.Range.Start.Line);
    if Length(Hits) > 0 then
    begin
      // STALE-DIAGNOSTIC GUARD (same as H2443): when every candidate unit
      // is already reachable from this section, the identifier resolves
      // and the E2003 is a leftover from a previous buffer state - offer
      // nothing (otherwise the fix stuck for good on an untouched buffer).
      var Usable: TArray<TFindUnitHit> := nil;
      for var H in Hits do
        if not UnitReachableFrom(AContent, H.UnitName, Sect) then
          Usable := Usable + [H];
      if Length(Usable) = 0 then
      begin
        Decline('E2003', Ident,
          'every candidate unit is already reachable (stale diagnostic)');
        Exit;
      end;
      Hits := Usable;
      // Display form: "TList<>" makes clear the GENERIC variant is meant.
      var Disp := Ident;
      if GenericUse then Disp := Disp + '<>';
      F := Default(TQuickFix);
      F.Kind := qfAddUnit;
      F.Line := D.Range.Start.Line;
      F.Col := Col0;           // for the editor line markers
      F.TokenLen := Len;
      F.Identifier := Disp;
      F.Caption := Format('Add unit for "%s"', [Disp]);
      F.Section := Sect;
      for var H in Hits do
        F.UnitNames := F.UnitNames + [H.UnitName];
      Res.Add(F);
      Exit;
    end;

    // Unknown everywhere -> "did you mean" via fuzzy index scan.
    if Length(Ident) < 4 then
    begin
      Decline('E2003', Ident, 'no unit declares it, too short for a "did you mean"');
      Exit;
    end;
    if not FuzzyCache.TryGetValue(UpperCase(Ident), Cands) then
    begin
      if Length(Ident) <= 5 then MaxDist := 1 else MaxDist := 2;
      Cands := Snap.FuzzyIdentifiers(Ident, MaxDist, 3);
      FuzzyCache.Add(UpperCase(Ident), Cands);
    end;
    if Length(Cands) = 0 then
      Decline('E2003', Ident,
        'no unit declares it and no similar identifier exists - nothing to offer');
    for var C in Cands do
    begin
      F := Default(TQuickFix);
      F.Kind := qfRenameIdent;
      F.Line := D.Range.Start.Line;
      F.Col := Col0;
      F.TokenLen := Len;
      F.NewText := C.Identifier;
      F.Caption := Format('Did you mean "%s"?', [C.Identifier]);
      F.Section := SectionFor(F.Line);
      // If no declaring unit of the corrected identifier is reachable yet,
      // plan to add the best one right after the rename.
      var CandHits := DedupeByUnitName(Snap.Lookup(C.Identifier));
      var Reachable := False;
      for var H in CandHits do
        if UnitInUsesText(AContent, H.UnitName) then
        begin
          Reachable := True;
          Break;
        end;
      if (not Reachable) and (Length(CandHits) > 0) then
        F.FollowUpUnit := CandHits[0].UnitName;
      Res.Add(F);
    end;
  end;

  procedure AddF2613(const D: TLspErrorDiag);
  var
    Col0, Len: Integer;
    UnitName, LnTxt, Entry: string;
    F: TQuickFix;
  begin
    if not DiagToken(D, True, Col0, Len, UnitName) then Exit;
    if Seen.ContainsKey('U|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(UnitName)) then Exit;
    Seen.Add('U|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(UnitName), True);

    // The clause entry may be syntactically BROKEN ('PP.;' - trailing dot):
    // TokenAt trims edge dots, but removal/replacement must cover the RAW
    // entry text up to the ','/';' delimiter, or the leftover dot keeps
    // the clause broken (and the remove action cannot even find it).
    LnTxt := Lines[D.Range.Start.Line];
    Entry := UnitName;
    var EndP := Col0 + Len;   // 0-based char AFTER the trimmed token
    while (EndP < Length(LnTxt))
      and not CharInSet(LnTxt[EndP + 1], [',', ';', ' ', #9, '/', '{']) do
      Inc(EndP);
    if EndP > Col0 + Len then
    begin
      Entry := Copy(LnTxt, Col0 + 1, EndP - Col0);
      Len := EndP - Col0;
    end;

    if Snap <> nil then
      for var Cand in Snap.FuzzyUnitNames(UnitName, 2, 3) do
      begin
        // A candidate that is ALREADY listed in a uses clause would end up
        // twice after the rename (a compile error) - the right action for
        // that case is the remove fix below.
        if UnitInUsesText(AContent, Cand) then Continue;
        F := Default(TQuickFix);
        F.Kind := qfFixUsesName;
        F.Line := D.Range.Start.Line;
        F.Col := Col0;
        F.TokenLen := Len;   // replaces the FULL broken entry
        F.NewText := Cand;
        F.Caption := Format('Unit "%s"?', [Cand]);
        Res.Add(F);
      end;
    F := Default(TQuickFix);
    F.Kind := qfRemoveUses;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.OldUnit := Entry;      // raw entry text, incl. a trailing dot
    F.Caption := Format('Remove "%s" from uses', [Entry]);
    Res.Add(F);
  end;

  procedure AddE2037(const D: TLspErrorDiag);
  var
    Col0, Len: Integer;
    Tok: string;
    F: TQuickFix;
  begin
    F := Default(TQuickFix);
    F.Kind := qfAlignHeader;
    F.Line := D.Range.Start.Line;
    F.Caption := 'Align with declaration';
    // Marker anchor: the method name at the diagnostic position (falls
    // back to the painter's first-word marker when unavailable).
    if DiagToken(D, False, Col0, Len, Tok) then
    begin
      F.Col := Col0;
      F.TokenLen := Len;
    end;
    Res.Add(F);
  end;

  procedure AddH2443(const D: TLspErrorDiag);
  var
    UnitName, FuncName, Tok: string;
    Col0, Len, P: Integer;
    F: TQuickFix;
  begin
    UnitName := LastQuoted(D.Message);
    if not LooksLikeUnitName(UnitName) then Exit;
    if UnitInUsesText(AContent, UnitName) then Exit;   // stale diagnostic
    // One add-unit fix per unit, no matter how many call sites hint it.
    if Seen.ContainsKey('H|' + UpperCase(UnitName)) then Exit;
    Seen.Add('H|' + UpperCase(UnitName), True);

    // Marker anchor: the inline function's call site. Prefer the token at
    // the diagnostic position; else locate the first-quoted name (the
    // function) in the line - without this the editor marker would sit
    // under the line's indentation instead of under the call.
    Col0 := 0;
    Len := 0;
    if not DiagToken(D, False, Col0, Len, Tok) then
    begin
      Col0 := 0;
      Len := 0;
      FuncName := FirstQuoted(D.Message);
      if (FuncName <> '') and (D.Range.Start.Line >= 0)
        and (D.Range.Start.Line <= High(Lines)) then
      begin
        P := Pos(UpperCase(FuncName), UpperCase(Lines[D.Range.Start.Line]));
        if P > 0 then
        begin
          Col0 := P - 1;
          Len := Length(FuncName);
        end;
      end;
    end;
    F := Default(TQuickFix);
    F.Kind := qfAddUnit;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := UnitName;
    F.UnitNames := [UnitName];
    F.Section := SectionFor(D.Range.Start.Line);
    F.Caption := Format('Add %s to uses', [UnitName]);
    Res.Add(F);
  end;

  procedure AddH2164(const D: TLspErrorDiag);
  var
    Col0, Len, ColonP, I: Integer;
    Ident, LnTxt: string;
    F: TQuickFix;
  begin
    if not DiagToken(D, False, Col0, Len, Ident) then Exit;
    if Seen.ContainsKey('V|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident)) then Exit;
    Seen.Add('V|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident), True);
    // Only offer the removal when the line plausibly IS a var declaration
    // we know how to rewrite: a ':' at top level before any ';', and no
    // ':=' (an initialized inline var may carry a side effect - skipped).
    LnTxt := Lines[D.Range.Start.Line];
    if Pos(':=', LnTxt) > 0 then Exit;
    ColonP := 0;
    for I := 1 to Length(LnTxt) do
      case LnTxt[I] of
        ':': begin ColonP := I; Break; end;
        ';': Break;
      end;
    if (ColonP = 0) or (Col0 + Len >= ColonP) then Exit;   // ident must precede ':'
    F := Default(TQuickFix);
    F.Kind := qfRemoveVar;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := Ident;
    F.Caption := Format('Remove unused variable "%s"', [Ident]);
    Res.Add(F);
  end;

  // E2029 "';' expected but X found" / E2066 "Missing operator or
  // semicolon": insert the ';' at the end of the statement it terminates.
  procedure AddInsertSemi(const D: TLspErrorDiag);
  var
    L0, C0, InsLine, InsCol, I: Integer;
    S, Prefix: string;
    F: TQuickFix;
  begin
    L0 := D.Range.Start.Line;
    C0 := D.Range.Start.Character;
    if (L0 < 0) or (L0 > High(Lines)) then Exit;

    // Text BEFORE the unexpected token on the same line? Then the ';'
    // belongs right after it; otherwise after the previous non-blank line.
    InsLine := L0;
    S := StripLineComment(Lines[L0]);
    Prefix := Copy(S, 1, Min(Max(C0, 0), Length(S)));
    if Trim(Prefix) = '' then
    begin
      I := L0 - 1;
      while (I >= 0) and (Trim(StripLineComment(Lines[I])) = '') do Dec(I);
      if I < 0 then
      begin
        Decline(D.Code, '', 'nothing before the reported position');
        Exit;
      end;
      InsLine := I;
      S := StripLineComment(Lines[I]);
      Prefix := S;
    end;
    InsCol := Length(Prefix);
    while (InsCol >= 1) and (Prefix[InsCol] = ' ') do Dec(InsCol);
    if InsCol < 1 then
    begin
      Decline(D.Code, '', 'insertion line is empty');
      Exit;
    end;
    if CharInSet(Prefix[InsCol], [';', ',']) then
    begin
      Decline(D.Code, '', 'the line already ends with ; or , (stale)');
      Exit;   // stale / odd spot
    end;
    // STALE-DIAGNOSTIC GUARD (tester: the fix survived deleting the line
    // it referred to). Error Insight / the compiler keep reporting the
    // old position for a moment; the line we would append to has shifted
    // and is now something like 'begin'. A ';' never follows a block
    // opener - so this cannot be a real missing semicolon.
    if not CanTakeSemicolon(Copy(Prefix, 1, InsCol)) then
    begin
      Decline(D.Code, '',
        'a ";" cannot follow "' + Trim(Copy(Prefix, 1, InsCol)) + '" (stale)');
      Exit;
    end;

    if Seen.ContainsKey('S|' + IntToStr(InsLine)) then Exit;
    Seen.Add('S|' + IntToStr(InsLine), True);

    F := Default(TQuickFix);
    F.Kind := qfInsertSemi;
    // Anchor (hint/marker/caret matching) at the DIAGNOSED line - that is
    // where the IDE points the user; the actual insertion position lives
    // in AuxLine/Col (usually the previous non-blank line).
    F.Line := D.Range.Start.Line;
    F.AuxLine := InsLine;
    F.Col := InsCol - 1;   // 0-based col of the last statement char
    F.TokenLen := 0;       // marker: first-word fallback on the diag line
    F.NewText := ';';
    F.Caption := 'Insert missing ";"';
    Res.Add(F);
  end;

  // E2029 "Declaration/Statement expected but identifier 'k' found": a
  // stray token typed outside any block - remove it. Language-independent
  // trigger: exactly ONE quoted part in the message (the ';'-expected
  // variant quotes TWO and is handled by AddInsertSemi), and that part is
  // a bare identifier verifiably present on the diagnosed line.
  procedure AddRemoveStray(const D: TLspErrorDiag);
  var
    L0, C0, QCnt, I, P, AfterIdx, FoundCol, Occurrences: Integer;
    Tok, S, U, UTok: string;
    F: TQuickFix;
  begin
    QCnt := 0;
    for I := 1 to Length(D.Message) do
      if D.Message[I] = '''' then Inc(QCnt);
    if QCnt <> 2 then Exit;
    Tok := FirstQuoted(D.Message);
    if not IsIdentifier(Tok) then Exit;

    L0 := D.Range.Start.Line;
    C0 := D.Range.Start.Character;
    if (L0 < 0) or (L0 > High(Lines)) then Exit;
    S := StripLineComment(Lines[L0]);
    U := UpperCase(S);
    UTok := UpperCase(Tok);

    // Whole-word occurrences on the line; the diag column picks one,
    // otherwise it must be unambiguous.
    FoundCol := -1;
    Occurrences := 0;
    P := Pos(UTok, U);
    while P > 0 do
    begin
      AfterIdx := P + Length(UTok);
      if ((P = 1) or not CharInSet(U[P - 1], ['A'..'Z', '0'..'9', '_']))
        and ((AfterIdx > Length(U)) or not CharInSet(U[AfterIdx], ['A'..'Z', '0'..'9', '_'])) then
      begin
        Inc(Occurrences);
        if (C0 >= P - 1) and (C0 < AfterIdx - 1) then FoundCol := P - 1
        else if FoundCol < 0 then FoundCol := P - 1;
      end;
      P := PosEx(UTok, U, P + 1);
    end;
    if Occurrences = 0 then Exit;
    if (Occurrences > 1)
      and not ((C0 >= 0) and (FoundCol >= 0) and (C0 >= FoundCol)
               and (C0 < FoundCol + Length(Tok))) then Exit;   // ambiguous

    // A token that is part of a DOTTED expression is a member access, not
    // a stray word - "lMyClassA.In" is a half-typed member and removing
    // the "In" would eat what the user is writing (tester screenshot,
    // 2026-09-19: the fix popped up while typing).
    begin
      var J := FoundCol;                       // 1-based index before it
      while (J >= 1) and CharInSet(S[J], [' ', #9]) do Dec(J);
      if (J >= 1) and (S[J] = '.') then
      begin
        Decline('E2029', Tok, 'part of a dotted expression (member access)');
        Exit;
      end;
      J := FoundCol + Length(Tok) + 1;         // 1-based index after it
      while (J <= Length(S)) and CharInSet(S[J], [' ', #9]) do Inc(J);
      if (J <= Length(S)) and (S[J] = '.') then
      begin
        Decline('E2029', Tok, 'part of a dotted expression (qualifier)');
        Exit;
      end;
    end;

    if Seen.ContainsKey('RT|' + IntToStr(L0) + '|' + UTok) then Exit;
    Seen.Add('RT|' + IntToStr(L0) + '|' + UTok, True);

    F := Default(TQuickFix);
    F.Kind := qfRemoveToken;
    F.Line := L0;
    F.Col := FoundCol;
    F.TokenLen := Length(Tok);
    F.Identifier := Tok;
    // Apply-time validation: the applier requires the line's EXACT text.
    F.NewText := Lines[L0];
    F.Caption := Format('Remove stray "%s"', [Tok]);
    Res.Add(F);
  end;

  // H2219 "Private symbol 'X' declared but never used": remove it -
  // declaration AND implementation, or nothing at all.
  procedure AddH2219(const D: TLspErrorDiag);
  var
    Ident: string;
    Info: TPrivateMember;
    F: TQuickFix;
    Col0: Integer;
  begin
    Ident := H2219NameFromMessage(D.Message);
    if Ident = '' then
    begin
      Decline('H2219', FirstQuoted(D.Message),
        'no usable member name in the message');
      Exit;
    end;
    if not FindRemovablePrivate(AContent, D.Range.Start.Line, Ident, Info) then
    begin
      Decline('H2219', Ident,
        'not safely removable (contract directive, overload, still ' +
        'referenced, or the implementation cannot be delimited)');
      Exit;
    end;
    if Seen.ContainsKey('P|' + IntToStr(Info.DeclLine)) then Exit;
    Seen.Add('P|' + IntToStr(Info.DeclLine), True);

    F := Default(TQuickFix);
    F.Kind := qfRemovePrivate;
    F.Line := Info.DeclLine;
    F.Identifier := Ident;
    F.OldUnit := Info.TypeName;
    F.NewText := Info.DeclText;
    Col0 := Pos(UpperCase(Ident), UpperCase(Info.DeclText)) - 1;
    if Col0 < 0 then Col0 := 0;
    F.Col := Col0;
    F.TokenLen := Length(Ident);
    if Info.ImplFirst < 0 then
      F.Caption := Format('Remove unused private "%s"', [Ident])
    else if Info.BodyEmpty then
      F.Caption := Format('Remove unused private "%s" (declaration + empty implementation)',
        [Ident])
    else
      F.Caption := Format('Remove unused private "%s" (declaration + implementation, %d statement(s))',
        [Ident, Info.BodyLines]);
    Res.Add(F);
  end;

  // W1036 "Variable 'X' might not have been initialized": initialize it
  // with Default(<type>) right after the enclosing routine's 'begin'.
  procedure AddW1036(const D: TLspErrorDiag);
  var
    Col0, Len, HdrLine, BeginLine, I, ColonP: Integer;
    Ident, Kind, T, TypeText, Indent: string;
    IsCM, FoundName: Boolean;
    F: TQuickFix;
  begin
    if not DiagToken(D, False, Col0, Len, Ident) then Exit;
    if Seen.ContainsKey('W36|' + UpperCase(Ident) + '|' + IntToStr(D.Range.Start.Line)) then Exit;
    Seen.Add('W36|' + UpperCase(Ident) + '|' + IntToStr(D.Range.Start.Line), True);

    // Enclosing routine header: walking upward, every bare 'end;' we pass
    // closes a NESTED routine (or a try/case block) - skip one header per
    // counted terminator, otherwise a use below a nested routine would
    // anchor to the nested header and the fix would edit the wrong body.
    // Over-counting from try/case 'end;' lines only degrades to "no fix".
    HdrLine := -1;
    var EndCount := 0;
    for I := D.Range.Start.Line downto Max(0, D.Range.Start.Line - 400) do
    begin
      T := Trim(StripLineComment(Lines[I]));
      if SameText(T, 'end;') then
        Inc(EndCount)
      else if IsHeaderLine(Lines[I], Kind, IsCM) then
      begin
        if EndCount > 0 then
          Dec(EndCount)
        else
        begin
          HdrLine := I;
          Break;
        end;
      end;
    end;
    if HdrLine < 0 then Exit;

    BeginLine := -1;
    TypeText := '';
    for I := HdrLine + 1 to Min(High(Lines), HdrLine + 200) do
    begin
      T := Trim(StripLineComment(Lines[I]));
      // A NESTED routine header before the 'begin'? Its var block and its
      // 'begin' would be mistaken for the outer routine's - refuse the fix
      // for routines with nested subroutines rather than guessing.
      var K2: string;
      var CM2: Boolean;
      if IsHeaderLine(T, K2, CM2) then Exit;
      if SameText(T, 'begin') then
      begin
        BeginLine := I;
        Break;
      end;
      if Pos(':=', T) > 0 then Continue;   // inline var / statement - not a decl
      ColonP := Pos(':', T);
      if ColonP > 1 then
      begin
        FoundName := False;
        for var N in Copy(T, 1, ColonP - 1).Split([',']) do
          if SameText(Trim(N), Ident) then
          begin
            FoundName := True;
            Break;
          end;
        if FoundName then
        begin
          TypeText := Trim(Copy(T, ColonP + 1, MaxInt));
          if TypeText.EndsWith(';') then
            TypeText := Trim(Copy(TypeText, 1, Length(TypeText) - 1));
        end;
      end;
    end;
    if (BeginLine < 0) or (TypeText = '') then Exit;
    // Default(T) requires a plain (dotted) TYPE IDENTIFIER - reject inline
    // type constructions ('set of X', '^Integer', 'array of Y', 'record',
    // parameterized shapes) outright.
    if not CharInSet(TypeText[1], ['A'..'Z', 'a'..'z', '_']) then Exit;
    for I := 1 to Length(TypeText) do
      if not CharInSet(TypeText[I], ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) then Exit;

    Indent := Copy(Lines[BeginLine], 1,
      Length(Lines[BeginLine]) - Length(TrimLeft(Lines[BeginLine]))) + '  ';

    F := Default(TQuickFix);
    F.Kind := qfInitVar;
    F.Line := D.Range.Start.Line;   // hint/marker anchor: the flagged use
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := Ident;
    F.AuxLine := BeginLine;
    F.NewText := Indent + Ident + ' := Default(' + TypeText + ');';
    F.Caption := Format('Initialize "%s" at begin', [Ident]);
    Res.Add(F);
  end;

  // H2077 "Value assigned to 'X' never used": remove the dead assignment -
  // but ONLY when the whole statement sits on one line and the right-hand
  // side is a SAFE LITERAL. A blacklist ('no parentheses') is not enough
  // in Delphi: parameterless functions, constructors and property getters
  // are invoked WITHOUT parens ('X := Random;', 'L := TStringList.Create;'),
  // so any identifier RHS may carry a side effect. Whitelist instead:
  // numeric/string/char literals, nil, True/False, [].
  procedure AddH2077(const D: TLspErrorDiag);

    function IsSafeLiteral(const S: string): Boolean;
    var
      I: Integer;
      V: string;
    begin
      Result := False;
      V := Trim(S);
      if V = '' then Exit;
      if SameText(V, 'nil') or SameText(V, 'True') or SameText(V, 'False')
        or (V = '[]') or (V = '''''') then Exit(True);
      // String literal: fully quoted, no embedded expression.
      if (Length(V) >= 2) and (V[1] = '''') and (V[Length(V)] = '''') then
        Exit(True);
      // Char/numeric literal: #13, $FF, 3.14, -42.
      I := 1;
      if CharInSet(V[1], ['-', '+', '#', '$']) then I := 2;
      if I > Length(V) then Exit;
      for var K := I to Length(V) do
        if not CharInSet(V[K], ['0'..'9', '.', 'a'..'f', 'A'..'F']) then Exit;
      // Hex chars only allowed for #/$ prefixed literals.
      if not CharInSet(V[1], ['#', '$']) then
        for var K := I to Length(V) do
          if not CharInSet(V[K], ['0'..'9', '.']) then Exit;
      Result := True;
    end;

  var
    Col0, Len, P: Integer;
    Ident, T, RHS: string;
    F: TQuickFix;
  begin
    if not DiagToken(D, False, Col0, Len, Ident) then Exit;
    if Seen.ContainsKey('H77|' + IntToStr(D.Range.Start.Line)) then Exit;
    Seen.Add('H77|' + IntToStr(D.Range.Start.Line), True);

    T := Trim(StripLineComment(Lines[D.Range.Start.Line]));
    P := Pos(':=', T);
    if P <= 1 then Exit;
    if not SameText(Trim(Copy(T, 1, P - 1)), Ident) then Exit;   // plain "X := ..." only
    RHS := Trim(Copy(T, P + 2, MaxInt));
    if (RHS = '') or not RHS.EndsWith(';') then Exit;
    RHS := Trim(Copy(RHS, 1, Length(RHS) - 1));
    if not IsSafeLiteral(RHS) then Exit;
    // "if X then" / "  A := 0;": deleting the line would pull the NEXT
    // statement under the condition.
    if IsSoleBranchStatement(Lines, D.Range.Start.Line) then Exit;

    F := Default(TQuickFix);
    F.Kind := qfRemoveAssign;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := Ident;
    F.NewText := T;   // exact statement - the applier refuses on any drift
    F.Caption := Format('Remove dead assignment to "%s"', [Ident]);
    Res.Add(F);
  end;

  // W1010 "Method hides virtual method of base type": add 'reintroduce;'.
  procedure AddW1010(const D: TLspErrorDiag);
  var
    Col0, Len: Integer;
    Ident, Kind, S: string;
    IsCM: Boolean;
    F: TQuickFix;
  begin
    if not DiagToken(D, False, Col0, Len, Ident) then Exit;
    if Seen.ContainsKey('W10|' + IntToStr(D.Range.Start.Line)) then Exit;
    Seen.Add('W10|' + IntToStr(D.Range.Start.Line), True);

    S := StripLineComment(Lines[D.Range.Start.Line]);
    if not IsHeaderLine(S, Kind, IsCM) then Exit;
    if Pos(';', S) = 0 then Exit;                       // multi-line decl - skip
    if Pos('REINTRODUCE', UpperCase(S)) > 0 then Exit;  // already there

    F := Default(TQuickFix);
    F.Kind := qfAddReintroduce;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := Ident;
    F.Caption := 'Add reintroduce';
    Res.Add(F);
  end;

  // E2065 "Unsatisfied forward or external declaration": generate an empty
  // implementation - or, for a forward CLASS declaration ("TNode = class;")
  // that never got its full declaration, a class stub.
  procedure AddE2065(const D: TLspErrorDiag);
  var
    Col0, Len: Integer;
    Ident, T, Rest, Kind: string;
    IsCM: Boolean;
    F: TQuickFix;
  begin
    if not DiagToken(D, False, Col0, Len, Ident) then Exit;
    if Seen.ContainsKey('E65|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident)) then Exit;
    Seen.Add('E65|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Ident), True);

    T := Trim(StripLineComment(Lines[D.Range.Start.Line]));

    // Forward class declaration: "<Ident> = class;"
    if StartsText(Ident, T) then
    begin
      Rest := Trim(Copy(T, Length(Ident) + 1, MaxInt));
      if StartsText('=', Rest) and SameText(Trim(Copy(Rest, 2, MaxInt)), 'class;') then
      begin
        F := Default(TQuickFix);
        F.Kind := qfClassStub;
        F.Line := D.Range.Start.Line;
        F.Col := Col0;
        F.TokenLen := Len;
        F.Identifier := Ident;
        F.Caption := Format('Declare class "%s" (stub)', [Ident]);
        Res.Add(F);
        Exit;
      end;
    end;

    // Method / routine declaration without implementation.
    if not IsHeaderLine(T, Kind, IsCM) then Exit;
    if Pos('EXTERNAL', UpperCase(T)) > 0 then Exit;   // cannot generate that

    // AN IMPLEMENTATION OF THAT NAME EXISTS, only with another signature -
    // one of the two was edited (user, 2026-09-21: a parameter added to
    // the declaration). An empty second body would only add errors; what
    // helps is making the two AGREE, in either direction. An OVERLOADED
    // declaration is different: a new overload really needs its own body,
    // so for it the stub stays the only offer (user, same round).
    var HdrEnd: Integer;
    CollectHeader(Lines, D.Range.Start.Line, HdrEnd);
    // the directives of THIS declaration: its own header lines, plus a
    // following line only when that one IS a directive continuation - the
    // next line is usually the NEXT declaration, and a sibling overload
    // there made this one look overloaded (caught by the test)
    var Directives := '';
    for var K := D.Range.Start.Line to HdrEnd do
      Directives := Directives + ' ' + StripLineComment(Lines[K]);
    if (HdrEnd + 1 <= High(Lines)) and
       StartsText('overload', Trim(StripLineComment(Lines[HdrEnd + 1]))) then
      Directives := Directives + ' overload';
    if not HasWholeWordCI(Directives, 'overload') then
    begin
      var ImplLine := FindImplementationOfDecl(Lines, D.Range.Start.Line);
      if ImplLine > 0 then
      begin
        F := Default(TQuickFix);
        F.Kind := qfAlignHeader;
        F.Line := D.Range.Start.Line;
        F.AuxLine := ImplLine;          // > 0: anchored at the declaration
        F.Col := Col0;
        F.TokenLen := Len;
        F.Identifier := Ident;
        F.Caption := Format('Align implementation (line %d) with this declaration',
          [ImplLine + 1]);
        Res.Add(F);
        var Plan: TArray<string>;
        if PlanDeclToImplAlign(Lines, D.Range.Start.Line, ImplLine, Plan) then
        begin
          F.Kind := qfAlignDeclToImpl;
          F.Caption := Format('Align this declaration with the implementation (line %d)',
            [ImplLine + 1]);
          Res.Add(F);
        end;
        Exit;
      end;
    end;

    F := Default(TQuickFix);
    F.Kind := qfImplStub;
    F.Line := D.Range.Start.Line;
    F.Col := Col0;
    F.TokenLen := Len;
    F.Identifier := Ident;
    F.Caption := Format('Create empty implementation of "%s"', [Ident]);
    Res.Add(F);
  end;

  // E2291 "Missing implementation of interface method IFoo.Bar", reported
  // at the CLASS header: copy the method's declaration from the interface
  // (this unit, or the unit the index knows for it) into the class and
  // create the empty implementation. Class Completion does NOT do this.
  // W1058: the compiler converted a string expression into a narrower
  // type and may lose characters doing it. The fix makes the conversion
  // EXPLICIT - which is what silences the warning (measured: the very same
  // expression with a cast produces none) - and it deliberately does not
  // claim to remove the loss, which is why the caption says so.
  procedure AddW1058(const D: TLspErrorDiag);
  var
    Span: TStringCastSpan;
    Why, Target: string;
    F: TQuickFix;
  begin
    if Seen.ContainsKey('W58|' + IntToStr(D.Range.Start.Line) + '|'
      + IntToStr(D.Range.Start.Character)) then Exit;
    Seen.Add('W58|' + IntToStr(D.Range.Start.Line) + '|'
      + IntToStr(D.Range.Start.Character), True);

    Target := StringCastTargetType(D.Message);
    if Target = '' then
    begin
      Decline('W1058', '', 'the message does not name the type it converted to');
      Exit;
    end;
    if not PlanStringCastSpan(Lines, MaskedLines, D.Range.Start.Line,
      D.Range.Start.Character, Span, Why) then
    begin
      Decline('W1058', Target, Why);
      Exit;
    end;

    F := Default(TQuickFix);
    F.Kind := qfStringCast;
    F.Line := Span.StartLine;
    F.Col := Span.StartCol;
    // the marker underlines the part on the START line; a span may run over
    // several lines, and the write re-derives both ends anyway
    if Span.EndLine = Span.StartLine then
      F.TokenLen := Span.EndCol - Span.StartCol + 1
    else
      F.TokenLen := Length(Lines[Span.StartLine]) - Span.StartCol;
    F.Identifier := Target;
    F.NewText := Target;
    F.Caption := Format('Cast to %s (explicit - the possible data loss stays)',
      [Target]);
    Res.Add(F);
  end;

  procedure AddE2291(const D: TLspErrorDiag);
  var
    Intf, Meth, IntfBare, ClassName, Decl, IntfContent: string;
    IntfLines: TArray<string>;
    DeclLine, P: Integer;
    F: TQuickFix;
  begin
    if (D.Range.Start.Line < 0) or (D.Range.Start.Line > High(Lines)) then Exit;
    if not E2291MethodFromMessage(D.Message, Intf, Meth) then
    begin
      Decline(D.Code, '', 'no interface method named in the message');
      Exit;
    end;
    if Seen.ContainsKey('I91|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Intf + '.' + Meth)) then Exit;
    Seen.Add('I91|' + IntToStr(D.Range.Start.Line) + '|' + UpperCase(Intf + '.' + Meth), True);
    ClassName := ClassOpenerName(Trim(StripLineComment(Lines[D.Range.Start.Line])));
    if ClassName = '' then
    begin
      Decline(D.Code, Meth, 'the diagnosed line is not a class declaration (stale?)');
      Exit;
    end;
    // The class already DECLARES that member, only with another signature
    // (typically it was just edited): adding the interface's version would
    // make a second declaration. The fix belongs at that member (the E2065
    // / E2037 align offers). An OVERLOADED member may legitimately get one
    // more overload, so that case keeps the offer.
    begin
      var Existing := FindMemberDeclarationLine(AContent, ClassName, Meth);
      if (Existing >= 0) and (Existing <= High(Lines)) and
         not HasWholeWordCI(StripLineComment(Lines[Existing]), 'overload') then
      begin
        Decline(D.Code, Meth, Format('%s already declares %s (line %d) with another ' +
          'signature - align that one instead of adding a second', [ClassName, Meth,
          Existing + 1]));
        Exit;
      end;
    end;
    IntfBare := Intf;
    P := LastDelimiter('.', IntfBare);
    if P > 0 then IntfBare := Copy(IntfBare, P + 1, MaxInt);
    if (IntfBare = '') or (Pos('<', IntfBare) > 0) then
    begin
      Decline(D.Code, Meth, 'generic interfaces are not supported');
      Exit;
    end;
    // the interface: this unit first, then the unit(s) the index knows
    IntfLines := Lines;
    DeclLine := FindMemberDeclarationLine(AContent, IntfBare, Meth);
    if (DeclLine < 0) and (Snap <> nil) then
      for var H in Snap.Lookup(IntfBare) do
      begin
        if (H.Path = '') or not TFile.Exists(H.Path) then Continue;
        try
          IntfContent := ReadDelphiFile(H.Path);
        except
          Continue;
        end;
        DeclLine := FindMemberDeclarationLine(IntfContent, IntfBare, Meth);
        if DeclLine >= 0 then
        begin
          IntfLines := SplitContentLines(IntfContent);
          Break;
        end;
      end;
    if DeclLine < 0 then
    begin
      Decline(D.Code, Meth, Format('the declaration of %s.%s was not found', [IntfBare, Meth]));
      Exit;
    end;
    if not InterfaceMethodDecl(IntfLines, DeclLine, Decl) then
    begin
      Decline(D.Code, Meth, 'overloaded or unreadable interface method');
      Exit;
    end;
    F := Default(TQuickFix);
    F.Kind := qfImplIntfMethod;
    F.Line := D.Range.Start.Line;
    P := Pos(UpperCase(ClassName), UpperCase(Lines[F.Line]));
    if P > 0 then F.Col := P - 1;
    F.TokenLen := Length(ClassName);
    F.Identifier := IntfBare + '.' + Meth;
    F.OldUnit := ClassName;          // class name, for the "all" caption
    F.NewText := Decl;
    F.Caption := Format('Implement %s.%s in %s', [IntfBare, Meth, ClassName]);
    Res.Add(F);
  end;

var
  Key: string;
begin
  Result := nil;
  Lines := SplitContentLines(AContent);
  ImplLine := ImplementationLineOf(Lines);
  Snap := TUnitIndex.Instance.Snapshot;

  GResolveNote := '';
  Res := TList<TQuickFix>.Create;
  Seen := TDictionary<string, Boolean>.Create;
  FuzzyCache := TDictionary<string, TArray<TFindUnitHit>>.Create;
  try
    for var D in ADiags do
    begin
      var BeforeCount := Res.Count;
      Key := Format('%s|%d|%d', [UpperCase(D.Code), D.Range.Start.Line,
        D.Range.Start.Character]);
      // E2291 reports EVERY missing method at the same class-header
      // position - only the message tells them apart.
      if SameText(D.Code, 'E2291') then
        Key := Key + '|' + UpperCase(D.Message);
      if Seen.ContainsKey(Key) then Continue;
      Seen.Add(Key, True);

      // F2613 "Unit not found" and F2063 "Could not compile used unit":
      // the IDE's Error Insight reports a broken/misspelled uses entry as
      // F2063 (observed empirically), the batch compiler as F2613 - both
      // anchor at the uses entry and get the same repair actions.
      if SameText(D.Code, 'E2029') then AddGenericUnit(D);
      if SameText(D.Code, 'E2003') then AddE2003(D)
      else if SameText(D.Code, 'F2613') or SameText(D.Code, 'F2063') then AddF2613(D)
      else if SameText(D.Code, 'E2037') then AddE2037(D)
      else if SameText(D.Code, 'H2443') then AddH2443(D)
      else if SameText(D.Code, 'H2164') then AddH2164(D)
      else if SameText(D.Code, 'H2219') then AddH2219(D)
      // E2029 only when the EXPECTED token is ';' (first quoted part of the
      // localized message); E2066 is always the missing-semicolon case.
      else if (SameText(D.Code, 'E2029') and (FirstQuoted(D.Message) = ';'))
        or SameText(D.Code, 'E2066') then AddInsertSemi(D)
      else if SameText(D.Code, 'E2029') then AddRemoveStray(D)
      else if SameText(D.Code, 'W1036') then AddW1036(D)
      else if SameText(D.Code, 'H2077') then AddH2077(D)
      else if SameText(D.Code, 'W1010') then AddW1010(D)
      else if SameText(D.Code, 'E2065') then AddE2065(D)
      else if SameText(D.Code, 'E2291') then AddE2291(D)
      else if SameText(D.Code, 'W1058') then AddW1058(D);
      // whatever the providers added for THIS diagnostic carries it
      for var I := BeforeCount to Res.Count - 1 do
      begin
        var Q := Res[I];
        Q.DiagCode := D.Code;
        Q.DiagMessage := D.Message;
        Q.DiagLine := D.Range.Start.Line;
        Q.DiagCol := D.Range.Start.Character;
        Res[I] := Q;
      end;
    end;
    // Several interface methods missing in the SAME class: one more fix
    // that implements all of them in one go.
    var ByClass := TObjectDictionary<Integer, TList<Integer>>.Create([doOwnsValues]);
    try
      for var I := 0 to Res.Count - 1 do
        if Res[I].Kind = qfImplIntfMethod then
        begin
          var Idx: TList<Integer>;
          if not ByClass.TryGetValue(Res[I].Line, Idx) then
          begin
            Idx := TList<Integer>.Create;
            ByClass.Add(Res[I].Line, Idx);
          end;
          Idx.Add(I);
        end;
      for var Pair in ByClass do
        if Pair.Value.Count > 1 then
        begin
          var All := Res[Pair.Value[0]];
          All.NewText := '';
          for var I in Pair.Value do
            All.NewText := All.NewText + IfThen(All.NewText <> '', #10, '') + Res[I].NewText;
          All.Identifier := '*';
          All.Caption := Format('Implement all %d missing interface methods in %s',
            [Pair.Value.Count, All.OldUnit]);
          Res.Add(All);
        end;
    finally
      ByClass.Free;
    end;
    Result := Res.ToArray;
  finally
    FuzzyCache.Free;
    Seen.Free;
    Res.Free;
  end;
end;

var
  // True while an on-demand gather is running; the live poller skips its
  // tick then, so two didClose/didOpen sequences never interleave.
  GOnDemandBusy: Boolean = False;

// Runs DelphiLSP over AFile, collects the undeclared-identifier (E2003)
// diagnostics, resolves each identifier via the unit index and returns the
// ones that have at least one candidate unit. AStatus reports progress.
// MAIN THREAD ONLY (talks to the editor and pumps messages).
function GatherMissing(const AFile: string; AStatus: TProc<string>): TArray<TMissingIdent>;
var
  Root, Proj, Json, Content: string;
  Client: TLspClient;
  Diags: TArray<TLspErrorDiag>;
  Before, I: Integer;
begin
  Result := nil;
  if (Editor = nil) or (AFile = '') then Exit;
  Json := Editor.FindDelphiLspJson;
  if Json = '' then
  begin
    if Assigned(AStatus) then AStatus('DelphiLSP not configured for this project.');
    Exit;
  end;
  Root := Editor.GetProjectRoot;
  if Root = '' then Root := ExtractFilePath(AFile);
  Proj := Editor.GetCurrentProjectDproj;

  // The wait below pumps messages for up to ~6 s, so a second call can
  // arrive from that pump. Its finally would clear GOnDemandBusy while
  // THIS call is still waiting, and the live tick would resume right into
  // the middle of our didOpen sequence (audit #37, L3q).
  if GOnDemandBusy then
  begin
    if Assigned(AStatus) then
      AStatus('An analysis is already running - try again in a moment.');
    Exit;
  end;
  GOnDemandBusy := True;
  try
    // Keep the index warm and the file synced to disk (so LSP sees the buffer).
    TUnitIndex.Instance.RefreshSourcesFromEditor;
    // DelphiLSP reads the buffer we send, but the index parses from DISK -
    // so the file is saved. Say so: writing the user's unit without a
    // word is a surprise (audit #37, L3q).
    if Assigned(AStatus) then AStatus('Saving ' + ExtractFileName(AFile) + '...');
    Editor.SaveFile(AFile);

    if Assigned(AStatus) then AStatus('Starting LSP...');
    Client := TLspManager.Instance.GetClient(Root, Proj, Json);
    if Client = nil then Exit;

    // Force a FRESH analysis (RefreshDocument sends a didChange; documentSymbol
    // triggers parsing) and wait for the resulting diagnostics push.
    Before := Client.GetDiagnosticsCount;
    Client.RefreshDocument(AFile);
    try Client.GetDocumentSymbols(AFile, 15000).Free; except end;
    if Assigned(AStatus) then AStatus('Analysing (waiting for diagnostics)...');
    for I := 1 to 40 do
    begin
      if Client.GetDiagnosticsCount > Before then Break;
      Sleep(150);
      Application.ProcessMessages;
    end;
    Sleep(300);   // let this file's specific push settle
    Diags := Client.GetErrorDiagnostics(AFile);
  finally
    GOnDemandBusy := False;
  end;

  if not ReadCurrentContent(AFile, Content) then Exit;
  Result := ExtractMissing(Content, Diags);
end;

function SectionName(ASection: TUsesSection): string;
begin
  if ASection = usInterface then Result := 'interface' else Result := 'implementation';
end;

function ApplyOne(const AFile, AUnit: string; ASection: TUsesSection;
  out ADeclined: Boolean): Boolean; overload;
begin
  ADeclined := False;
  // Units the index only found via a BROWSING path are invisible to the
  // compiler - offer to make them project-visible first. Saying NO there
  // is a DECISION, not a failure (audit #37, L3r): it used to be counted
  // as "already present / not written".
  if not EnsureUnitAvailable(AUnit, AFile) then
  begin
    ADeclined := True;
    Exit(False);
  end;
  Result := AddUnitToUses(AFile, AUnit, ASection);
end;

function ApplyOne(const AFile, AUnit: string; ASection: TUsesSection): Boolean; overload;
var
  Declined: Boolean;
begin
  Result := ApplyOne(AFile, AUnit, ASection, Declined);
end;

// ---------------------------------------------------------------------------
//  E2037 fix: align an implementation header with its declaration
// ---------------------------------------------------------------------------

// Rewrites the implementation header at/around ALine0 so that parameter
// modifiers/types and the return type match the method's declaration, while
// KEEPING the implementation's parameter names (MergeParamNames - the same
// merge the DFM auto-fix uses). Multi-line headers are collapsed into one
// rewritten line. Overloads with ambiguous declarations are refused.
function AlignImplHeaderToDecl(const AFile: string; ALine0: Integer): Boolean;
var
  Content: string;
  Lines: TArray<string>;
  HdrStart, HdrEnd, I, P, DeclLine, DeclEnd, ClassLine, SearchFrom, SearchTo: Integer;
  Kind, DeclKind, Header, Qualified, ImplParams, ImplRet: string;
  ClassName, MethodName, DeclHeader, DeclQual, DeclParams, DeclRet: string;
  IsClassMeth, DeclIsClassMeth, B: Boolean;
  Matches: Integer;
  NewHeader, Indent: string;
begin
  Result := False;
  if not ReadCurrentContent(AFile, Content) then Exit;
  Lines := SplitContentLines(Content);
  if (ALine0 < 0) or (ALine0 > High(Lines)) then Exit;

  // 1. Header start at/above the diagnostic line.
  HdrStart := -1;
  for I := ALine0 downto Max(0, ALine0 - 4) do
    if IsHeaderLine(Lines[I], Kind, IsClassMeth) then
    begin
      HdrStart := I;
      Break;
    end;
  if HdrStart < 0 then Exit;

  Header := CollectHeader(Lines, HdrStart, HdrEnd);
  if Header = '' then Exit;
  if not ParseHeader(Header, Kind, Qualified, ImplParams, ImplRet) then Exit;

  P := Qualified.LastDelimiter('.');   // 0-based, -1 if none
  if P >= 0 then
  begin
    ClassName := Copy(Qualified, 1, P);
    MethodName := Copy(Qualified, P + 2, MaxInt);
  end
  else
  begin
    ClassName := '';
    MethodName := Qualified;
  end;
  if MethodName = '' then Exit;

  // 2. Find the declaration: inside the class body, or (plain routines)
  //    in the interface section.
  SearchFrom := 0;
  if ClassName <> '' then
  begin
    ClassLine := -1;
    for I := 0 to High(Lines) do
    begin
      var T := Trim(StripLineComment(Lines[I]));
      if StartsText(ClassName, T) then
      begin
        var Rest := Trim(Copy(T, Length(ClassName) + 1, MaxInt));
        if StartsText('=', Rest) and (Pos('CLASS', UpperCase(Rest)) > 0) then
        begin
          // Skip non-body declarations that also match the pattern:
          // forward ('TNode = class;') and metaclass ('TFoo = class of X;').
          var After := Trim(Copy(Rest, 2, MaxInt));   // text after '='
          if SameText(After, 'class;') or StartsText('class of ', After) then
            Continue;
          ClassLine := I;
          Break;
        end;
      end;
    end;
    if ClassLine < 0 then Exit;
    SearchFrom := ClassLine + 1;
    SearchTo := High(Lines);
    // The class body ends at ITS 'end;' - track nested type declarations
    // ('TOpts = record ... end;', nested classes) so their terminators do
    // not cut the search region short.
    var Depth := 1;
    for I := ClassLine + 1 to High(Lines) do
    begin
      var T := Trim(StripLineComment(Lines[I]));
      var U := UpperCase(T);
      if ((Pos('= RECORD', U) > 0) or (Pos('=RECORD', U) > 0)
          or (Pos('= CLASS', U) > 0) or (Pos('=CLASS', U) > 0))
        and not U.EndsWith(';') then
        Inc(Depth)
      else if SameText(T, 'end;') then
      begin
        Dec(Depth);
        if Depth = 0 then
        begin
          SearchTo := I;
          Break;
        end;
      end;
    end;
  end
  else
    SearchTo := ImplementationLineOf(Lines) - 1;

  DeclLine := -1;
  Matches := 0;
  for I := SearchFrom to Min(SearchTo, High(Lines)) do
  begin
    if I = HdrStart then Continue;
    if not IsHeaderLine(Lines[I], DeclKind, B) then Continue;
    var T := Trim(StripLineComment(Lines[I]));
    if StartsText('class ', T) then T := Trim(Copy(T, 7, MaxInt));
    T := Trim(Copy(T, Length(DeclKind) + 2, MaxInt));
    if not StartsText(MethodName, T) then Continue;
    var After := Copy(T, Length(MethodName) + 1, MaxInt);
    if (After <> '') and not CharInSet(After[1], ['(', ':', ';', ' ']) then Continue;
    Inc(Matches);
    if DeclLine < 0 then DeclLine := I;
  end;
  if (DeclLine < 0) or (Matches > 1) then Exit;   // none, or ambiguous overloads

  DeclHeader := CollectHeader(Lines, DeclLine, DeclEnd);
  if DeclHeader = '' then Exit;
  if not IsHeaderLine(Lines[DeclLine], DeclKind, DeclIsClassMeth) then Exit;
  if not ParseHeader(DeclHeader, DeclKind, DeclQual, DeclParams, DeclRet) then Exit;

  // 3. Compose the new implementation header: declaration's modifiers /
  //    types / return type, implementation's parameter names.
  Indent := Copy(Lines[HdrStart], 1,
    Length(Lines[HdrStart]) - Length(TrimLeft(Lines[HdrStart])));
  NewHeader := Indent;
  if DeclIsClassMeth then NewHeader := NewHeader + 'class ';
  NewHeader := NewHeader + DeclKind + ' ' + Qualified;
  if DeclParams <> '' then
    NewHeader := NewHeader + '(' + MergeParamNames(ImplParams, DeclParams) + ')';
  if DeclRet <> '' then
    NewHeader := NewHeader + ': ' + DeclRet;
  NewHeader := NewHeader + ';';

  // 4. Apply: first line replaced, continuation lines removed.
  if not Editor.ReplaceLineAt(AFile, HdrStart + 1, NewHeader) then Exit;
  for I := HdrEnd downto HdrStart + 1 do
    Editor.DeleteLineAt(AFile, I + 1);
  Result := True;
end;

function TypeOpenerName(const ATrimmed: string; out AKeyword: string): string;
var
  EqP, K: Integer;
  T, Name, Rest, Kw, After: string;
begin
  Result := '';
  AKeyword := '';
  T := ATrimmed;
  // a nested declaration may carry its section keyword on the same line
  if StartsText('type ', T) then T := TrimLeft(Copy(T, 6, MaxInt));
  EqP := Pos('=', T);
  if EqP <= 1 then Exit;
  Name := Trim(Copy(T, 1, EqP - 1));
  if (Name = '') or not CharInSet(Name[1], ['A'..'Z', 'a'..'z', '_']) then Exit;
  for var I := 1 to Length(Name) do
    if not CharInSet(Name[I], ['A'..'Z', 'a'..'z', '0'..'9', '_', '<', '>', ',', ' ', ':']) then Exit;
  Rest := Trim(Copy(T, EqP + 1, MaxInt));
  if StartsText('packed ', Rest) then Rest := TrimLeft(Copy(Rest, 8, MaxInt));
  K := 1;
  while (K <= Length(Rest)) and CharInSet(Rest[K], ['A'..'Z', 'a'..'z']) do Inc(K);
  Kw := LowerCase(Copy(Rest, 1, K - 1));
  if (Kw <> 'class') and (Kw <> 'record') and (Kw <> 'object')
    and (Kw <> 'interface') and (Kw <> 'dispinterface') then Exit;
  After := TrimLeft(Copy(Rest, K, MaxInt));
  if (After <> '') and CharInSet(After[1], ['A'..'Z', 'a'..'z', '0'..'9', '_']) then
  begin
    if StartsText('of ', After) then Exit;   // metaclass '= class of X'
    if not (StartsText('helper', After) or StartsText('abstract', After)
      or StartsText('sealed', After)) then Exit;
  end;
  if Rest.EndsWith(';') then Exit;   // forward decl, alias, or a one-line body
  Result := Name;
  AKeyword := Kw;
end;

function EnclosingTypePath(const AMasked: TArray<string>; ALine0: Integer;
  out AInnerKeyword: string): string;

  // 'end;', and the spellings masking leaves behind - 'end; { TFoo }'
  // becomes 'end;' but 'end { TFoo };' becomes 'end        ;'
  function IsEndLine(const AText: string): Boolean;
  begin
    Result := SameText(AText.Replace(' ', '').Replace(#9, ''), 'end;');
  end;

var
  I, Depth: Integer;
  T, Name, Kw, Prev: string;
begin
  Result := '';
  AInnerKeyword := '';
  Depth := 0;
  Prev := '';
  for I := Min(ALine0, Length(AMasked)) - 1 downto 0 do
  begin
    T := Trim(AMasked[I]);
    if IsEndLine(T) then
      Inc(Depth)
    else
    begin
      Name := TypeOpenerName(T, Kw);
      if Name <> '' then
      begin
        // A SECOND opener of the name just seen is the other branch of a
        // conditional declaration - '{$IF} TControl = class(TComponent,
        // IControl) {$ELSE} TControl = class(TComponent) {$ENDIF}' and the
        // same shape in Vcl.ActnMan - and it has no 'end;' of its own. Left
        // alone it answered 'TControl.TControl' for every member of the
        // biggest classes in the VCL, and - because the extra opener also
        // leaves the depth one too low - gave a SIBLING type declared
        // further down a false outer level, or a top-level routine a
        // container it has not got. Delphi has no type nested in one of its
        // own name, so the comparison with the previous opener is safe.
        if SameText(Name, Prev) then Continue;
        Prev := Name;
        if Depth > 0 then
          Dec(Depth)
        else if Result = '' then
        begin
          Result := Name;
          AInnerKeyword := Kw;
        end
        else
          Result := Name + '.' + Result;
      end
      else if SameText(T, 'implementation') or SameText(T, 'interface') then
        Exit;
    end;
  end;
end;

// A class or record body only - what the callers of THIS function mean:
// every one of them either generates, finds or inserts an implementation,
// and an interface method has none anywhere. The five kinds are told apart
// by TypeOpenerName; the filter is here.
function ClassOpenerName(const ATrimmed: string): string;
var
  Kw: string;
begin
  Result := TypeOpenerName(ATrimmed, Kw);
  if not (SameText(Kw, 'class') or SameText(Kw, 'record')) then Result := '';
end;

// The (possibly nested) class/record whose declaration body encloses
// ALine0, FULLY QUALIFIED ('TOuter.TInner'); '' = none. The nesting is
// EnclosingTypePath's answer - which counts an interface, an object and a
// 'packed record' body as well, so their 'end;' no longer closes the type
// around them - and what is RETURNED is filtered to a body that can have
// an implementation: CreateImplStub qualifies a GENERATED stub with this,
// so an interface here would write 'procedure IFoo.Bar;'.
function EnclosingContainerName(const ALines: TArray<string>; ALine0: Integer): string;
var
  Kw: string;
begin
  Result := EnclosingTypePath(MaskCommentsAndStrings(ALines), ALine0, Kw);
  if not (SameText(Kw, 'class') or SameText(Kw, 'record')) then Result := '';
end;

// The 0-based line an implementation block should be inserted BEFORE:
// the 'initialization'/'finalization' keyword when the unit has one
// (inserting before the final 'end.' would land INSIDE that statement
// block), else the final 'end.'. -1 when the file has no implementation
// section at all (a .dpr program - its 'end.' closes the main block).
function ImplInsertLine(const ALines: TArray<string>): Integer;
var
  I, ImplLine: Integer;
  T: string;
begin
  Result := -1;
  ImplLine := ImplementationLineOf(ALines);
  if ImplLine = MaxInt then Exit;   // program file - refuse
  for I := ImplLine + 1 to High(ALines) do
  begin
    T := LowerCase(Trim(StripLineComment(ALines[I])));
    if (T = 'initialization') or (T = 'finalization') then
      Exit(I);
  end;
  for I := High(ALines) downto 0 do
    if SameText(Trim(ALines[I]), 'end.') then
      Exit(I);
end;

// E2065 fix (methods/routines): appends an empty implementation block for
// the declaration at ALine0 at the end of the implementation section.
// AWord as a whole word in S (case-insensitive).
function HasWholeWordCI(const S, AWord: string): Boolean;
begin
  var U := UpperCase(S);
  var W := UpperCase(AWord);
  var P := Pos(W, U);
  while P > 0 do
  begin
    var BeforeOk := (P = 1) or not CharInSet(U[P - 1], ['A'..'Z', '0'..'9', '_']);
    var AfterPos := P + Length(W);
    var AfterOk := (AfterPos > Length(U)) or not CharInSet(U[AfterPos], ['A'..'Z', '0'..'9', '_']);
    if BeforeOk and AfterOk then Exit(True);
    P := Pos(W, U, P + 1);
  end;
  Result := False;
end;

// Parameter TYPES of a header's parameter list, normalised for comparing
// overloads: 'const A, B: Integer; var S: string = ''x''' ->
// 'const:integer;const:integer;var:string;'. Names and default values do
// not distinguish overloads (and an implementation may omit the defaults).
function OverloadParamSignature(const AParams: string): string;
begin
  Result := '';
  for var G in AParams.Split([';']) do
  begin
    var S := Trim(G);
    if S = '' then Continue;
    var P := Pos('=', S);
    if P > 0 then S := Trim(Copy(S, 1, P - 1));          // default value
    var Modifier := '';
    for var M in ['const', 'var', 'out', 'constref'] do
      if StartsText(M + ' ', S) then
      begin
        Modifier := M;
        S := Trim(Copy(S, Length(M) + 1, MaxInt));
        Break;
      end;
    var TypeName := '';
    P := Pos(':', S);
    if P > 0 then
    begin
      TypeName := LowerCase(StringReplace(Trim(Copy(S, P + 1, MaxInt)), ' ', '', [rfReplaceAll]));
      S := Copy(S, 1, P - 1);
    end;
    // one entry per NAME ('A, B: Integer' = two Integer parameters)
    for var N in S.Split([',']) do
      if Trim(N) <> '' then
        Result := Result + Modifier + ':' + TypeName + ';';
  end;
end;

function IsTypeOpenerLine(const ALine: string): Boolean; forward;

function CreateImplStub(const AFile: string; ALine0: Integer): Boolean;
var
  Content, Kind, Hdr, Qualified, BareName, Params, Ret, ContainerName, Text: string;
  Lines: TArray<string>;
  HdrEnd, InsLine, I: Integer;
  IsCM, DummyCM: Boolean;
  ChkKind, ChkQual, ChkParams, ChkRet: string;
begin
  Result := False;
  if (Editor = nil) or not ReadCurrentContent(AFile, Content) then Exit;
  Lines := SplitContentLines(Content);
  if (ALine0 < 0) or (ALine0 > High(Lines)) then Exit;
  if not IsHeaderLine(Lines[ALine0], Kind, IsCM) then Exit;
  Hdr := CollectHeader(Lines, ALine0, HdrEnd);
  if Hdr = '' then Exit;
  if not ParseHeader(Hdr, Kind, Qualified, Params, Ret) then Exit;
  if Pos('.', Qualified) > 0 then Exit;   // already an implementation header
  BareName := Qualified;
  // 'overload' anywhere in the declaration's own lines (a wrapped header
  // carries its directives on its last line)
  var IsOverload := False;
  for I := ALine0 to Min(HdrEnd, High(Lines)) do
    if HasWholeWordCI(StripLineComment(Lines[I]), 'overload') then
      IsOverload := True;

  ContainerName := EnclosingContainerName(Lines, ALine0);
  // An INDENTED declaration with no detected container means we failed to
  // recognise the enclosing type (exotic opener) - generating an
  // unqualified free routine would just add junk. Refuse instead.
  if (ContainerName = '') and (Length(Lines[ALine0]) > 0)
    and (Lines[ALine0][1] = ' ') then Exit;
  if ContainerName <> '' then
    Qualified := ContainerName + '.' + Qualified;

  InsLine := ImplInsertLine(Lines);
  if InsLine < 0 then Exit;   // also guards the loop below (impl exists)

  // Idempotence: refuse when a matching implementation header already
  // exists (stale diagnostics / applying the same fix twice). For an
  // OVERLOADED routine the name alone says nothing - forum report: the
  // stub for 'class procedure Init(const xBoolean: Boolean); overload;'
  // was refused because 'TMyClassStatic2.Init' (the parameterless
  // overload) was already implemented. There the parameter types decide.
  var WantSig := OverloadParamSignature(Params);
  for I := ImplementationLineOf(Lines) + 1 to High(Lines) do
    if IsHeaderLine(Lines[I], ChkKind, DummyCM) then
    begin
      Hdr := CollectHeader(Lines, I, HdrEnd);
      if (Hdr <> '') and ParseHeader(Hdr, ChkKind, ChkQual, ChkParams, ChkRet)
        and (SameText(ChkQual, Qualified)
          or SameText(ChkQual, ContainerName + '.' + BareName)) then
      begin
        if not IsOverload then Exit;
        if OverloadParamSignature(ChkParams) = WantSig then Exit;
      end;
    end;

  // The declaration's own lines (directives such as 'override' live on
  // the last one) and the opener of the enclosing type decide the body.
  var DeclText := '';
  for I := ALine0 to Min(HdrEnd, High(Lines)) do
    DeclText := DeclText + ' ' + StripLineComment(Lines[I]);
  var Opener := '';
  if ContainerName <> '' then
    for I := ALine0 - 1 downto 0 do
      if IsTypeOpenerLine(Lines[I]) then
      begin
        Opener := Lines[I];
        Break;
      end;
  var Body := StubBodyLine(Kind, IsCM, DeclText, Opener);

  Text := '';
  if IsCM then Text := 'class ';
  Text := Text + Kind + ' ' + Qualified;
  if Params <> '' then Text := Text + '(' + Params + ')';
  if Ret <> '' then Text := Text + ': ' + Ret;
  Text := Text + ';' + sLineBreak + 'begin' + sLineBreak + Body + sLineBreak
    + 'end;' + sLineBreak + sLineBreak;

  Result := Editor.InsertTextAtLineStart(AFile, InsLine + 1, Text);
end;

function IsTypeOpenerLine(const ALine: string): Boolean;
var
  S: string;
  P: Integer;
begin
  S := UpperCase(Trim(StripLineComment(ALine)));
  P := Pos('=', S);
  if P = 0 then Exit(False);
  S := TrimLeft(Copy(S, P + 1, MaxInt));
  if S.StartsWith('PACKED ') then S := TrimLeft(Copy(S, 8, MaxInt));
  // a forward declaration ('TFoo = class;') and a metaclass ('class of')
  // open no body
  if S.StartsWith('CLASS OF') or (S = 'CLASS;') or (S = 'INTERFACE;') then Exit(False);
  Result := S.StartsWith('CLASS') or S.StartsWith('RECORD') or S.StartsWith('OBJECT');
end;

function StubBodyLine(const AKind: string; AIsClassMethod: Boolean;
  const ADeclText, AOpenerLine: string): string;
var
  Up, Parents: string;
  P, Q: Integer;
begin
  Result := '';
  if AIsClassMethod then Exit;   // class constructor/destructor: nothing to chain
  if not (SameText(AKind, 'constructor') or SameText(AKind, 'destructor')) then Exit;
  Up := UpperCase(AOpenerLine);
  P := Pos('=', Up);
  if P > 0 then Up := TrimLeft(Copy(Up, P + 1, MaxInt)) else Up := '';
  if Up.StartsWith('PACKED ') then Up := TrimLeft(Copy(Up, 8, MaxInt));
  if Up.StartsWith('RECORD') then Exit;   // records have no inheritance
  // 'override': the ancestor HAS this exact signature - plain 'inherited;'
  // is right. A destructor always chains (TObject.Destroy & co).
  if HasWholeWordCI(ADeclText, 'override') or SameText(AKind, 'destructor') then
    Exit('  inherited;');
  // A NEW constructor: 'inherited;' would look for the same name AND
  // parameters in the ancestor (E2008 for 'Create(A: Integer)' on TObject).
  // Only a class derived from TObject has a known right answer.
  Parents := '';
  P := Pos('(', Up);
  if P > 0 then
  begin
    Q := Pos(')', Up, P);
    if Q > P then Parents := Trim(Copy(Up, P + 1, Q - P - 1));
    P := Pos(',', Parents);
    if P > 0 then Parents := Trim(Copy(Parents, 1, P - 1));
  end;
  if (Parents = '') or (Parents = 'TOBJECT') or (Parents = 'SYSTEM.TOBJECT') then
    Result := '  inherited Create;'
  else
    Result := '  // TODO: call the inherited constructor - inherited Create(...);';
end;

function E2291MethodFromMessage(const AMessage: string; out AIntf, AMethod: string): Boolean;
var
  I, S, P: Integer;
  Tok: string;
begin
  Result := False;
  AIntf := '';
  AMethod := '';
  I := 1;
  while I <= Length(AMessage) do
  begin
    if CharInSet(AMessage[I], ['A'..'Z', 'a'..'z', '_']) then
    begin
      S := I;
      while (I <= Length(AMessage)) and
        CharInSet(AMessage[I], ['A'..'Z', 'a'..'z', '0'..'9', '_', '.']) do Inc(I);
      Tok := Copy(AMessage, S, I - S);
      while Tok.EndsWith('.') do Delete(Tok, Length(Tok), 1);   // sentence end
      P := LastDelimiter('.', Tok);
      if (P > 1) and (P < Length(Tok)) then
      begin
        AIntf := Copy(Tok, 1, P - 1);
        AMethod := Copy(Tok, P + 1, MaxInt);
        Result := True;   // keep scanning: the LAST dotted token wins
      end;
    end
    else
      Inc(I);
  end;
end;

function InterfaceMethodDecl(const AIntfLines: TArray<string>; ADeclLine0: Integer;
  out ADecl: string): Boolean;
const
  Conventions: array[0..4] of string = ('stdcall', 'safecall', 'cdecl', 'pascal', 'register');
var
  Kind, Hdr, Qual, Params, Ret, Tail, U: string;
  IsCM: Boolean;
  HdrEnd, P: Integer;
begin
  Result := False;
  ADecl := '';
  if (ADeclLine0 < 0) or (ADeclLine0 > High(AIntfLines)) then Exit;
  if not IsHeaderLine(StripLineComment(AIntfLines[ADeclLine0]), Kind, IsCM) then Exit;
  Hdr := CollectHeader(AIntfLines, ADeclLine0, HdrEnd);
  if (Hdr = '') or not ParseHeader(Hdr, Kind, Qual, Params, Ret) then Exit;
  // directives: what follows the signature's ';' on its last line
  Tail := StripLineComment(AIntfLines[HdrEnd]);
  P := Pos(';', Tail);
  if HdrEnd = ADeclLine0 then
  begin
    // the signature's ';' is the first one outside the parameter list
    var Depth := 0;
    P := 0;
    for var I := 1 to Length(Tail) do
      case Tail[I] of
        '(': Inc(Depth);
        ')': Dec(Depth);
        ';': if Depth = 0 then begin P := I; Break; end;
      end;
  end;
  if P > 0 then Tail := Copy(Tail, P + 1, MaxInt) else Tail := '';
  U := UpperCase(Tail);
  if HasWholeWordCI(Tail, 'overload') then Exit;
  ADecl := Kind + ' ' + Qual;
  if Params <> '' then ADecl := ADecl + '(' + Params + ')';
  if Ret <> '' then ADecl := ADecl + ': ' + Ret;
  ADecl := ADecl + ';';
  for var C in Conventions do
    if HasWholeWordCI(Tail, C) then
      ADecl := ADecl + ' ' + C + ';';
  Result := True;
end;

function PlanInterfaceMethodInsertion(const ALines: TArray<string>; AClassLine0: Integer;
  const ADecls: TArray<string>; out AInsLine: Integer; out AText: string;
  out AFirstDeclLine: Integer): Boolean;
begin
  Result := PlanMemberInsertion(ALines, AClassLine0, 'public', ADecls, AInsLine,
    AText, AFirstDeclLine);
end;

function PlanMemberInsertion(const ALines: TArray<string>; AClassLine0: Integer;
  const ASection: string; const ADecls: TArray<string>; out AInsLine: Integer;
  out AText: string; out AFirstDeclLine: Integer): Boolean;

  function Indent(const S: string): string;
  var
    K: Integer;
  begin
    K := 1;
    while (K <= Length(S)) and CharInSet(S[K], [' ', #9]) do Inc(K);
    Result := Copy(S, 1, K - 1);
  end;

  function VisibilityWord(const T: string): string;
  var
    U: string;
  begin
    U := LowerCase(T);
    if U.StartsWith('strict ') then U := Trim(Copy(U, 8, MaxInt));
    for var W in ['public', 'published', 'protected', 'private', 'automated'] do
      if (U = W) then Exit(W);
    Result := '';
  end;

var
  Depth, EndLine, LastExact, LastLoose, LastPublic, NextVis, L: Integer;
  T, Sect, VisIndent, MemberIndent: string;
begin
  Result := False;
  Sect := Trim(LowerCase(ASection));
  if Sect = '' then Sect := 'public';
  AInsLine := -1;
  AText := '';
  AFirstDeclLine := -1;
  if (AClassLine0 < 0) or (AClassLine0 > High(ALines)) or (Length(ADecls) = 0) then Exit;
  if ClassOpenerName(Trim(StripLineComment(ALines[AClassLine0]))) = '' then Exit;
  // the class body: up to ITS 'end;' (nested classes/records counted)
  Depth := 1;
  EndLine := -1;
  LastExact := -1;
  LastLoose := -1;
  VisIndent := '';
  for L := AClassLine0 + 1 to High(ALines) do
  begin
    T := Trim(StripLineComment(ALines[L]));
    if (ClassOpenerName(T) <> '') or
       (T.ToUpper.Contains('= RECORD') and not T.EndsWith(';')) then
      Inc(Depth)
    else if SameText(T, 'end;') or SameText(T, 'end') then
    begin
      Dec(Depth);
      if Depth = 0 then
      begin
        EndLine := L;
        Break;
      end;
    end
    else if (Depth = 1) and (VisibilityWord(T) <> '') then
    begin
      if VisIndent = '' then VisIndent := Indent(ALines[L]);
      // 'private' must not land inside 'strict private' while a plain one
      // exists, so an exact match of the line wins over the keyword alone.
      if SameText(Trim(StripLineComment(ALines[L])), Sect) then LastExact := L
      else if VisibilityWord(T) = VisibilityWord(Sect) then LastLoose := L;
    end;
  end;
  if EndLine < 0 then Exit;
  if LastExact >= 0 then LastPublic := LastExact else LastPublic := LastLoose;
  if VisIndent = '' then VisIndent := Indent(ALines[AClassLine0]) + '  ';
  MemberIndent := VisIndent + '  ';
  if LastPublic >= 0 then
  begin
    // end of that public section: the next visibility keyword or the end
    NextVis := EndLine;
    Depth := 1;
    for L := LastPublic + 1 to EndLine - 1 do
    begin
      T := Trim(StripLineComment(ALines[L]));
      if (ClassOpenerName(T) <> '') or
         (T.ToUpper.Contains('= RECORD') and not T.EndsWith(';')) then Inc(Depth)
      else if SameText(T, 'end;') or SameText(T, 'end') then Dec(Depth)
      else if (Depth = 1) and (VisibilityWord(T) <> '') then
      begin
        NextVis := L;
        Break;
      end;
    end;
    AInsLine := NextVis;
    AFirstDeclLine := NextVis;
  end
  else
  begin
    AInsLine := EndLine;
    AText := VisIndent + Trim(ASection) + sLineBreak;
    AFirstDeclLine := EndLine + 1;
  end;
  for var Dcl in ADecls do
    AText := AText + MemberIndent + Dcl + sLineBreak;
  Result := True;
end;

// E2291 fix: declares the missing interface methods in the class and
// creates their empty implementations. ADecls come from the resolver
// (InterfaceMethodDecl); already declared ones are skipped.
function ImplementInterfaceMethods(const AFile: string; AClassLine0: Integer;
  const ADecls: TArray<string>): Boolean;
var
  Content, ClassName, Kind, Qual, Params, Ret, Text: string;
  Lines: TArray<string>;
  Todo: TArray<string>;
  InsLine, FirstDecl: Integer;
  IsCM: Boolean;
begin
  Result := False;
  if (Editor = nil) or not ReadCurrentContent(AFile, Content) then Exit;
  Lines := SplitContentLines(Content);
  if (AClassLine0 < 0) or (AClassLine0 > High(Lines)) then Exit;
  ClassName := ClassOpenerName(Trim(StripLineComment(Lines[AClassLine0])));
  if ClassName = '' then Exit;   // stale
  Todo := nil;
  for var Dcl in ADecls do
  begin
    if not IsHeaderLine(Dcl, Kind, IsCM) or not ParseHeader(Dcl, Kind, Qual, Params, Ret) then
      Continue;
    if FindMemberDeclarationLine(Content, ClassName, Qual) >= 0 then Continue;   // done already
    Todo := Todo + [Dcl];
  end;
  if Length(Todo) = 0 then Exit;
  if not PlanInterfaceMethodInsertion(Lines, AClassLine0, Todo, InsLine, Text, FirstDecl) then
    Exit;
  if not Editor.InsertTextAtLineStart(AFile, InsLine + 1, Text) then Exit;
  // the implementations go BELOW the class, so the declaration lines stay
  for var K := 0 to High(Todo) do
    CreateImplStub(AFile, FirstDecl + K);
  Result := True;
end;

// E2065 fix (forward class): inserts a minimal class declaration right
// after the forward declaration line.
function CreateClassStub(const AFile, AClassName: string; ALine0: Integer): Boolean;
var
  Content, T, Indent, Text: string;
  Lines: TArray<string>;
  I: Integer;
begin
  Result := False;
  if (Editor = nil) or not ReadCurrentContent(AFile, Content) then Exit;
  Lines := SplitContentLines(Content);
  if (ALine0 < 0) or (ALine0 + 1 > High(Lines)) then Exit;
  T := Trim(StripLineComment(Lines[ALine0]));
  if not StartsText(AClassName, T) then Exit;   // stale buffer
  // Idempotence: refuse when a full (non-forward) declaration of the
  // class already exists anywhere in the file.
  for I := 0 to High(Lines) do
    if (I <> ALine0)
      and SameText(ClassOpenerName(Trim(StripLineComment(Lines[I]))), AClassName) then
      Exit;
  Indent := Copy(Lines[ALine0], 1,
    Length(Lines[ALine0]) - Length(TrimLeft(Lines[ALine0])));
  Text := sLineBreak + Indent + AClassName + ' = class(TObject)' + sLineBreak
    + Indent + 'end;' + sLineBreak;
  Result := Editor.InsertTextAtLineStart(AFile, ALine0 + 2, Text);
end;

function IsSoleBranchStatement(const ALines: TArray<string>; ALine0: Integer): Boolean;
var
  M: TArray<string>;
  L, P, Q: Integer;
  S, W: string;
begin
  Result := False;
  if (ALine0 <= 0) or (ALine0 > High(ALines)) then Exit;
  // Mask up to the statement's line: { } state carries across lines.
  M := MaskCommentsAndStrings(Copy(ALines, 0, ALine0));
  for L := ALine0 - 1 downto 0 do
  begin
    S := TrimRight(M[L]);
    if S = '' then Continue;
    P := Length(S);
    if S[P] = ':' then Exit(True);           // label / case branch
    if S[P] = ';' then Exit(False);
    Q := P;
    while (Q >= 1) and CharInSet(S[Q], ['A'..'Z', 'a'..'z', '0'..'9', '_']) do Dec(Q);
    if (Q >= 1) and (S[Q] = '&') then Exit(False);   // escaped identifier
    W := UpperCase(Copy(S, Q + 1, P - Q));
    Exit((W = 'THEN') or (W = 'ELSE') or (W = 'DO'));
  end;
end;

// ---------------------------------------------------------------------------
//  H2219 "private symbol declared but never used"
// ---------------------------------------------------------------------------
//
// Unlike H2164 (an unused LOCAL variable, which exists at exactly one
// place), a private member lives at TWO: the declaration inside the class
// and the implementation further down. Removing only one of them breaks
// the build, so the fix always removes both - and refuses whenever it
// cannot prove that this is safe.

function FindRemovablePrivate(const AContent: string; ADeclLine0: Integer;
  const AName: string; out AInfo: TPrivateMember): Boolean;
var
  Lines: TArray<string>;
  I, Depth, NameCount, ImplIdx: Integer;
  L, U, UName: string;

  function Clean(const S: string): string;
  var
    P: Integer;
  begin
    Result := Trim(S);
    P := Pos('//', Result);
    if P > 0 then Result := TrimRight(Copy(Result, 1, P - 1));
  end;

  // AUpper starts with the keyword AWord as a whole word.
  function StartsKw(const AUpper, AWord: string): Boolean;
  begin
    Result := AUpper.StartsWith(AWord)
      and ((Length(AUpper) = Length(AWord))
           or not CharInSet(AUpper[Length(AWord) + 1], ['A'..'Z', '0'..'9', '_']));
  end;

  // Whole-word occurrence of the member name.
  function HasName(const S: string): Boolean;
  var
    P, After: Integer;
    Up: string;
  begin
    Result := False;
    Up := UpperCase(S);
    P := Pos(UName, Up);
    while P > 0 do
    begin
      After := P + Length(UName);
      if ((P = 1) or not CharInSet(Up[P - 1], ['A'..'Z', '0'..'9', '_']))
        and ((After > Length(Up)) or not CharInSet(Up[After], ['A'..'Z', '0'..'9', '_'])) then
        Exit(True);
      P := PosEx(UName, Up, P + 1);
    end;
  end;

begin
  Result := False;
  AInfo := Default(TPrivateMember);
  if (AContent = '') or not IsIdentifier(AName) then Exit;
  Lines := SplitContentLines(AContent);
  if (ADeclLine0 < 0) or (ADeclLine0 > High(Lines)) then Exit;
  UName := UpperCase(AName);

  L := Clean(Lines[ADeclLine0]);
  U := UpperCase(L);
  if not HasName(L) then Exit;              // diagnostic no longer fits

  // Directives that mean the member is part of a contract - never remove.
  for var Bad in ['VIRTUAL', 'OVERRIDE', 'ABSTRACT', 'DYNAMIC', 'MESSAGE',
                  'OVERLOAD', 'DEFAULT', 'STORED', 'READ', 'WRITE'] do
    if Pos(Bad, U) > 0 then Exit;

  AInfo.Name := AName;
  AInfo.DeclLine := ADeclLine0;
  AInfo.DeclText := Lines[ADeclLine0];
  AInfo.TypeName := EnclosingContainerName(Lines, ADeclLine0);
  if AInfo.TypeName = '' then Exit;         // not inside a type body

  // The name must appear EXACTLY twice in the unit: the declaration and
  // the implementation header (or once for a field). Anything else means
  // it is referenced somewhere and H2219 is not what we think it is.
  NameCount := 0;
  for I := 0 to High(Lines) do
    if HasName(Clean(Lines[I])) then Inc(NameCount);
  if NameCount > 2 then Exit;

  // Implementation header: "procedure TType.Name" (also class/function/
  // constructor, and a generic "TType<T>.Name").
  ImplIdx := -1;
  for I := ADeclLine0 + 1 to High(Lines) do
  begin
    L := Clean(Lines[I]);
    if L = '' then Continue;
    U := UpperCase(L);
    if not (StartsKw(U, 'PROCEDURE') or StartsKw(U, 'FUNCTION')
      or StartsKw(U, 'CLASS PROCEDURE') or StartsKw(U, 'CLASS FUNCTION')
      or StartsKw(U, 'CONSTRUCTOR') or StartsKw(U, 'DESTRUCTOR')) then
      Continue;
    if HasName(L) and (Pos('.', L) > 0) then
    begin
      ImplIdx := I;
      Break;
    end;
  end;

  if ImplIdx < 0 then
  begin
    // A FIELD (or a const): declaration only, nothing else to remove.
    AInfo.ImplFirst := -1;
    AInfo.ImplLast := -1;
    AInfo.BodyEmpty := True;
    Exit(True);
  end;

  AInfo.ImplFirst := ImplIdx;

  // Walk to the routine's final "end;" - begin/case/try open a level,
  // "end" closes one. A local routine would nest, which the counter
  // handles as well.
  Depth := 0;
  AInfo.BodyLines := 0;
  for I := ImplIdx to High(Lines) do
  begin
    L := Clean(Lines[I]);
    if L = '' then Continue;
    U := UpperCase(L);
    if StartsKw(U, 'BEGIN') or StartsKw(U, 'TRY')
      or StartsKw(U, 'CASE') then
      Inc(Depth)
    else if (I > ImplIdx) and (Depth > 0) and (U = 'END;') then
    begin
      Dec(Depth);
      if Depth = 0 then
      begin
        AInfo.ImplLast := I;
        AInfo.BodyEmpty := AInfo.BodyLines = 0;
        Exit(True);
      end;
    end
    else if Depth > 0 then
    begin
      // A statement inside the body - that is what the user would lose.
      if not (StartsKw(U, 'END') or StartsKw(U, 'ELSE')
        or StartsKw(U, 'EXCEPT') or StartsKw(U, 'FINALLY')
        or L.StartsWith('{') or L.StartsWith('(*')) then
        Inc(AInfo.BodyLines);
    end
    else if (I > ImplIdx) and (StartsKw(U, 'PROCEDURE')
      or StartsKw(U, 'FUNCTION')) then
      Break;   // ran into the next routine without finding our end
  end;
  // No delimitable body -> refuse rather than guess.
  Result := False;
end;

function DocCommentStart(const ALines: TArray<string>; ALine0: Integer): Integer;
begin
  Result := ALine0;
  if (ALine0 < 0) or (ALine0 > High(ALines)) then Exit;
  while (Result > 0) and Trim(ALines[Result - 1]).StartsWith('///') do
    Dec(Result);
end;

function RemovePrivateMemberText(const AContent: string;
  const AInfo: TPrivateMember): string;
var
  Lines: TArray<string>;
  SL: TStringList;
  I, DeclFrom, ImplFrom: Integer;
begin
  Result := AContent;
  Lines := SplitContentLines(AContent);
  if (AInfo.DeclLine < 0) or (AInfo.DeclLine > High(Lines)) then Exit;
  // the documentation of what goes, goes with it (forum #225)
  DeclFrom := DocCommentStart(Lines, AInfo.DeclLine);
  ImplFrom := AInfo.ImplFirst;
  if ImplFrom >= 0 then ImplFrom := DocCommentStart(Lines, ImplFrom);
  SL := TStringList.Create;
  try
    for I := 0 to High(Lines) do
    begin
      if (I >= DeclFrom) and (I <= AInfo.DeclLine) then Continue;
      if (AInfo.ImplFirst >= 0) and (I >= ImplFrom)
        and (I <= AInfo.ImplLast) then Continue;
      // A blank line directly after the removed implementation would
      // otherwise pile up.
      if (AInfo.ImplLast >= 0) and (I = AInfo.ImplLast + 1)
        and (Trim(Lines[I]) = '') then Continue;
      SL.Add(Lines[I]);
    end;
    // NOT SL.Text: it would add a line break of its own, and the trailing
    // empty element SplitContentLines keeps for the file's final break then
    // becomes a new blank line at the end of the unit (measured).
    Result := JoinContentLines(SL.ToStringArray, AContent);
  finally
    SL.Free;
  end;
end;

// Applier: re-validates against the CURRENT buffer, asks before deleting a
// non-empty body, then writes both removals in one minimal edit.
function RemoveUnusedPrivate(const AFile: string;
  const AInfo: TPrivateMember): Boolean;
var
  Content: string;
  Fresh: TPrivateMember;
  SL: TStringList;
begin
  Result := False;
  if (Editor = nil) or not ReadCurrentContent(AFile, Content) then Exit;
  // Re-locate in the CURRENT content: the buffer may have shifted since
  // the fix was resolved.
  if not FindRemovablePrivate(Content, AInfo.DeclLine, AInfo.Name, Fresh) then Exit;
  if Fresh.DeclText <> AInfo.DeclText then Exit;   // stale

  if not Fresh.BodyEmpty then
  begin
    // EXPLICIT warning with a way out - deleting a method that still does
    // something must never happen behind the user's back.
    if not Assigned(RemovePrivateConfirm) then Exit;
    if not RemovePrivateConfirm(Fresh) then Exit;
  end;

  SL := TStringList.Create;
  try
    SL.Text := RemovePrivateMemberText(Content, Fresh);
    Result := ApplyLinesMinimal(AFile, SL, Content);
  finally
    SL.Free;
  end;
end;

// ---------------------------------------------------------------------------
//  The line-local fixes as ONE pure planner
// ---------------------------------------------------------------------------
//
// Each of these fixes used to have its own applier that read the buffer,
// repeated its stale guard and wrote through the editor. A PREVIEW was
// impossible that way (user request 2026-09-24: check the places first),
// and a second implementation written for the preview alone would be free
// to drift from what is actually written. So this planner IS the fix:
// ApplyQuickFix writes what it returns and the MCP tools show the same
// text. The guards are unchanged - a buffer that no longer matches what
// the fix was resolved for yields False, here and there.

// "name[, name]*: type;" - enough to recognise a sibling declaration.
function LooksLikeVarDeclLine(const S: string): Boolean;
var
  T: string;
  P: Integer;
begin
  T := Trim(StripLineComment(S));
  Result := False;
  if (T = '') or (Pos(':=', T) > 0) then Exit;
  P := Pos(':', T);
  if P <= 1 then Exit;
  Result := CharInSet(T[1], ['A'..'Z', 'a'..'z', '_']);
end;

function QuickFixActionCount(const AFix: TQuickFix): Integer;
begin
  if AFix.Kind = qfAddUnit then Result := Length(AFix.UnitNames)
  else Result := 1;
end;

function QuickFixActionCaption(const AFix: TQuickFix; AUnitChoice: Integer;
  ASection: TUsesSection): string;
begin
  case AFix.Kind of
    qfAddUnit:
      if (AUnitChoice >= 0) and (AUnitChoice <= High(AFix.UnitNames)) then
        Result := Format('Add %s to %s uses',
          [AFix.UnitNames[AUnitChoice], SectionName(ASection)])
      else
        Result := '';
    qfRenameIdent:
      begin
        Result := Format('Change to "%s"', [AFix.NewText]);
        if AFix.FollowUpUnit <> '' then
          Result := Result + Format('  (+ uses %s)', [AFix.FollowUpUnit]);
      end;
    qfFixUsesName: Result := Format('Change unit name to "%s"', [AFix.NewText]);
    qfRemoveUses: Result := Format('Remove "%s" from uses', [AFix.OldUnit]);
    qfRemoveVar: Result := Format('Remove unused variable "%s"', [AFix.Identifier]);
    qfAlignHeader, qfAlignDeclToImpl:
      if AFix.Caption <> '' then Result := AFix.Caption
      else Result := 'Align implementation header with declaration';
  else
    // Every other kind carries an action-ready caption from the resolver -
    // and this is the ELSE on purpose: with a list of kinds here, the next
    // one added anywhere else in this unit silently gets no row.
    Result := AFix.Caption;
  end;
end;

function StringCastTargetType(const AMessage: string): string;
var
  I, E: Integer;
begin
  Result := '';
  E := 0;
  for I := Length(AMessage) downto 1 do
    if AMessage[I] = '''' then
      if E = 0 then E := I
      else
      begin
        Result := Copy(AMessage, I + 1, E - I - 1);
        Break;
      end;
  if Result = '' then Exit;
  // A type NAME, or we would write into the code whatever the message said.
  for var Part in Result.Split(['.']) do
    if not IsIdentifier(Part) then Exit('');
end;

function PlanStringCastSpan(const ALines, AMasked: TArray<string>;
  ADiagLine, ADiagCol: Integer; out ASpan: TStringCastSpan;
  out AWhy: string): Boolean;
const
  // Letter operators and context keywords: a string expression contains
  // none of them, so one at depth 0 means the walk crossed a boundary it
  // cannot see as a character.
  // How far back the walk may look for the boundary. The reported case
  // spans five lines; this is a bound against a position that makes no
  // sense, not a limit anybody meets.
  MaxCastSpanLines = 200;
  Stoppers: array[0..17] of string = ('AND', 'OR', 'NOT', 'XOR', 'DIV',
    'MOD', 'SHL', 'SHR', 'IN', 'IS', 'AS', 'THEN', 'DO', 'ELSE', 'BEGIN',
    'OF', 'TO', 'DOWNTO');
var
  L, C, Depth: Integer;
  Ch: Char;

  // The masked character at a position; the line break reads as a blank,
  // which is what lets a span run over several lines (the reported case
  // was five).
  function At(ALine, ACol: Integer): Char;
  begin
    if (ALine < 0) or (ALine > High(AMasked)) or (ACol < 0) then Exit(#0);
    if ACol >= Length(AMasked[ALine]) then Exit(' ');
    Result := AMasked[ALine][ACol + 1];
  end;

  function StepBack(var ALine, ACol: Integer): Boolean;
  begin
    Dec(ACol);
    while ACol < 0 do
    begin
      Dec(ALine);
      if ALine < 0 then Exit(False);
      ACol := Length(AMasked[ALine]);        // the line break itself
    end;
    Result := True;
  end;

  function RawAt(ALine, ACol: Integer): Char;
  begin
    if (ALine < 0) or (ALine > High(ALines)) or (ACol < 0)
      or (ACol >= Length(ALines[ALine])) then Exit(' ');
    Result := ALines[ALine][ACol + 1];
  end;

  // The first / last position of the span, taken from the RAW line: a
  // string literal is blank in the mask, so the mask cannot say where an
  // expression that starts with one begins.
  function SkipBlanksForward(var ALine, ACol: Integer; AStopL, AStopC: Integer): Boolean;
  begin
    while (ALine < AStopL) or ((ALine = AStopL) and (ACol <= AStopC)) do
    begin
      if not CharInSet(RawAt(ALine, ACol), [' ', #9]) then Exit(True);
      Inc(ACol);
      if ACol >= Length(ALines[ALine]) then
      begin
        Inc(ALine);
        ACol := 0;
      end;
    end;
    Result := False;
  end;

  function WordsAreClean: Boolean;
  var
    W: string;
    D, I: Integer;
  begin
    Result := True;
    W := '';
    D := 0;
    var Li := ASpan.StartLine;
    var Co := ASpan.StartCol;
    while (Li < ASpan.EndLine) or ((Li = ASpan.EndLine) and (Co <= ASpan.EndCol)) do
    begin
      var K := At(Li, Co);
      if IsIdentChar(K) then W := W + K
      else
      begin
        if W <> '' then
        begin
          if D = 0 then
            for I := Low(Stoppers) to High(Stoppers) do
              if SameText(W, Stoppers[I]) then
              begin
                AWhy := 'the expression contains "' + W + '" - a cast around '
                  + 'all of it would change what it means';
                Exit(False);
              end;
          W := '';
        end;
        if CharInSet(K, ['(', '[']) then Inc(D)
        else if CharInSet(K, [')', ']']) then Dec(D);
      end;
      Inc(Co);
      if Co > Length(AMasked[Li]) then
      begin
        Inc(Li);
        Co := 0;
      end;
    end;
    if (W <> '') and (D = 0) then
      for I := Low(Stoppers) to High(Stoppers) do
        if SameText(W, Stoppers[I]) then
        begin
          AWhy := 'the expression contains "' + W + '"';
          Exit(False);
        end;
  end;

begin
  Result := False;
  ASpan := Default(TStringCastSpan);
  AWhy := '';
  if Length(AMasked) <> Length(ALines) then
  begin
    AWhy := 'the masked copy does not belong to these lines';
    Exit;
  end;
  if (ADiagLine < 0) or (ADiagLine > High(ALines)) then
  begin
    AWhy := 'the diagnostic names a line this unit does not have';
    Exit;
  end;

  // The terminator is what the measurement says it is. A condition reports
  // at its "then" / "do", and there the cast belongs around one operand -
  // which the message does not identify, so those are not ours.
  Ch := At(ADiagLine, ADiagCol);
  if not CharInSet(Ch, [';', ')', ',']) then
  begin
    AWhy := 'the diagnostic does not point at the end of an expression this '
      + 'fix can delimit (a condition reports at its "then" or "do", where '
      + 'the cast would have to go around one operand)';
    Exit;
  end;

  L := ADiagLine;
  C := ADiagCol;
  Depth := 0;
  while True do
  begin
    if not StepBack(L, C) then
    begin
      AWhy := 'nothing bounds the expression in front of it';
      Exit;
    end;
    // An expression this long is no longer one somebody wants wrapped in a
    // cast, and an odd position must not walk a whole unit backwards.
    if ADiagLine - L > MaxCastSpanLines then
    begin
      AWhy := Format('no boundary within %d lines before it',
        [MaxCastSpanLines]);
      Exit;
    end;
    Ch := At(L, C);
    if CharInSet(Ch, [')', ']']) then Inc(Depth)
    else if CharInSet(Ch, ['(', '[']) then
    begin
      if Depth = 0 then Break;                  // the list / paren opens here
      Dec(Depth);
    end
    else if Depth > 0 then Continue             // inside brackets: anything
    else if CharInSet(Ch, [';', ',']) then Break
    else if Ch = '=' then
    begin
      // ':=' opens an assignment, a bare '=' is a comparison
      var PL := L;
      var PC := C;
      // the boundary is the '=' itself - the span starts behind it, not
      // behind the ':' (which would take the '=' into the expression)
      if StepBack(PL, PC) and (At(PL, PC) = ':') then Break;
      AWhy := 'the value is one side of a comparison - the cast belongs '
        + 'around that operand, and the message does not say which one';
      Exit;
    end
    else if IsIdentChar(Ch) or CharInSet(Ch, ['+', '.', '^', '#', '$', ' ', #9]) then
      Continue
    else
    begin
      AWhy := 'an operator this fix does not read as part of a string '
        + 'expression: "' + Ch + '"';
      Exit;
    end;
  end;

  // (L, C) is the boundary - the span is what follows it, trimmed.
  ASpan.StartLine := L;
  ASpan.StartCol := C + 1;
  if ASpan.StartCol > Length(ALines[L]) then
  begin
    ASpan.StartLine := L + 1;
    ASpan.StartCol := 0;
  end;
  var EL := ADiagLine;
  var EC := ADiagCol - 1;
  while (EC < 0) or CharInSet(RawAt(EL, EC), [' ', #9]) do
  begin
    Dec(EC);
    while EC < 0 do
    begin
      Dec(EL);
      if (EL < 0) or (EL < ASpan.StartLine) then
      begin
        AWhy := 'the expression is empty';
        Exit;
      end;
      EC := Length(ALines[EL]) - 1;
    end;
  end;
  if not SkipBlanksForward(ASpan.StartLine, ASpan.StartCol, EL, EC) then
  begin
    AWhy := 'the expression is empty';
    Exit;
  end;
  ASpan.EndLine := EL;
  ASpan.EndCol := EC;
  if (ASpan.EndLine < ASpan.StartLine)
    or ((ASpan.EndLine = ASpan.StartLine) and (ASpan.EndCol < ASpan.StartCol)) then
  begin
    AWhy := 'the expression is empty';
    Exit;
  end;
  if not WordsAreClean then Exit;
  Result := True;
end;

function PlanQuickFixText(const AContent: string; const AFix: TQuickFix;
  AUnitChoice: Integer; out ANewContent: string): Boolean;
var
  Lines: TArray<string>;

  // The exact inverse of SplitContentLines - a trailing empty element IS
  // the file's final line break, so nothing is added and nothing is lost.
  function Joined: string;
  begin
    Result := JoinContentLines(Lines, AContent);
  end;

  function ReplaceToken(ALine0, ACol0, ALen: Integer; const ANew: string): Boolean;
  var
    L: string;
  begin
    Result := False;
    if (ALine0 < 0) or (ALine0 > High(Lines)) then Exit;
    L := Lines[ALine0];
    if ACol0 + ALen > Length(L) then Exit;          // stale buffer
    Lines[ALine0] := Copy(L, 1, ACol0) + ANew + Copy(L, ACol0 + ALen + 1, MaxInt);
    Result := True;
  end;

  procedure InsertText(ABefore0: Integer; const AText: string);
  var
    Ins: TArray<string>;
  begin
    Ins := SplitContentLines(AText);
    if (Length(Ins) > 0) and (Ins[High(Ins)] = '') then
      SetLength(Ins, Length(Ins) - 1);
    Insert(Ins, Lines, ABefore0);
  end;

begin
  Result := False;
  ANewContent := '';
  Lines := SplitContentLines(AContent);
  case AFix.Kind of
    qfAddUnit:
      begin
        if (AUnitChoice < 0) or (AUnitChoice > High(AFix.UnitNames)) then
          AUnitChoice := 0;
        if AUnitChoice > High(AFix.UnitNames) then Exit;
        Result := PlanAddUnitToUsesText(AContent, AFix.UnitNames[AUnitChoice],
          AFix.Section, ANewContent);
        Exit;
      end;
    qfRemoveUses:
      begin
        Result := PlanRemoveUnitFromUsesText(AContent, AFix.OldUnit, ANewContent);
        Exit;
      end;
    qfRemovePrivate:
      begin
        // the preview shows both removals; the APPLIER still asks first
        var Info := Default(TPrivateMember);
        if not FindRemovablePrivate(AContent, AFix.Line, AFix.Identifier, Info) then Exit;
        ANewContent := RemovePrivateMemberText(AContent, Info);
        Result := ANewContent <> AContent;
        Exit;
      end;
    qfRenameIdent, qfFixUsesName:
      if not ReplaceToken(AFix.Line, AFix.Col, AFix.TokenLen, AFix.NewText) then Exit;
    qfInsertSemi:
      begin
        if (AFix.AuxLine < 0) or (AFix.AuxLine > High(Lines)) then Exit;
        var SL0 := Lines[AFix.AuxLine];
        if (AFix.Col < 0) or (AFix.Col + 1 > Length(SL0)) then Exit;
        // the marked character must still end a statement and nothing may
        // already follow it
        if CharInSet(SL0[AFix.Col + 1], [' ', #9, ';', ',']) then Exit;
        if (AFix.Col + 2 <= Length(SL0)) and (SL0[AFix.Col + 2] = ';') then Exit;
        Lines[AFix.AuxLine] := Copy(SL0, 1, AFix.Col + 1) + ';' +
          Copy(SL0, AFix.Col + 2, MaxInt);
      end;
    qfInitVar:
      begin
        if (AFix.AuxLine < 0) or (AFix.AuxLine >= High(Lines)) then Exit;
        if not SameText(Trim(StripLineComment(Lines[AFix.AuxLine])), 'begin') then Exit;
        InsertText(AFix.AuxLine + 1, AFix.NewText + sLineBreak);
      end;
    qfRemoveAssign:
      begin
        if (AFix.NewText = '') or (AFix.Line < 0) or (AFix.Line > High(Lines)) then Exit;
        if Trim(StripLineComment(Lines[AFix.Line])) <> AFix.NewText then Exit;
        if IsSoleBranchStatement(Lines, AFix.Line) then Exit;
        Delete(Lines, AFix.Line, 1);
      end;
    qfRemoveToken:
      begin
        if (AFix.Identifier = '') or (AFix.Line < 0) or (AFix.Line > High(Lines)) then Exit;
        var TL := Lines[AFix.Line];
        if TL <> AFix.NewText then Exit;              // buffer changed
        var StartP := AFix.Col + 1;                   // 1-based
        if (StartP < 1) or (StartP + Length(AFix.Identifier) - 1 > Length(TL)) then Exit;
        if not SameText(Copy(TL, StartP, Length(AFix.Identifier)), AFix.Identifier) then Exit;
        var EndP := StartP + Length(AFix.Identifier) - 1;
        while (StartP > 1) and CharInSet(TL[StartP - 1], [' ', #9]) do Dec(StartP);
        var NewL := Copy(TL, 1, StartP - 1) + Copy(TL, EndP + 1, MaxInt);
        if Trim(NewL) = '' then
          Delete(Lines, AFix.Line, 1)
        else
          Lines[AFix.Line] := NewL;
      end;
    qfRemoveVar:
      begin
        if (AFix.Line < 0) or (AFix.Line > High(Lines)) then Exit;
        var VL := Lines[AFix.Line];
        var VS := StripLineComment(VL);
        if Pos(':=', VS) > 0 then Exit;               // initialized inline var
        var ColonP := Pos(':', VS);
        if ColonP <= 1 then Exit;
        var NamesPart := Trim(Copy(VS, 1, ColonP - 1));
        var RestPart := Copy(VL, ColonP, MaxInt);     // ': type;' + comment
        var HadVar := StartsText('var ', NamesPart);
        if HadVar then NamesPart := Trim(Copy(NamesPart, 5, MaxInt));
        var Kept: TArray<string> := nil;
        var FoundName := False;
        for var N in NamesPart.Split([',']) do
        begin
          var Nm := Trim(N);
          if Nm = '' then Continue;
          if SameText(Nm, AFix.Identifier) then
            FoundName := True
          else
            Kept := Kept + [Nm];
        end;
        if not FoundName then Exit;
        if Length(Kept) > 0 then
          Lines[AFix.Line] := Copy(VL, 1, Length(VL) - Length(TrimLeft(VL))) +
            IfThen(HadVar, 'var ') + string.Join(', ', Kept) + RestPart
        else
        begin
          // the only name on the line -> the line goes, and a 'var' keyword
          // line left without any declaration goes with it
          var PrevIdx := AFix.Line - 1;
          while (PrevIdx >= 0) and (Trim(Lines[PrevIdx]) = '') do Dec(PrevIdx);
          var NextIdx := AFix.Line + 1;
          while (NextIdx <= High(Lines)) and (Trim(Lines[NextIdx]) = '') do Inc(NextIdx);
          var DropVarLine := not HadVar and (PrevIdx >= 0) and
            SameText(Trim(StripLineComment(Lines[PrevIdx])), 'var') and
            ((NextIdx > High(Lines)) or not LooksLikeVarDeclLine(Lines[NextIdx]));
          Delete(Lines, AFix.Line, 1);
          if DropVarLine then Delete(Lines, PrevIdx, 1);
        end;
      end;
    qfAddReintroduce:
      begin
        if (AFix.Line < 0) or (AFix.Line > High(Lines)) then Exit;
        var RL := Lines[AFix.Line];
        var RS := StripLineComment(RL);
        if Pos('REINTRODUCE', UpperCase(RS)) > 0 then Exit;
        var Depth := 0;
        var SemiP := 0;
        for var I := 1 to Length(RS) do
          case RS[I] of
            '(', '[': Inc(Depth);
            ')', ']': if Depth > 0 then Dec(Depth);
            ';': if Depth = 0 then
              begin
                SemiP := I;
                Break;
              end;
          end;
        if SemiP = 0 then Exit;
        Lines[AFix.Line] := Copy(RL, 1, SemiP) + ' reintroduce;' +
          Copy(RL, SemiP + 1, MaxInt);
      end;
    qfStringCast:
      begin
        // The span is RE-DERIVED from the diagnostic against the buffer as
        // it is NOW, never stored: a line that moved cannot make this write
        // somewhere else, and a shape that no longer fits simply refuses.
        if AFix.NewText = '' then Exit;
        var Span: TStringCastSpan;
        var Why: string;
        if not PlanStringCastSpan(Lines, MaskCommentsAndStrings(Lines),
          AFix.DiagLine, AFix.DiagCol, Span, Why) then Exit;
        // the closing paren FIRST: on one line it sits behind the start, so
        // the start position stays valid either way
        var EL := Lines[Span.EndLine];
        if Span.EndCol + 1 > Length(EL) then Exit;
        Lines[Span.EndLine] := Copy(EL, 1, Span.EndCol + 1) + ')'
          + Copy(EL, Span.EndCol + 2, MaxInt);
        var SL := Lines[Span.StartLine];
        if Span.StartCol > Length(SL) then Exit;
        Lines[Span.StartLine] := Copy(SL, 1, Span.StartCol) + AFix.NewText
          + '(' + Copy(SL, Span.StartCol + 1, MaxInt);
        ANewContent := Joined;
        Result := True;
        Exit;
      end;
    qfDeclareVar, qfDeclareInlineVar:
      begin
        if (AFix.Line < 0) or (AFix.Line > High(Lines)) then Exit;
        var DS := Lines[AFix.Line];
        // stale guard: the identifier still starts the assignment
        var DIdent := Copy(DS, AFix.Col + 1, AFix.TokenLen);
        if not SameText(DIdent, AFix.Identifier) then Exit;
        if Trim(Copy(DS, 1, AFix.Col)) <> '' then Exit;
        if not TrimLeft(Copy(DS, AFix.Col + AFix.TokenLen + 1, MaxInt)).StartsWith(':=') then Exit;
        if AFix.Kind = qfDeclareInlineVar then
        begin
          // With a known type the inline form states it - an inferred
          // "var X := ..." is what the user asked NOT to be the only
          // option (2.18.0).
          var INew := 'var ' + DIdent;
          if Trim(AFix.NewText) <> '' then
            INew := INew + ': ' + Trim(AFix.NewText);
          if not ReplaceToken(AFix.Line, AFix.Col, AFix.TokenLen, INew) then Exit;
        end
        else
        begin
          var InsLine: Integer;
          var DText: string;
          if not PlanLocalVarDecl(Lines, AFix.Line,
            LocalDeclScopeLine(Lines, AFix.Line), DIdent, AFix.NewText,
            InsLine, DText) then Exit;
          InsertText(InsLine, DText);
        end;
      end;
    qfAlignDeclToImpl:
      begin
        var ImplLine0 := FindImplementationOfDecl(Lines, AFix.Line);
        if ImplLine0 < 0 then Exit;
        var Aligned: TArray<string>;
        if not PlanDeclToImplAlign(Lines, AFix.Line, ImplLine0, Aligned) then Exit;
        Lines := Aligned;
      end;
  else
    // qfAlignHeader / qfImplStub / qfClassStub / qfImplIntfMethod generate
    // code from a header elsewhere in the file - their appliers stay
    Exit;
  end;
  ANewContent := Joined;
  if AFix.FollowUpUnit <> '' then
  begin
    var WithUnit: string;
    if PlanAddUnitToUsesText(ANewContent, AFix.FollowUpUnit, AFix.Section, WithUnit) then
      ANewContent := WithUnit;
  end;
  Result := ANewContent <> AContent;
end;

// Writes what the planner produced - one minimal edit for the whole fix.
function WritePlannedFix(const AFile, AOld, ANew: string): Boolean;
var
  SL: TStringList;
begin
  Result := False;
  if ANew = AOld then Exit;
  SL := TStringList.Create;
  try
    SL.Text := ANew;
    Result := ApplyLinesMinimal(AFile, SL, AOld);
  finally
    SL.Free;
  end;
end;

// Executes one quick fix. AUnitChoice picks the candidate unit for
// qfAddUnit (index into UnitNames).
const
  // everything PlanQuickFixText can express as text - one read, one write
  PlannedFixKinds = [qfRenameIdent, qfFixUsesName, qfInsertSemi, qfInitVar,
    qfRemoveAssign, qfRemoveToken, qfRemoveVar, qfAddReintroduce,
    qfDeclareVar, qfDeclareInlineVar, qfAlignDeclToImpl, qfStringCast];

function ApplyQuickFix(const AFile: string; const AFix: TQuickFix;
  AUnitChoice: Integer): Boolean;
var
  Content, NewContent: string;
begin
  Result := False;
  if AFix.Kind in PlannedFixKinds then
  begin
    if (Editor = nil) or not ReadCurrentContent(AFile, Content) then Exit;
    if not PlanQuickFixText(Content, AFix, AUnitChoice, NewContent) then Exit;
    Exit(WritePlannedFix(AFile, Content, NewContent));
  end;
  case AFix.Kind of
    qfAddUnit:
      begin
        if (AUnitChoice < 0) or (AUnitChoice > High(AFix.UnitNames)) then
          AUnitChoice := 0;
        if AUnitChoice > High(AFix.UnitNames) then Exit;
        Result := AddUnitToUses(AFile, AFix.UnitNames[AUnitChoice], AFix.Section);
      end;
    qfRemoveUses:
      Result := RemoveUnitFromUses(AFile, AFix.OldUnit);
    qfAlignHeader:
      if AFix.AuxLine > 0 then
      begin
        // anchored at the DECLARATION: find its implementation again in the
        // current buffer rather than trusting a line number from the list
        var Cur: string;
        Result := False;
        if ReadCurrentContent(AFile, Cur) then
        begin
          var Impl := FindImplementationOfDecl(SplitContentLines(Cur), AFix.Line);
          if Impl > 0 then Result := AlignImplHeaderToDecl(AFile, Impl);
        end;
      end
      else
        Result := AlignImplHeaderToDecl(AFile, AFix.Line);
    qfImplStub:
      Result := CreateImplStub(AFile, AFix.Line);
    qfClassStub:
      Result := CreateClassStub(AFile, AFix.Identifier, AFix.Line);
    qfImplIntfMethod:
      Result := ImplementInterfaceMethods(AFile, AFix.Line, AFix.NewText.Split([#10]));
    qfRemovePrivate:
      begin
        var Info := Default(TPrivateMember);
        Info.Name := AFix.Identifier;
        Info.TypeName := AFix.OldUnit;
        Info.DeclLine := AFix.Line;
        Info.DeclText := AFix.NewText;
        Result := RemoveUnusedPrivate(AFile, Info);
      end;
  end;
end;

// ---------------------------------------------------------------------------
//  Batch: several fixes of one unit in one go
// ---------------------------------------------------------------------------

function QuickFixKindText(AKind: TQuickFixKind): string;
const
  Texts: array[TQuickFixKind] of string = ('Add unit to uses', 'Did you mean ...',
    'Fix uses entry', 'Remove uses entry', 'Align implementation header',
    'Remove unused variable', 'Insert missing ;', 'Initialize variable',
    'Remove dead assignment', 'Add reintroduce', 'Create implementation stub',
    'Create class stub', 'Remove stray token', 'Remove unused private member',
    'Declare variable', 'Declare inline variable', 'Implement interface method',
    'Align declaration with implementation', 'Make the string cast explicit');
begin
  Result := Texts[AKind];
end;

function IsUsesFix(AKind: TQuickFixKind): Boolean;
begin
  // edits the uses clause by unit NAME - no position to keep valid
  Result := AKind in [qfAddUnit, qfRemoveUses];
end;

function OrderFixesForBatch(const AFixes: TArray<TQuickFix>): TArray<TQuickFix>;
begin
  Result := Copy(AFixes);
  TArray.Sort<TQuickFix>(Result, TComparer<TQuickFix>.Construct(
    function(const L, R: TQuickFix): Integer
    begin
      // positional fixes first, bottom-up; uses fixes last
      Result := Ord(IsUsesFix(L.Kind)) - Ord(IsUsesFix(R.Kind));
      if Result = 0 then Result := R.Line - L.Line;
      if Result = 0 then Result := R.Col - L.Col;
    end));
end;

function RelocateFixLine(const ALines: TArray<string>; const AAnchor: string;
  AOldLine, ADelta: Integer): Integer;
begin
  if (AOldLine >= 0) and (AOldLine <= High(ALines)) and (ALines[AOldLine] = AAnchor) then
    Exit(AOldLine);
  var Shifted := AOldLine + ADelta;
  if (ADelta <> 0) and (Shifted >= 0) and (Shifted <= High(ALines)) and
     (ALines[Shifted] = AAnchor) then
    Exit(Shifted);
  for var D := 1 to 60 do
  begin
    if (AOldLine - D >= 0) and (AOldLine - D <= High(ALines)) and
       (ALines[AOldLine - D] = AAnchor) then
      Exit(AOldLine - D);
    if (AOldLine + D <= High(ALines)) and (AOldLine + D >= 0) and
       (ALines[AOldLine + D] = AAnchor) then
      Exit(AOldLine + D);
  end;
  Result := -1;
end;

function ApplyQuickFixBatch(const AFile: string; const AFixes: TArray<TQuickFix>;
  const ACheck: TQuickFixBatchCheck; out AReport: string): Integer;

  function CurrentLines: TArray<string>;
  var
    C: string;
  begin
    if not ((Editor <> nil) and Editor.ReadEditorContent(AFile, C)) then
      try
        C := ReadDelphiFile(AFile);
      except
        C := '';
      end;
    Result := SplitContentLines(C);
  end;

  procedure Skip(const AFix: TQuickFix; const AWhy: string);
  begin
    AReport := AReport + Format('line %d: %s - %s', [AFix.Line + 1, AFix.Caption, AWhy]) +
      sLineBreak;
  end;

var
  Ordered: TArray<TQuickFix>;
  Anchors, AuxAnchors: TArray<string>;
begin
  Result := 0;
  AReport := '';
  Ordered := OrderFixesForBatch(AFixes);
  var Start := CurrentLines;
  var StartCount := Length(Start);
  SetLength(Anchors, Length(Ordered));
  SetLength(AuxAnchors, Length(Ordered));
  for var I := 0 to High(Ordered) do
  begin
    if (Ordered[I].Line >= 0) and (Ordered[I].Line <= High(Start)) then
      Anchors[I] := Start[Ordered[I].Line];
    if (Ordered[I].AuxLine > 0) and (Ordered[I].AuxLine <= High(Start)) then
      AuxAnchors[I] := Start[Ordered[I].AuxLine];
  end;
  for var I := 0 to High(Ordered) do
  begin
    var Fix := Ordered[I];
    if (Fix.Kind = qfAddUnit) and (Length(Fix.UnitNames) <> 1) then
    begin
      Skip(Fix, Format('%d candidate units - choose one in the quick-fix popup',
        [Length(Fix.UnitNames)]));
      Continue;
    end;
    if Assigned(ACheck) then
    begin
      var Why := ACheck(Fix);
      if Why <> '' then
      begin
        Skip(Fix, Why);
        Continue;
      end;
    end;
    if not IsUsesFix(Fix.Kind) then
    begin
      // an earlier fix of the batch may have moved this one's lines
      var Cur := CurrentLines;
      var Delta := Length(Cur) - StartCount;
      var NewLine := RelocateFixLine(Cur, Anchors[I], Fix.Line, Delta);
      if NewLine < 0 then
      begin
        Skip(Fix, 'its line changed while the batch ran - apply it on its own');
        Continue;
      end;
      var Shift := NewLine - Fix.Line;
      Fix.Line := NewLine;
      if (Fix.AuxLine > 0) and (AuxAnchors[I] <> '') then
      begin
        var NewAux := RelocateFixLine(Cur, AuxAnchors[I], Fix.AuxLine + Shift, 0);
        if NewAux < 0 then
        begin
          Skip(Fix, 'its line changed while the batch ran - apply it on its own');
          Continue;
        end;
        Fix.AuxLine := NewAux;
      end;
    end;
    if ApplyQuickFix(AFile, Fix, 0) then
      Inc(Result)
    else
      Skip(Fix, 'the code there no longer matches');
  end;
end;

// ---------------------------------------------------------------------------
//  Caret-anchored quick-fix chooser popup (VS-like)
// ---------------------------------------------------------------------------
//
// Lists the concrete fix ACTIONS for one source line: a qfAddUnit fix
// expands into one row per candidate unit; every other fix is one row.
// Double-click / Enter applies the selected action, Escape / clicking
// elsewhere cancels. The Section button switches the target uses section
// of the add-unit rows.

type
  TQuickFixAction = record
    Caption: string;
    FixIdx: Integer;      // index into FFixes
    UnitChoice: Integer;  // candidate-unit index for qfAddUnit, else -1
  end;

  TQuickFixPopup = class(TForm)
  private
    FFile: string;
    FFixes: TArray<TQuickFix>;
    FActions: TArray<TQuickFixAction>;
    FSection: TUsesSection;   // current target of the add-unit rows
    FHasUsesRows: Boolean;
    FLbl: TLabel;
    FList: TListBox;
    FSecBtn: TButton;
    FApplyBtn: TButton;
    /// <summary>Arms the close-on-deactivate handler AFTER the popup has
    ///  settled on screen: showing a THEMED form makes the IDE attach its
    ///  style hook, which can recreate/deactivate the window right after
    ///  the first Show - an immediately-armed OnDeactivate then Closed
    ///  (caFree!) the popup before the user ever saw it.</summary>
    FArmDeactivate: TTimer;
    procedure DoArmDeactivate(Sender: TObject);
    procedure RebuildActions;
    procedure DoApply(Sender: TObject);
    procedure DoToggleSection(Sender: TObject);
    procedure DoDeactivate(Sender: TObject);
    procedure DoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure DoPopupClose(Sender: TObject; var Action: TCloseAction);
  public
    constructor CreatePopup(const AFile: string; const AFixes: TArray<TQuickFix>);
    procedure ShowAt(const APt: TPoint);
  end;

constructor TQuickFixPopup.CreatePopup(const AFile: string;
  const AFixes: TArray<TQuickFix>);
var
  OnlyIdent: string;
  OnlyAdds: Boolean;
begin
  inherited CreateNew(nil);
  // Unowned and with a 250 ms timer of its own, this window used to
  // survive a package unload with every handler pointing into unmapped
  // code (audit #37, L3s). Tracked, so the finalization closes it.
  TrackPluginForm(Self);
  FFile := AFile;
  FFixes := AFixes;
  BorderStyle := bsNone;
  FormStyle := fsStayOnTop;
  Color := GetThemedColor(clWindow);
  Width := 380;
  KeyPreview := True;
  // OnDeactivate is armed DEFERRED in ShowAt - see FArmDeactivate.
  OnKeyDown := DoKeyDown;
  OnClose := DoPopupClose;

  FArmDeactivate := TTimer.Create(Self);
  FArmDeactivate.Enabled := False;
  FArmDeactivate.Interval := 250;
  FArmDeactivate.OnTimer := DoArmDeactivate;

  // Section default + row kinds.
  FSection := usImplementation;
  FHasUsesRows := False;
  OnlyAdds := True;
  OnlyIdent := '';
  for var F in FFixes do
    if F.Kind = qfAddUnit then
    begin
      if not FHasUsesRows then FSection := F.Section;
      FHasUsesRows := True;
      if OnlyIdent = '' then OnlyIdent := F.Identifier;
    end
    else
      OnlyAdds := False;

  // Explicit Top values BEFORE Align: with several alTop controls the VCL
  // stacks them by their current position, so without this the last-created
  // control (the button panel) would end up on top.
  FLbl := TLabel.Create(Self);
  FLbl.Parent := Self;
  FLbl.Top := 0;
  FLbl.Align := alTop;
  FLbl.AlignWithMargins := True;
  if OnlyAdds and (OnlyIdent <> '') then
    FLbl.Caption := Format('Add unit for "%s":', [OnlyIdent])
  else
    FLbl.Caption := 'Quick fixes:';

  FList := TListBox.Create(Self);
  FList.Parent := Self;
  FList.Top := 50;
  FList.Align := alTop;
  FList.Height := 90;
  FList.AlignWithMargins := True;
  FList.OnDblClick := DoApply;   // double-click = apply straight away

  var Panel := TPanel.Create(Self);
  Panel.Parent := Self;
  Panel.Top := 200;
  Panel.Align := alTop;
  Panel.BevelOuter := bvNone;
  Panel.Height := 34;

  FSecBtn := TButton.Create(Self);
  FSecBtn.Parent := Panel;
  FSecBtn.Align := alLeft;
  FSecBtn.Width := 150;
  FSecBtn.AlignWithMargins := True;
  FSecBtn.OnClick := DoToggleSection;
  FSecBtn.Visible := FHasUsesRows;

  FApplyBtn := TButton.Create(Self);
  FApplyBtn.Parent := Panel;
  FApplyBtn.Align := alRight;
  FApplyBtn.Width := 80;
  FApplyBtn.AlignWithMargins := True;
  FApplyBtn.Caption := 'Apply';
  FApplyBtn.Default := True;
  FApplyBtn.OnClick := DoApply;

  RebuildActions;
  ClientHeight := FLbl.Height + FList.Height + Panel.Height + 20;
  EnableThemes(Self);
end;

procedure TQuickFixPopup.RebuildActions;
var
  Sel, I, U: Integer;
  A: TQuickFixAction;
begin
  Sel := FList.ItemIndex;
  FActions := nil;
  FList.Items.BeginUpdate;
  try
    FList.Items.Clear;
    for I := 0 to High(FFixes) do
      for U := 0 to QuickFixActionCount(FFixes[I]) - 1 do
      begin
        if FFixes[I].Kind = qfAddUnit then A.UnitChoice := U
        else A.UnitChoice := -1;
        A.Caption := QuickFixActionCaption(FFixes[I], A.UnitChoice, FSection);
        A.FixIdx := I;
        FActions := FActions + [A];
        FList.Items.Add(A.Caption);
      end;
  finally
    FList.Items.EndUpdate;
  end;
  if FList.Items.Count > 0 then
  begin
    if (Sel >= 0) and (Sel < FList.Items.Count) then
      FList.ItemIndex := Sel
    else
      FList.ItemIndex := 0;
  end;
  FSecBtn.Caption := 'Section: ' + SectionName(FSection);
end;

procedure TQuickFixPopup.DoToggleSection(Sender: TObject);
begin
  if FSection = usInterface then FSection := usImplementation
  else FSection := usInterface;
  for var I := 0 to High(FFixes) do
    if FFixes[I].Kind = qfAddUnit then
      FFixes[I].Section := FSection;
  RebuildActions;
end;

procedure TQuickFixPopup.DoApply(Sender: TObject);
var
  A: TQuickFixAction;
  Ok: Boolean;
begin
  // The ARM TIMER off first (audit #37, M29): picking a fix within 250 ms
  // of the popup opening and then pumping messages (the availability
  // question, a failure box) let DoArmDeactivate re-arm OnDeactivate,
  // which closes the popup - caFree - inside that modal loop, while this
  // method goes on using FFixes / FFile of a freed object.
  FArmDeactivate.Enabled := False;
  if (FList.ItemIndex < 0) or (FList.ItemIndex > High(FActions)) then Exit;
  A := FActions[FList.ItemIndex];
  // Browsing-path-only units: offer to make them project-visible first
  // (the availability dialog deactivates us - detach the close handler).
  if (FFixes[A.FixIdx].Kind = qfAddUnit)
    and (A.UnitChoice >= 0)
    and (A.UnitChoice <= High(FFixes[A.FixIdx].UnitNames)) then
  begin
    OnDeactivate := nil;
    if not EnsureUnitAvailable(FFixes[A.FixIdx].UnitNames[A.UnitChoice], FFile) then
    begin
      Close;   // user cancelled - no message
      Exit;
    end;
  end;
  // The FOLLOW-UP unit of a rename / declare fix ("(+ uses X)") is written
  // by the planner and went through no gate at all, so a unit only the
  // BROWSING path can see was added and the unit then did not compile
  // (audit #37, L3p).
  if FFixes[A.FixIdx].FollowUpUnit <> '' then
  begin
    OnDeactivate := nil;
    if not EnsureUnitAvailable(FFixes[A.FixIdx].FollowUpUnit, FFile) then
    begin
      Close;
      Exit;
    end;
  end;
  Ok := ApplyQuickFix(FFile, FFixes[A.FixIdx], A.UnitChoice);
  if not Ok then
  begin
    // ORDER MATTERS: the message must come BEFORE Close. Close triggers
    // caFree (deferred CM_RELEASE); a modal ShowMessage AFTER it pumps
    // messages, the release executes, and the VCL then returns into the
    // mouse handlers of the FREED listbox (observed AV on double-click).
    // Also detach OnDeactivate first - the message box deactivates us and
    // the handler would Close (and thereby free) us mid-pump.
    OnDeactivate := nil;
    ShowThemedMessage('The fix could not be applied (the target may already be ' +
      'in place, or the affected code could not be rewritten safely - ' +
      'e.g. IFDEFs inside a uses clause, or an ambiguous overload).');
  end;
  Close;
end;

procedure TQuickFixPopup.DoDeactivate(Sender: TObject);
begin
  Close;
end;

procedure TQuickFixPopup.DoArmDeactivate(Sender: TObject);
begin
  FArmDeactivate.Enabled := False;
  OnDeactivate := DoDeactivate;
  // The user may have clicked elsewhere during the unarmed window - the
  // Deactivate event for that is gone, so check the actual focus state.
  if GetActiveWindow <> Handle then
    Close;
end;

procedure TQuickFixPopup.DoKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if Key = VK_ESCAPE then Close;
end;

procedure TQuickFixPopup.DoPopupClose(Sender: TObject; var Action: TCloseAction);
begin
  // Non-modal, owner-less popup: Close alone would only hide it and leak
  // one instance per use. caFree releases it safely (deferred CM_RELEASE).
  Action := caFree;
end;

procedure TQuickFixPopup.ShowAt(const APt: TPoint);
begin
  // Keep the popup on the visible work area.
  var R := WorkAreaAt(APt);
  Left := Max(R.Left, Min(APt.X, R.Right - Width - 4));
  Top := Max(R.Top, Min(APt.Y, R.Bottom - Height - 4));
  Show;
  FArmDeactivate.Enabled := True;   // arm close-on-deactivate deferred
end;

// True when the focused window is a code editor we know how to anchor to:
// the IDE's editor class is 'TEditControl', the standalone's is a TMemo.
// Everything else (Structure pane, Object Inspector, ...) has no usable
// text caret - GetCaretPos would return garbage for those.
function FocusedEditorWindow(out AWnd: HWND): Boolean;
var
  Cls: array[0..63] of Char;
  ClsName: string;
begin
  Result := False;
  AWnd := GetFocus;
  if AWnd = 0 then Exit;
  if GetClassName(AWnd, Cls, Length(Cls)) = 0 then Exit;
  ClsName := string(Cls);
  Result := SameText(ClsName, 'TEditControl') or SameText(ClsName, 'TMemo');
end;

// Caret position of the focused EDITOR, in screen coordinates. False when
// the focus is not on an editor or the caret lies outside the visible
// client area (e.g. its line has been scrolled out of view).
function CaretScreenPos(out APt: TPoint): Boolean;
var
  H: HWND;
  P: TPoint;
  R: TRect;
begin
  Result := False;
  if not FocusedEditorWindow(H) then Exit;
  if not GetCaretPos(P) then Exit;
  if not GetClientRect(H, R) then Exit;
  if not PtInRect(R, P) then Exit;
  ClientToScreen(H, P);
  Inc(P.Y, 18);   // just below the caret line
  APt := P;
  Result := True;
end;

// Anchor for a hint of AHeight pixels ABOVE the caret line. Code
// completion (the IDE's and ours) drops DOWN from the caret, so anything
// placed there covers its first entry - above the line nothing else
// appears. False when there is no room (caret on the first visible
// line); the caller then falls back to the position below.
function CaretAbovePos(AHeight: Integer; out APt: TPoint): Boolean;
var
  H: HWND;
  P: TPoint;
  R, WndR: TRect;
  Top: Integer;
begin
  Result := False;
  if not FocusedEditorWindow(H) then Exit;
  if not GetCaretPos(P) then Exit;
  if not GetClientRect(H, R) then Exit;
  if not PtInRect(R, P) then Exit;
  ClientToScreen(H, P);            // P.Y = top of the caret line
  Top := P.Y - AHeight - 2;
  // Stay inside the editor window - otherwise the hint would float over
  // the tab bar or the toolbar.
  if not GetWindowRect(H, WndR) then Exit;
  if (Top < WndR.Top) or (Top < WorkAreaAt(P).Top) then Exit;
  APt := TPoint.Create(P.X, Top);
  Result := True;
end;

// ---------------------------------------------------------------------------
//  Batch dialog
// ---------------------------------------------------------------------------

type
  TAutoImportDialog = class(TForm)
  private
    FFile: string;
    FItems: TArray<TMissingIdent>;
    FSel: TArray<Integer>;      // chosen unit index per row
    FSecSel: TArray<TUsesSection>;
    FList: TListView;
    FCombo: TComboBox;
    FRadio: TRadioGroup;
    FBtnApply: TButton;
    FBtnClose: TButton;
    FLbl: TLabel;
    procedure Fill;
    procedure DoSelect(Sender: TObject; Item: TListItem; Selected: Boolean);
    procedure DoComboChange(Sender: TObject);
    procedure DoRadioClick(Sender: TObject);
    procedure DoApply(Sender: TObject);
    procedure DoCloseClick(Sender: TObject);
  public
    constructor CreateDialog(AOwner: TComponent; const AFile: string;
      const AItems: TArray<TMissingIdent>);
  end;

constructor TAutoImportDialog.CreateDialog(AOwner: TComponent; const AFile: string;
  const AItems: TArray<TMissingIdent>);
var
  Col: TListColumn;
  Panel: TPanel;
begin
  inherited CreateNew(AOwner);
  FFile := AFile;
  FItems := AItems;
  SetLength(FSel, Length(FItems));
  SetLength(FSecSel, Length(FItems));
  for var I := 0 to High(FItems) do
  begin
    FSel[I] := 0;
    FSecSel[I] := FItems[I].Section;
  end;

  Caption := 'Resolve missing units';
  Width := 720;
  Height := 460;
  Position := poScreenCenter;
  BorderStyle := bsSizeable;

  FLbl := TLabel.Create(Self);
  FLbl.Parent := Self;
  FLbl.Align := alTop;
  FLbl.AlignWithMargins := True;
  FLbl.Caption := Format('%d unresolved identifier(s) with a known unit. ' +
    'Tick the ones to add, adjust unit/section below.', [Length(FItems)]);

  FList := TListView.Create(Self);
  FList.Parent := Self;
  FList.Align := alClient;
  FList.AlignWithMargins := True;
  FList.ViewStyle := vsReport;
  FList.ReadOnly := True;
  FList.RowSelect := True;
  FList.Checkboxes := True;
  FList.OnSelectItem := DoSelect;
  Col := FList.Columns.Add; Col.Caption := 'Identifier'; Col.Width := 200;
  Col := FList.Columns.Add; Col.Caption := 'Unit';       Col.Width := 220;
  Col := FList.Columns.Add; Col.Caption := 'Section';    Col.Width := 120;
  Col := FList.Columns.Add; Col.Caption := 'Options';    Col.Width := 90;

  // Bottom editing panel.
  Panel := TPanel.Create(Self);
  Panel.Parent := Self;
  Panel.Align := alBottom;
  Panel.Height := 96;
  Panel.BevelOuter := bvNone;

  FCombo := TComboBox.Create(Self);
  FCombo.Parent := Panel;
  FCombo.Style := csDropDownList;
  FCombo.Left := 8; FCombo.Top := 8; FCombo.Width := 300;
  FCombo.OnChange := DoComboChange;

  FRadio := TRadioGroup.Create(Self);
  FRadio.Parent := Panel;
  FRadio.Left := 320; FRadio.Top := 4; FRadio.Width := 220; FRadio.Height := 52;
  FRadio.Caption := 'Target section';
  FRadio.Columns := 2;
  FRadio.Items.Add('interface');
  FRadio.Items.Add('implementation');
  FRadio.OnClick := DoRadioClick;

  FBtnApply := TButton.Create(Self);
  FBtnApply.Parent := Panel;
  FBtnApply.Caption := '&Apply checked';
  FBtnApply.Left := 8; FBtnApply.Top := 60; FBtnApply.Width := 130;
  FBtnApply.OnClick := DoApply;

  FBtnClose := TButton.Create(Self);
  FBtnClose.Parent := Panel;
  FBtnClose.Caption := '&Close';
  FBtnClose.Left := 150; FBtnClose.Top := 60; FBtnClose.Width := 90;
  FBtnClose.Cancel := True;
  FBtnClose.OnClick := DoCloseClick;

  Fill;
  EnableListViewSorting(FList);
  EnableThemes(Self);
  PrepareDialog(Self, AOwner);
end;

procedure TAutoImportDialog.Fill;
var Item: TListItem;
begin
  FList.Items.BeginUpdate;
  try
    FList.Items.Clear;
    for var I := 0 to High(FItems) do
    begin
      Item := FList.Items.Add;
      Item.Data := Pointer(NativeInt(I));   // survives column sorting
      if FItems[I].GenericUse then
        Item.Caption := FItems[I].Identifier + '<>'
      else
        Item.Caption := FItems[I].Identifier;
      Item.Checked := True;
      Item.SubItems.Add(FItems[I].Units[FSel[I]].UnitName);
      Item.SubItems.Add(SectionName(FSecSel[I]));
      if Length(FItems[I].Units) > 1 then
        Item.SubItems.Add(Format('%d units', [Length(FItems[I].Units)]))
      else
        Item.SubItems.Add('');
    end;
  finally
    FList.Items.EndUpdate;
  end;
end;

procedure TAutoImportDialog.DoSelect(Sender: TObject; Item: TListItem; Selected: Boolean);
begin
  if not Selected or (Item = nil) then Exit;
  var Idx := NativeInt(Item.Data);
  if (Idx < 0) or (Idx > High(FItems)) then Exit;
  FCombo.Items.BeginUpdate;
  try
    FCombo.Items.Clear;
    for var H in FItems[Idx].Units do FCombo.Items.Add(H.UnitName + '   (' + H.Path + ')');
  finally
    FCombo.Items.EndUpdate;
  end;
  FCombo.ItemIndex := FSel[Idx];
  FRadio.ItemIndex := Ord(FSecSel[Idx]);
end;

procedure TAutoImportDialog.DoComboChange(Sender: TObject);
begin
  if FList.Selected = nil then Exit;
  var Idx := NativeInt(FList.Selected.Data);
  if (Idx < 0) or (Idx > High(FItems)) then Exit;
  if (FCombo.ItemIndex >= 0) and (FCombo.ItemIndex <= High(FItems[Idx].Units)) then
  begin
    FSel[Idx] := FCombo.ItemIndex;
    FList.Selected.SubItems[0] := FItems[Idx].Units[FSel[Idx]].UnitName;
  end;
end;

procedure TAutoImportDialog.DoRadioClick(Sender: TObject);
begin
  if FList.Selected = nil then Exit;
  var Idx := NativeInt(FList.Selected.Data);
  if (Idx < 0) or (Idx > High(FItems)) then Exit;
  if FRadio.ItemIndex >= 0 then
  begin
    FSecSel[Idx] := TUsesSection(FRadio.ItemIndex);
    FList.Selected.SubItems[1] := SectionName(FSecSel[Idx]);
  end;
end;

procedure TAutoImportDialog.DoApply(Sender: TObject);
var Added, Failed: Integer;
begin
  Added := 0; Failed := 0;
  var Declined := 0;
  for var I := 0 to FList.Items.Count - 1 do
    if FList.Items[I].Checked then
    begin
      var Idx := NativeInt(FList.Items[I].Data);
      if (Idx < 0) or (Idx > High(FItems)) then Continue;
      var WasDeclined: Boolean;
      if ApplyOne(FFile, FItems[Idx].Units[FSel[Idx]].UnitName, FSecSel[Idx],
           WasDeclined) then
        Inc(Added)
      else if WasDeclined then
        Inc(Declined)
      else
        Inc(Failed);
    end;
  var Msg := Format('%d unit(s) added.', [Added]);
  if Declined > 0 then
    Msg := Msg + Format(#13#10'%d skipped at your request (availability ' +
      'question answered with no).', [Declined]);
  if Failed > 0 then
    Msg := Msg + Format(#13#10'%d already present / not written.', [Failed]);
  ShowThemedMessage(Msg);
  Close;
end;

procedure TAutoImportDialog.DoCloseClick(Sender: TObject);
begin
  Close;
end;

// ---------------------------------------------------------------------------
//  Live quick-fix indicator ("lightbulb")
// ---------------------------------------------------------------------------
//
// A 600 ms UI timer watches the active editor buffer (via the CHEAP
// GetActiveFileName + ReadEditorContent - never GetCurrentContext, which
// would move the caret). When the content has been stable for ~1.5 s and
// differs from the last analysed state, the poller
//   1. on the MAIN thread: captures the content, sends RefreshDocument and
//      an async documentSymbol request (both are quick pipe writes),
//   2. on a WORKER thread: waits for the documentSymbol response and the
//      diagnostics push, then extracts the missing identifiers (pure
//      function + lock-free index snapshot - no editor access),
//   3. back on the main thread: stores the results and shows/hides the
//      hint button next to the caret.
// The hint window is WS_EX_NOACTIVATE, so clicking it never steals the
// editor focus mid-typing.

type
  TAutoImportHint = class(TForm)
  private
    FLbl: TLabel;
    FOnFix: TProc;
    FBorderColor: TColor;
    procedure DoClick(Sender: TObject);
  protected
    procedure CreateParams(var Params: TCreateParams); override;
    /// <summary>Draws the 1 px frame. The label leaves that pixel free
    ///  via Padding, so the hint reads as a panel ON the editor instead
    ///  of blending into it (tester: "no border, almost the same
    ///  colour").</summary>
    procedure Paint; override;
  public
    constructor CreateHint;
    procedure SetInfo(const AText: string);
    procedure ShowNoActivateAt(const APt: TPoint);
    /// <summary>Counterpart to ShowNoActivateAt. The window is shown via
    ///  plain ShowWindow (bypassing VCL's Visible), so TForm.Hide would be
    ///  a NO-OP - it must be hidden the same WinAPI way.</summary>
    procedure HideHint;
    function IsOnScreen: Boolean;
    property OnFix: TProc read FOnFix write FOnFix;
  end;

constructor TAutoImportHint.CreateHint;
begin
  inherited CreateNew(nil);
  BorderStyle := bsNone;
  var BackCol, TextCol: TColor;
  ComputeHintColors(GetThemedColor(clInfoBk), GetThemedColor(clInfoText),
    BackCol, FBorderColor, TextCol);
  Color := BackCol;
  Height := 24;
  Width := 160;
  Cursor := crHandPoint;
  OnClick := DoClick;
  // One pixel all round stays unpainted by the label - that is the frame.
  Padding.SetBounds(1, 1, 1, 1);

  FLbl := TLabel.Create(Self);
  FLbl.Parent := Self;
  FLbl.Align := alClient;
  FLbl.Alignment := taCenter;
  FLbl.Layout := tlCenter;
  FLbl.Transparent := True;
  FLbl.Font.Color := TextCol;
  FLbl.Cursor := crHandPoint;
  FLbl.OnClick := DoClick;
end;

procedure TAutoImportHint.Paint;
begin
  inherited;
  Canvas.Brush.Style := bsClear;
  Canvas.Pen.Color := FBorderColor;
  Canvas.Pen.Width := 1;
  Canvas.Rectangle(0, 0, ClientWidth, ClientHeight);
end;

procedure TAutoImportHint.CreateParams(var Params: TCreateParams);
begin
  inherited;
  // Never activate: the user keeps typing in the editor while we appear.
  Params.ExStyle := Params.ExStyle or WS_EX_NOACTIVATE or WS_EX_TOPMOST
    or WS_EX_TOOLWINDOW;
  Params.Style := (Params.Style and not WS_CHILD) or WS_POPUP;
end;

procedure TAutoImportHint.SetInfo(const AText: string);
var
  Cap: string;
  W: Integer;
begin
  Cap := #$1F4A1' ' + AText;
  if Cap = FLbl.Caption then Exit;   // identical text - touch nothing
  FLbl.Caption := Cap;
  Canvas.Font := FLbl.Font;
  W := Max(120, Canvas.TextWidth(Cap) + 26);
  if W <> Width then Width := W;
  Invalidate;   // the frame must follow the new width
end;

function TAutoImportHint.IsOnScreen: Boolean;
begin
  // Shown via the WinAPI, so the VCL's Visible flag is not the truth.
  Result := HandleAllocated and IsWindowVisible(Handle);
end;

procedure TAutoImportHint.ShowNoActivateAt(const APt: TPoint);
var
  R, Cur: TRect;
  X, Y: Integer;
begin
  R := WorkAreaAt(APt);
  X := Max(R.Left, Min(APt.X, R.Right - Width - 4));
  Y := Max(R.Top, Min(APt.Y, R.Bottom - Height - 4));

  // A SetWindowPos on a TOPMOST window is NOT free: it sends
  // WM_WINDOWPOSCHANGING/CHANGED and makes Windows redo the z-order,
  // which other IDE plugins hook. Doing that on every poll tick kept the
  // IDE's message loop permanently busy (see the storm note in CLAUDE.md),
  // so it happens only when the geometry actually changes.
  if IsWindowVisible(Handle) and GetWindowRect(Handle, Cur)
    and (Cur.Left = X) and (Cur.Top = Y)
    and (Cur.Width = Width) and (Cur.Height = Height) then
    Exit;

  SetWindowPos(Handle, HWND_TOPMOST, X, Y, Width, Height, SWP_NOACTIVATE);
  if not IsWindowVisible(Handle) then
    ShowWindow(Handle, SW_SHOWNOACTIVATE);
end;

procedure TAutoImportHint.HideHint;
begin
  if HandleAllocated and IsWindowVisible(Handle) then
    ShowWindow(Handle, SW_HIDE);
end;

procedure TAutoImportHint.DoClick(Sender: TObject);
begin
  if Assigned(FOnFix) then FOnFix();
end;

type
  TAutoImportLive = class
  private
    FTimer: TTimer;
    FHint: TAutoImportHint;
    // Current buffer state (UI thread only).
    FFile: string;
    FHash: Integer;
    FDirty: Boolean;
    FDirtyTick: Cardinal;
    FDirtyIdleMs: Cardinal;   // idle threshold for the pending state
    FSwitched: Boolean;       // the active buffer changed on this tick
    FHintPt: TPoint;          // where the hint currently sits (screen)
    FHintProbeTick: Cardinal; // tick of the last foreign-popup probe
    FTickNo: Cardinal;        // fast ticks since start (heavy work every N)
    FHintDirty: Boolean;      // results changed - refresh the hint at once
    // Popup that currently keeps the hint hidden (see UpdateHint).
    FBlockWnd: HWND;
    FBlockSince: Cardinal;
    FBlockLastSeen: Cardinal;   // last probe that saw FBlockWnd blocking
    FBlockCls: string;
    FAnalysing: Boolean;
    // Last resolved quick fixes (UI thread only). TWO sources feed them:
    // the Structure view (fast, ERRORS only) and our own LSP session
    // (slower, errors + HINTS like H2443/H2164). The LSP result is the
    // superset and REPLACES a structure result for the same buffer state;
    // FResFromLsp guards the other direction - a late structure answer
    // must never wipe the hint fixes again.
    FResFile: string;
    FResHash: Integer;
    FResults: TArray<TQuickFix>;
    FResFromLsp: Boolean;
    // WHICH source produced FResults (SrcLsp / SrcStructure / SrcCompiler).
    // An empty payload from THAT source is a retraction and clears the
    // fixes at once; from any other source it is just silence.
    FResSource: string;
    FResDiagSig: Integer;   // fingerprint of the payload behind FResults
    // Pipeline counters of the last resolution (status window only).
    FDiagSeen: Integer;
    FDiagHandled: Integer;
    FDiagCodes: string;
    FDiagNote: string;   // why a fixable diagnostic produced no fix
    FDiagSig: Integer;   // fingerprint of the payload the LSP pass resolved
    // Per-source outcome of the last pass (status window).
    FSrcStructure: string;
    FSrcLsp: string;
    // External payload waiting for background resolution (fuzzy index
    // scans are too slow for the notifier's main-thread context).
    FPendFile: string;
    FPendContent: string;
    FPendDiags: TArray<TLspErrorDiag>;
    FPendHash: Integer;
    FPendSource: string;
    FPendSig: Integer;
    FHasPending: Boolean;
    FResolving: Boolean;
    // One-shot: run the LSP analysis on the next tick even though the
    // Structure view answered this buffer state (set after a real
    // compile, to pick up hint diagnostics like H2443).
    FCompileRefreshPending: Boolean;
    // Last results revision the editor markers were repainted for.
    FLastPaintFile: string;
    FLastPaintHash: Integer;
    /// <summary>Why the live checker stopped itself, '' while it runs.
    ///  Shown in the status window - a feature that switched itself off
    ///  silently is the worst of both (audit #37, M28).</summary>
    FTickError: string;
    procedure ApplyExternalDiags(const AFile, AContent: string;
      const ADiags: TArray<TLspErrorDiag>; const ASource: string);
    procedure StartPendingResolve;
    /// <summary>The timer handler - a guard around DoTickBody, so one
    ///  persistent exception cannot produce a dialog every 120 ms
    ///  (audit #37, M28).</summary>
    procedure DoTick(Sender: TObject);
    procedure DoTickBody;
    procedure StartAnalysis(const AFile, AContent: string; AHash: Integer);
    procedure AnalysisDone(const AFile: string; AHash: Integer;
      const AResults: TArray<TQuickFix>);
    procedure UpdateHint;
    procedure RunFix;
    function HasFresh(const AFile: string): Boolean;
    /// <summary>All quick fixes anchored to the caret's LINE - the hint is
    ///  bound to the error location (VS-style), not shown for arbitrary
    ///  caret positions in the file.</summary>
    function FindFixesAtCaretLine(out AFixes: TArray<TQuickFix>): Boolean;
  public
    constructor Create;
    destructor Destroy; override;
  end;

var
  GLive: TAutoImportLive = nil;
  // Number of live resolver/analysis worker threads still running, and the
  // shutdown latch. StopAutoImportLive waits for the count to reach zero
  // and drains the sync queue BEFORE the package can unload - otherwise a
  // worker (or its queued TThread.Queue closure) would execute unmapped
  // BPL code, or race TUnitIndex's finalization.
  GLiveWorkers: Integer = 0;
  GLiveShutdown: Boolean = False;

const
  // The tick does TWO things of very different cost: reading the buffer
  // and hashing it (heavy - a 4000-line unit on every tick would be
  // wasteful), and updating the hint from already published results plus
  // the caret position (cheap). They get different cadences: the hint
  // follows the caret and a freshly published result within one FAST
  // tick, the buffer is only re-read every HeavyEvery-th one.
  // Ticks between two foreign-popup probes while the hint just sits there.
  LiveHintProbeEvery = 8;   // ~1 s at LiveFastTickMs
  LiveFastTickMs = 120;
  LiveHeavyEvery = 4;   // -> ~480 ms for the buffer read / hashing
  LiveTickMs  = 400;   // poll interval (also the max hint-update latency,
                       // since ONLY the tick may touch the hint window)
  LiveIdleMs  = 1500;  // buffer must be stable this long before analysing
  // Switching to another buffer is not typing - the content is already
  // stable, so the file the user is LOOKING AT gets analysed almost at
  // once instead of waiting out the typing pause.
  LiveSwitchIdleMs = 200;
  // How long one and the same window may suppress the hint before we
  // conclude it is not a transient completion list.
  HintBlockMaxMs = 4000;

function H2219NameFromMessage(const AMessage: string): string;
var
  P: Integer;
begin
  Result := FirstQuoted(AMessage);
  // Generic method: "Test<T>" - the arity marker is not part of the name.
  P := Pos('<', Result);
  if P > 0 then Result := Copy(Result, 1, P - 1);
  // Qualified: "TForm4.Test" - keep the member.
  P := LastDelimiter('.', Result);
  if P > 0 then Result := Copy(Result, P + 1, MaxInt);
  Result := Trim(Result);
  if not IsIdentifier(Result) then Result := '';
end;

// ALine without its comments ({ }, (* *), //); string literals stay, so a
// line ending in a string is still recognised as a statement.
function StripAllLineComments(const ALine: string): string;
var
  I, N: Integer;
  InStr: Boolean;
  SB: TStringBuilder;
begin
  N := Length(ALine);
  SB := TStringBuilder.Create(N);
  try
    InStr := False;
    I := 1;
    while I <= N do
    begin
      if InStr then
      begin
        SB.Append(ALine[I]);
        if ALine[I] = '''' then InStr := False;
        Inc(I);
        Continue;
      end;
      case ALine[I] of
        '''':
          begin
            InStr := True;
            SB.Append(ALine[I]);
            Inc(I);
          end;
        '{':
          begin
            while (I <= N) and (ALine[I] <> '}') do Inc(I);
            Inc(I);
            SB.Append(' ');
          end;
        '(':
          if (I < N) and (ALine[I + 1] = '*') then
          begin
            Inc(I, 2);
            while (I < N) and not ((ALine[I] = '*') and (ALine[I + 1] = ')')) do Inc(I);
            Inc(I, 2);
            SB.Append(' ');
          end
          else
          begin
            SB.Append(ALine[I]);
            Inc(I);
          end;
        '/':
          if (I < N) and (ALine[I + 1] = '/') then
            Break
          else
          begin
            SB.Append(ALine[I]);
            Inc(I);
          end;
      else
        SB.Append(ALine[I]);
        Inc(I);
      end;
    end;
    Result := SB.ToString;
  finally
    SB.Free;
  end;
end;

function CanTakeSemicolon(const ALine: string): Boolean;
const
  // Words a statement never ends with - a ';' behind them is invalid:
  // block openers, binary operators (the expression continues on the next
  // line), section and visibility keywords.
  Openers: array[0..40] of string = (
    'BEGIN', 'THEN', 'ELSE', 'DO', 'OF', 'TRY', 'REPEAT', 'EXCEPT',
    'FINALLY', 'VAR', 'CONST', 'TYPE', 'TO', 'DOWNTO', 'IN', 'AND',
    'OR', 'NOT', 'DIV', 'MOD', 'SHL', 'SHR', 'XOR', 'AS', 'IS',
    'WHILE', 'IF', 'FOR', 'WITH', 'CASE', 'RECORD', 'PACKED',
    'PRIVATE', 'PROTECTED', 'PUBLIC', 'PUBLISHED', 'STRICT',
    'IMPLEMENTATION', 'INITIALIZATION', 'FINALIZATION', 'USES');
var
  S, LastWord, FirstWord, U: string;
  I: Integer;

  function HasWord(const AWord: string): Boolean;
  var
    P, E: Integer;
  begin
    Result := False;
    P := Pos(AWord, U);
    while P > 0 do
    begin
      E := P + Length(AWord);
      if ((P = 1) or not CharInSet(U[P - 1], ['A'..'Z', '0'..'9', '_'])) and
         ((E > Length(U)) or not CharInSet(U[E], ['A'..'Z', '0'..'9', '_'])) then
        Exit(True);
      P := Pos(AWord, U, P + 1);
    end;
  end;

begin
  Result := False;
  // ALL comments go - "if X then { TODO }" used to end in '}', the
  // last-word scan found nothing, and the guard let it through.
  S := TrimRight(StripAllLineComments(ALine));
  if S = '' then Exit;
  U := UpperCase(S);
  // A control-structure HEADER wrapped before its keyword ("for I := 0 to
  // 10" / "do" on the next line) ends in an ordinary operand, so the
  // last-word rule cannot see it - the FIRST word can.
  I := 1;
  while (I <= Length(S)) and CharInSet(S[I], [' ', #9]) do Inc(I);
  FirstWord := '';
  while (I <= Length(S)) and CharInSet(S[I], ['A'..'Z', 'a'..'z', '0'..'9', '_']) do
  begin
    FirstWord := FirstWord + UpCase(S[I]);
    Inc(I);
  end;
  if ((FirstWord = 'FOR') or (FirstWord = 'WHILE') or (FirstWord = 'WITH'))
     and not HasWord('DO') then Exit;
  if (FirstWord = 'IF') and not HasWord('THEN') then Exit;
  if (FirstWord = 'CASE') and not HasWord('OF') then Exit;
  // Trailing operator / separator: the statement continues on the next
  // line, so nothing is missing HERE.
  if CharInSet(S[Length(S)],
    ['+', '-', '*', '/', '=', '<', '>', ',', '(', '[', ':', '.', '@', '^']) then
    Exit;
  // Last word.
  I := Length(S);
  while (I >= 1) and CharInSet(S[I], ['A'..'Z', 'a'..'z', '0'..'9', '_']) do Dec(I);
  LastWord := UpperCase(Copy(S, I + 1, MaxInt));
  for var K in Openers do
    if LastWord = K then Exit;
  Result := True;
end;

// Fingerprint of a diagnostic payload (codes + positions). Two payloads
// with the same fingerprint would resolve to the same fixes, so re-running
// the resolver for them is pure waste - but a payload that CHANGED must be
// resolved even when the buffer did not, because the source just
// re-evaluated it (typical: Error Insight catches up after a fix was
// applied and no longer reports the error).
function DiagSignature(const ADiags: TArray<TLspErrorDiag>): Integer;
var
  S: string;
begin
  S := '';
  for var D in ADiags do
    S := S + D.Code + '|' + IntToStr(D.Range.Start.Line) + ':' +
         IntToStr(D.Range.Start.Character) + ';';
  Result := THashBobJenkins.GetHashValue(S);
end;

function IsHandledDiagCode(const ACode: string): Boolean;
const
  Handled: array[0..14] of string = (
    'E2003', 'F2613', 'F2063', 'E2037', 'H2443', 'H2164',
    'E2029', 'E2066', 'W1036', 'H2077', 'W1010', 'E2065', 'H2219', 'E2291',
    'W1058');
begin
  Result := False;
  for var C in Handled do
    if SameText(C, ACode) then Exit(True);
end;

// Fills the counters from a diagnostic payload (worker context - plain
// state, no UI).
procedure NoteDiagStats(const ADiags: TArray<TLspErrorDiag>;
  out ASeen, AHandled: Integer; out ACodes: string);
var
  Seen: TStringList;
begin
  ASeen := Length(ADiags);
  AHandled := 0;
  ACodes := '';
  Seen := TStringList.Create;
  try
    Seen.Duplicates := dupIgnore;
    Seen.Sorted := True;
    for var D in ADiags do
    begin
      if IsHandledDiagCode(D.Code) then Inc(AHandled);
      if D.Code <> '' then Seen.Add(D.Code);
    end;
    for var I := 0 to Seen.Count - 1 do
    begin
      if I >= 8 then
      begin
        ACodes := ACodes + ', ...';
        Break;
      end;
      if ACodes <> '' then ACodes := ACodes + ', ';
      ACodes := ACodes + Seen[I];
    end;
  finally
    Seen.Free;
  end;
end;

constructor TAutoImportLive.Create;
begin
  inherited;
  FTimer := TTimer.Create(nil);
  FTimer.Interval := LiveFastTickMs;
  FTimer.OnTimer := DoTick;
  FTimer.Enabled := True;
end;

destructor TAutoImportLive.Destroy;
begin
  FreeAndNil(FTimer);
  FreeAndNil(FHint);
  inherited;
end;

function TAutoImportLive.HasFresh(const AFile: string): Boolean;
begin
  Result := (AFile <> '') and SameText(FResFile, AFile)
    and SameText(FResFile, FFile) and (FResHash = FHash);
end;

function TAutoImportLive.FindFixesAtCaretLine(out AFixes: TArray<TQuickFix>): Boolean;
var
  Line, Col: Integer;
begin
  Result := False;
  AFixes := nil;
  if not HasFresh(FFile) then Exit;
  if (Editor = nil) or not Editor.GetCaretLineCol(Line, Col) then Exit;
  for var R in FResults do
    if R.Line = Line - 1 then   // R.Line is 0-based
      AFixes := AFixes + [R];
  Result := Length(AFixes) > 0;
end;

procedure TAutoImportLive.DoTick(Sender: TObject);
begin
  // ONE GUARD AROUND THE WHOLE TICK (audit #37, M28): an exception
  // anywhere in it reached Application.HandleException every 120 ms for as
  // long as the condition lasted - a dialog storm nobody can work
  // through. The timer stops and the reason is kept for the status
  // window, once.
  try
    DoTickBody;
  except
    on E: Exception do
    begin
      FTimer.Enabled := False;
      FTickError := Format('%s: %s (the live checker stopped - reopen the ' +
        'project or restart the IDE)', [E.ClassName, E.Message]);
    end;
  end;
end;

procedure TAutoImportLive.DoTickBody;
var
  F, Content: string;
  H: Integer;
  Tick: Cardinal;
begin
  // GDI objects this call leaves behind are booked per subsystem -
  // the status window shows the balance (Expert.ResourceMonitor).
  var GdiG := GdiGuard(gsLiveTick);
  if (Editor = nil) or GOnDemandBusy then Exit;
  // No live churn while any modal dialog (incl. our own wizards) is open.
  if Application.ModalLevel > 0 then
  begin
    if FHint <> nil then FHint.HideHint;
    Exit;
  end;

  F := Editor.GetActiveFileName;
  if (F = '') or not SameText(ExtractFileExt(F), '.pas') then
  begin
    if FHint <> nil then FHint.HideHint;
    Exit;
  end;

  Inc(FTickNo);
  // CHEAP PATH: nothing to re-read - just keep the hint in sync with the
  // caret and with results that arrived since the last tick. Skipping the
  // heavy part here is what makes a published fix appear within ~120 ms
  // instead of waiting out the poll interval.
  if (FTickNo mod LiveHeavyEvery <> 0) and SameText(F, FFile)
    and not FHintDirty then
  begin
    UpdateHint;
    Exit;
  end;
  FHintDirty := False;

  if not SameText(F, FFile) then
  begin
    FSwitched := True;
    FFile := F;
    FHash := 0;
    FDirty := False;   // hash below re-arms
    if FHint <> nil then FHint.HideHint;
  end;

  if not Editor.ReadEditorContent(F, Content) then
  begin
    if FHint <> nil then FHint.HideHint;
    Exit;
  end;

  H := THashBobJenkins.GetHashValue(Content);
  Tick := GetTickCount;
  if H <> FHash then
  begin
    FHash := H;
    FDirty := True;
    FDirtyTick := Tick;
    // Typing needs the full pause; a buffer SWITCH does not.
    if FSwitched then FDirtyIdleMs := LiveSwitchIdleMs
    else FDirtyIdleMs := LiveIdleMs;
    if FHint <> nil then FHint.HideHint;   // results are stale now
  end;
  FSwitched := False;

  if FCompileRefreshPending and (not FAnalysing)
    and (TLspManager.Instance.PeekClient <> nil) then
  begin
    // Post-compile refresh: immediate LSP round (no idle wait) - the
    // compile just produced the full diagnostic picture.
    FCompileRefreshPending := False;
    StartAnalysis(F, Content, H);
  end
  else if FDirty and (not FAnalysing) and (Tick - FDirtyTick >= FDirtyIdleMs) then
    // One LSP pass per buffer state, ALWAYS - even when the Structure
    // view answered it: that source carries only errors, the hint fixes
    // (H2443/H2164) exist solely in our own session's diagnostics. The
    // LSP result replaces the structure result as the superset.
    StartAnalysis(F, Content, H);

  UpdateHint;

  // Editor line markers: repaint once per published results revision.
  // Deliberately from THIS tick (WM_TIMER) - never from the notifier or
  // queue contexts that update the results (state-only rule).
  if ((FResFile <> FLastPaintFile) or (FResHash <> FLastPaintHash))
    and Assigned(GLiveRepaintHook) then
  begin
    FLastPaintFile := FResFile;
    FLastPaintHash := FResHash;
    try
      GLiveRepaintHook();
    except
    end;
  end;
end;

procedure TAutoImportLive.ApplyExternalDiags(const AFile, AContent: string;
  const ADiags: TArray<TLspErrorDiag>; const ASource: string);
var
  NewHash, Sig: Integer;
begin
  if AFile = '' then Exit;
  // STATE ONLY - no window operations. This runs inside the IDE's
  // Structure-view notification, which the IDE dispatches from
  // CheckSynchronize during its LSP refresh. Showing/hiding a window
  // there triggers a synchronous activation cascade into
  // TEditWindow.ActivateModule -> ParserThread.CancelAndLock and can
  // DEADLOCK the IDE against its parser thread. The poll tick (a plain
  // WM_TIMER, safe context) picks the results up and updates the hint.
  //
  // The RESOLUTION itself (index lookups + fuzzy scans) is too heavy for
  // this context as well - it runs on a worker thread; the latest payload
  // wins when notifications arrive faster than the resolver finishes.
  NewHash := THashBobJenkins.GetHashValue(AContent);

  // Already resolved for exactly this buffer state? The Structure pane
  // rebuilds repeatedly for the same content (every IDE LSP refresh) -
  // re-running the resolver (incl. the O(IdentCount) fuzzy scan) for a
  // byte-identical buffer would just burn a core. This also protects an
  // LSP-published result (with hint fixes) from being re-queued.
  //
  // ONE EXCEPTION, and it cost the tester every fix (status window:
  // "Structure source: 16 diag" while "from Structure: 0 diag -> 0 fix"):
  // when the published result is EMPTY and the incoming payload actually
  // carries diagnostics, this state can still be improved. Our own LSP
  // pass often finishes FIRST with nothing at all (it can be alive and
  // silent for a file), claims the state with an empty result - and the
  // Structure payload with the real errors was then dropped right here,
  // before it was ever resolved. Nothing re-analyses an unchanged buffer,
  // so that was final.
  // ... but ONLY when the payload is also unchanged. A source that
  // re-evaluates the SAME buffer and now reports FEWER diagnostics (the
  // user applied a fix, Error Insight caught up) must get through - with
  // the old test its result was dropped here and the obsolete fix stayed
  // on screen for good (tester: "added the unit, the autofix stayed").
  Sig := DiagSignature(ADiags);
  if SameText(AFile, FResFile) and (NewHash = FResHash)
    and (Sig = FResDiagSig)
    and not ((Length(FResults) = 0) and (Length(ADiags) > 0)) then
  begin
    FFile := AFile;
    FHash := NewHash;
    FHasPending := False;
    Exit;
  end;

  // A NEW buffer state: schedule the complementary LSP pass too - the
  // Structure view only carries ERRORS, the hint fixes (H2443/H2164)
  // exist only in our own LSP session's diagnostics. Without this, a
  // hint fix would only ever (re)appear after a compile.
  if (NewHash <> FHash) or not SameText(AFile, FFile) then
  begin
    FDirty := True;
    FDirtyTick := GetTickCount;
    FDirtyIdleMs := LiveIdleMs;
  end;
  FFile := AFile;
  FHash := NewHash;

  FPendFile := AFile;
  FPendContent := AContent;
  FPendDiags := ADiags;
  FPendHash := FHash;
  FPendSource := ASource;
  FPendSig := Sig;
  FHasPending := True;
  if not FResolving then
    StartPendingResolve;
end;

procedure TAutoImportLive.StartPendingResolve;
var
  RFile, RContent: string;
  RDiags: TArray<TLspErrorDiag>;
  RHash, RSig: Integer;
  RSource: string;
begin
  if not FHasPending or GLiveShutdown then Exit;
  FHasPending := False;
  FResolving := True;
  RFile := FPendFile;
  RContent := FPendContent;
  RDiags := FPendDiags;
  RHash := FPendHash;
  RSource := FPendSource;
  RSig := FPendSig;

  // Exception-safe start: if thread creation fails, FResolving must not
  // wedge True (that would silence the whole live feature until restart).
  TInterlocked.Increment(GLiveWorkers);
  try
    TThread.CreateAnonymousThread(
      procedure
      var
        R: TArray<TQuickFix>;
        SSeen, SHandled: Integer;
        SCodes, SNote: string;
      begin
        NoteCurrentWorkerThread;   // joinable - a counter is no join (#38 L1g)
        try
          SSeen := 0; SHandled := 0; SCodes := ''; SNote := '';
          try
            NoteDiagStats(RDiags, SSeen, SHandled, SCodes);
            R := ResolveQuickFixes(RContent, RDiags);
            SNote := LastResolveNote;
          except
            R := nil;
          end;
          QueueSafe(
            procedure
            begin
              if GLive = nil then Exit;
              GLive.FResolving := False;
              GLive.FDiagSeen := SSeen;
              GLive.FDiagHandled := SHandled;
              GLive.FDiagCodes := SCodes;
              GLive.FDiagNote := SNote;
              // Accept only when the buffer has not changed since - and
              // normally never downgrade an LSP result (errors + hints)
              // for the same state to this errors-only structure result.
              //
              // BUT an EMPTY LSP result must not block us (tester: the
              // Structure view listed E2003/E2066 while the live checker
              // said "0 fix(es)"). Our LSP session can be alive and still
              // answer nothing for a file; its empty result would then
              // mask the errors the IDE visibly shows, forever - the
              // buffer state is unchanged, so nothing ever re-analyses.
              var LspHasResult := GLive.FResFromLsp
                and SameText(RFile, GLive.FResFile)
                and (RHash = GLive.FResHash)
                and (Length(GLive.FResults) > 0);
              // An empty result from ANOTHER source is just silence and
              // must not wipe what we have (a Structure rebuild fires
              // again while its tree is repopulating; our LSP can be mute
              // for a file). From the SAME source it is a RETRACTION -
              // that source re-evaluated this exact buffer state and the
              // error is gone, so the fixes go immediately.
              if (Length(R) = 0) and (Length(GLive.FResults) > 0)
                and SameText(RFile, GLive.FResFile)
                and (RHash = GLive.FResHash)
                and not SameText(GLive.FResSource, RSource) then
                GLive.FSrcStructure := Format(
                  '%d diag -> 0 fix, ignored: empty, keeping %d fix(es) from %s',
                  [SSeen, Length(GLive.FResults), GLive.FResSource])
              else if not (SameText(RFile, GLive.FFile) and (RHash = GLive.FHash)) then
                GLive.FSrcStructure := Format(
                  '%d diag -> %d fix, DROPPED: buffer changed while resolving',
                  [SSeen, Length(R)])
              else if LspHasResult then
                GLive.FSrcStructure := Format(
                  '%d diag -> %d fix, DROPPED: LSP result wins for this state',
                  [SSeen, Length(R)])
              else
              begin
                GLive.FSrcStructure := Format('%d diag -> %d fix, published (%s)',
                  [SSeen, Length(R), RSource]);
                if SNote <> '' then
                  GLive.FSrcStructure := GLive.FSrcStructure +
                    ' | declined: ' + SNote;
                GLive.FResFile := RFile;
                GLive.FResHash := RHash;
                GLive.FResults := R;
                GLive.FResFromLsp := False;
                GLive.FResSource := RSource;
                GLive.FResDiagSig := RSig;
                GLive.FHintDirty := True;
              end;
              // A newer payload may have arrived while we were resolving.
              GLive.StartPendingResolve;
            end);
        finally
          TInterlocked.Decrement(GLiveWorkers);
        end;
      end).Start;
  except
    TInterlocked.Decrement(GLiveWorkers);
    FResolving := False;
  end;
end;

/// <summary>True when the running LSP session belongs to the project that
///  is active now (or when either side is unknown - nothing to compare).</summary>
function LiveSessionFitsActiveProject: Boolean;
var
  Session, Active: string;
begin
  Session := TLspManager.Instance.SessionProjectFile;
  if Session = '' then Exit(True);
  try
    Active := Editor.GetCurrentProjectDproj;
  except
    Active := '';
  end;
  Result := (Active = '') or SameText(ExpandFileName(Session), ExpandFileName(Active));
end;

procedure TAutoImportLive.StartAnalysis(const AFile, AContent: string; AHash: Integer);
var
  Client: TLspClient;
  BeforeVer: Integer;
begin
  // NEVER cold-start the LSP from the background poller - only piggyback
  // on a client the prewarmer / a wizard has already brought up.
  Client := TLspManager.Instance.PeekClient;
  // A session started for ANOTHER project (the active project was switched
  // and nobody restarted it yet) resolves this unit in the wrong context:
  // its E2003 for an identifier the new project CAN see came back after
  // every reset and kept a "did you mean" fix on screen (user, 2026-09-21).
  // Silence is better than that - the Structure view still answers.
  if (Client <> nil) and not LiveSessionFitsActiveProject then
    Client := nil;
  if Client = nil then
  begin
    FDirtyTick := GetTickCount;   // retry after another idle period
    FDirtyIdleMs := LiveIdleMs;
    Exit;
  end;

  // Snapshot of THIS file's push counter - the worker waits for it to
  // change, so a push for any other file can no longer end the wait.
  BeforeVer := Client.GetFileDiagnosticsVersion(AFile);

  FAnalysing := True;
  // Cleared here, and set BACK in the except below when the thread could
  // not be started (audit #37, L3n) - otherwise that buffer state was
  // never analysed again until the next edit.
  FDirty := False;

  TInterlocked.Increment(GLiveWorkers);
  try
    TThread.CreateAnonymousThread(
      procedure
      var
        R: TArray<TQuickFix>;
        I, DSeen, DHandled, DSig, ReqId: Integer;
        DCodes, DNote: string;
        Params, TextDocObj: TJSONObject;
      begin
        NoteCurrentWorkerThread;   // joinable - a counter is no join (#38 L1g)
        try
          R := nil;
          DSeen := 0; DHandled := 0; DCodes := ''; DNote := ''; DSig := 0;
          try
            // SENDING BELONGS ON THIS THREAD. RefreshDocument closes and
            // re-opens the document (two full-text JSON payloads for the
            // whole unit) and sleeps 50 ms in between - on the MAIN
            // thread that is a visible IDE stall after every edit pause,
            // and this runs for every idle buffer state. AContent was
            // already captured by the poll tick, so the worker needs no
            // ToolsAPI at all (RefreshDocumentWith, not RefreshDocument).
            try
              Client.RefreshDocumentWith(AFile, AContent);
              TextDocObj := TJSONObject.Create;
              TextDocObj.AddPair('uri', TLspUri.PathToFileUri(ExpandFileName(AFile)));
              Params := TJSONObject.Create;
              Params.AddPair('textDocument', TextDocObj);
              ReqId := Client.SendRequestAsync('textDocument/documentSymbol', Params);
            except
              // Client just died etc. - a later tick tries again.
              ReqId := -1;
            end;
            if ReqId >= 0 then
              try Client.WaitForResponse(ReqId, 20000).Free; except end;
            // Wait for the push that belongs to THIS file. Waiting on the
            // session-wide counter meant any push for any other file
            // ended the wait, and we then read a stale (usually empty)
            // result for the file we actually care about - the busier the
            // session, the more often. Poll fast at first: the answer for
            // the active buffer usually comes within a few hundred ms.
            for I := 1 to 60 do
            begin
              if GLiveShutdown then Break;
              if Client.GetFileDiagnosticsVersion(AFile) > BeforeVer then Break;
              if I <= 20 then Sleep(50) else Sleep(150);
            end;
            if not GLiveShutdown then
            begin
              var Diags := Client.GetErrorDiagnostics(AFile);
              // Only a push for THIS analysis describes AContent; after a
              // timeout the stored list may belong to an older state.
              if Client.GetFileDiagnosticsVersion(AFile) > BeforeVer then
                StoreDiagnostics(AFile, SrcLsp, AContent, Diags);
              NoteDiagStats(Diags, DSeen, DHandled, DCodes);
              DSig := DiagSignature(Diags);
              R := ResolveQuickFixes(AContent, Diags);
              DNote := LastResolveNote;   // same thread - our own reason
            end;
          except
            R := nil;
          end;
          QueueSafe(
            procedure
            begin
              if GLive <> nil then
              begin
                GLive.FDiagSeen := DSeen;
                GLive.FDiagHandled := DHandled;
                GLive.FDiagCodes := DCodes;
                GLive.FDiagNote := DNote;
                GLive.FDiagSig := DSig;
                GLive.AnalysisDone(AFile, AHash, R);
              end;
            end);
        finally
          TInterlocked.Decrement(GLiveWorkers);
        end;
      end).Start;
  except
    TInterlocked.Decrement(GLiveWorkers);
    FAnalysing := False;
    // A thread that could not be created leaves this buffer state
    // UNANALYSED, so it must stay dirty - otherwise nothing looked at it
    // again until the next edit (audit #37, L3n).
    FDirty := True;
    FDirtyTick := GetTickCount;
  end;
end;

procedure TAutoImportLive.AnalysisDone(const AFile: string; AHash: Integer;
  const AResults: TArray<TQuickFix>);
begin
  // STATE ONLY (arrives via TThread.Queue, i.e. inside CheckSynchronize -
  // see ApplyExternalDiags for why no window operation may happen here).
  // The next poll tick shows/hides the hint.
  FAnalysing := False;
  // Only accept results that still match the current buffer. LSP results
  // are normally the SUPERSET (errors + hints) and replace whatever the
  // Structure view published for this state.
  FSrcLsp := Format('%d diag -> %d fix', [FDiagSeen, Length(AResults)]);
  if not (SameText(AFile, FFile) and (AHash = FHash)) then
    FSrcLsp := FSrcLsp + ', DROPPED: buffer changed while analysing';
  if SameText(AFile, FFile) and (AHash = FHash) then
  begin
    // EXCEPTION (tester, status window showed "0 diagnostic push(es)"
    // while the Structure view listed E2003/E2066): our LSP session can
    // be alive yet never deliver a single diagnostic - on a large
    // project whose configuration it cannot fully resolve. Its EMPTY
    // result would then permanently mask the structure result, and the
    // user gets no fixes at all although the IDE shows the errors. An
    // empty LSP answer never overrides a non-empty one for the SAME
    // buffer state (same content hash = the errors are demonstrably
    // still there).
    // Same rule as for the external sources: an empty LSP answer only
    // retracts what the LSP itself published.
    if (Length(AResults) = 0) and (Length(FResults) > 0)
      and SameText(FResFile, AFile) and (FResHash = AHash)
      and not SameText(FResSource, SrcLsp) then
    begin
      FSrcLsp := FSrcLsp + ', ignored: empty, keeping ' + FResSource;
      Exit;
    end;
    FSrcLsp := FSrcLsp + ', published';
    if FDiagNote <> '' then FSrcLsp := FSrcLsp + ' | declined: ' + FDiagNote;
    FResFile := AFile;
    FResHash := AHash;
    FResults := AResults;
    FResFromLsp := True;
    FResSource := SrcLsp;
    FResDiagSig := FDiagSig;
    FHintDirty := True;
  end;
end;

// --- yielding to other popups ----------------------------------------------
//
// The hint sits AT THE CARET and is a WS_EX_NOACTIVATE window, so when the
// code completion list opens at the same spot it ends up on top of it and
// covers the FIRST entry (tester report).
//
// The test is deliberately NOT a window-class name: the IDE's completion
// list, our own completion popup and whatever a third-party plugin shows
// would each need their own name, and those names change between IDE
// versions. What they all have in common is being a VISIBLE, top-level
// WS_POPUP window of this thread that overlaps the caret area - that is
// what we look for. Our own windows are excluded by name (VCL registers
// the window class under the form's class name).

type
  PPopupProbe = ^TPopupProbe;
  TPopupProbe = record
    Exclude: HWND;
    Area: TRect;
    Found: Boolean;
    Wnd: HWND;
    Cls: string;
  end;

function PopupProbeProc(AWnd: HWND; AParam: LPARAM): BOOL; stdcall;
const
  // ONLY the hint itself. Our own completion popup and the quick-fix
  // popup must NOT be excluded - the tester reported the hint covering
  // the first entry of OUR completion list too, so we yield to those
  // exactly like we yield to the IDE's.
  OurClasses: array[0..0] of string = ('TAutoImportHint');
var
  P: PPopupProbe;
  R, Tmp: TRect;
  Buf: array[0..63] of Char;
  Nm: string;
begin
  Result := True;   // keep enumerating
  P := PPopupProbe(AParam);
  if (AWnd = P.Exclude) or not IsWindowVisible(AWnd) then Exit;
  // Only POPUPs: the IDE main window and docked panes are not, and they
  // would otherwise match everything.
  if (GetWindowLong(AWnd, GWL_STYLE) and WS_POPUP) = 0 then Exit;
  if not GetWindowRect(AWnd, R) then Exit;
  if (R.Right <= R.Left) or (R.Bottom <= R.Top) then Exit;
  if not IntersectRect(Tmp, R, P.Area) then Exit;
  if GetClassName(AWnd, Buf, Length(Buf)) > 0 then
  begin
    Nm := Buf;
    for var C in OurClasses do
      if SameText(Nm, C) then Exit;
  end;
  P.Found := True;
  P.Wnd := AWnd;
  GetClassName(AWnd, Buf, Length(Buf));
  P.Cls := Buf;
  Result := False;   // found one - stop
end;

// Returns the blocking window (0 = none) plus its class, so the status
// window can name it.
function ForeignPopupAt(const AArea: TRect; AExclude: HWND;
  out ACls: string): HWND;
var
  Probe: TPopupProbe;
begin
  Result := 0;
  ACls := '';
  Probe.Exclude := AExclude;
  Probe.Area := AArea;
  Probe.Found := False;
  Probe.Wnd := 0;
  Probe.Cls := '';
  try
    EnumThreadWindows(GetCurrentThreadId, @PopupProbeProc, LPARAM(@Probe));
  except
    Probe.Found := False;
  end;
  if Probe.Found then
  begin
    Result := Probe.Wnd;
    ACls := Probe.Cls;
  end;
end;

procedure TAutoImportLive.UpdateHint;
var
  Pt, Target: TPoint;
  Fixes: TArray<TQuickFix>;
  Text: string;
  HintWnd, Blocker: HWND;
  BlockCls: string;
  Area: TRect;
begin
  // Bound to the ERROR LINE: shown only while the caret is on a line with
  // at least one quick fix (and that line is scrolled into view -
  // CaretScreenPos rejects carets outside the visible client area).
  if FindFixesAtCaretLine(Fixes) and CaretScreenPos(Pt) then
  begin
    if FHint = nil then
    begin
      FHint := TAutoImportHint.CreateHint;
      FHint.OnFix := RunFix;
    end;
    if Length(Fixes) = 1 then
      Text := Fixes[0].Caption
    else
      Text := Format('%d quick fixes', [Length(Fixes)]);
    FHint.SetInfo(Text);   // sizes the window - needed for the anchor

    // PRIMARY position: ABOVE the caret line. Code completion (the IDE's
    // and ours) drops DOWN from the caret, so up there nothing else
    // appears - which is the robust answer to "the hint covers the first
    // entry of the list", far better than trying to detect that list.
    // Only when there is no room above (caret on the first visible line)
    // do we fall back to the old spot below the caret.
    if not CaretAbovePos(FHint.Height, Target) then
      Target := Pt;

    // Safety net for the fallback case (and for a list the IDE flips
    // upwards near the bottom of the screen): if something else already
    // occupies our target rect, stay hidden.
    // STEADY STATE = DO NOTHING. The probe below enumerates every window
    // of the IDE thread; running it (and the window ops after it) on every
    // 120 ms tick while the caret simply rests on a line with a fix is
    // what turned the IDE into a permanent message storm: it never ends,
    // because nothing about the state ever changes. Re-probe only when
    // something moved, or once a second as the safety net for a popup
    // that opened meanwhile.
    if FHint.IsOnScreen and (Target.X = FHintPt.X) and (Target.Y = FHintPt.Y)
      and (FTickNo - FHintProbeTick < LiveHintProbeEvery) then
      Exit;
    FHintProbeTick := FTickNo;
    FHintPt := Target;

    HintWnd := 0;
    if FHint.HandleAllocated then HintWnd := FHint.Handle;
    Area := TRect.Create(Target.X, Target.Y,
      Target.X + FHint.Width, Target.Y + FHint.Height);
    Blocker := ForeignPopupAt(Area, HintWnd, BlockCls);
    if Blocker <> 0 then
    begin
      // SELF-HEALING: a completion list is TRANSIENT. A window that keeps
      // matching for seconds is something else (a floating tool window,
      // or a list the IDE only hides logically) and must not disable the
      // hint for good - after HintBlockMaxMs the same window is ignored.
      // A NEW appearance restarts the clock: a different window, or the
      // same handle after a gap in which no probe saw it (handles are
      // recycled, and the IDE shows and hides the SAME completion window
      // again and again - it must not count as one long-lived blocker).
      if (Blocker <> FBlockWnd) or (GetTickCount - FBlockLastSeen > 2500) then
      begin
        FBlockWnd := Blocker;
        FBlockSince := GetTickCount;
        FBlockCls := BlockCls;
      end;
      FBlockLastSeen := GetTickCount;
      if GetTickCount - FBlockSince < HintBlockMaxMs then
      begin
        FHint.HideHint;
        Exit;   // the next tick brings it back once the list is gone
      end;
      FBlockCls := BlockCls + ' (ignored: persistent)';
    end
    else
    begin
      FBlockWnd := 0;
      FBlockCls := '';
    end;

    FHint.ShowNoActivateAt(Target);
  end
  else if FHint <> nil then
    FHint.HideHint;
end;

procedure TAutoImportLive.RunFix;
var
  Pt: TPoint;
  Fixes: TArray<TQuickFix>;
begin
  if not FindFixesAtCaretLine(Fixes) then Exit;
  if FHint <> nil then FHint.HideHint;
  var Popup := TQuickFixPopup.CreatePopup(FFile, Fixes);
  if CaretScreenPos(Pt) then Popup.ShowAt(Pt)
  else Popup.ShowAt(Mouse.CursorPos);
end;

procedure StartAutoImportLive;
begin
  GLiveShutdown := False;
  if GLive = nil then
    GLive := TAutoImportLive.Create;
end;

procedure StopAutoImportLive;
var
  Waited: Integer;
begin
  // Latch first so no NEW workers start, then wait for the running ones
  // and drain their queued TThread.Queue closures - both live inside this
  // package's code, which is about to be unmapped on uninstall. While
  // waiting, keep the sync queue moving (the closures are state-only).
  GLiveShutdown := True;
  Waited := 0;
  while (TInterlocked.CompareExchange(GLiveWorkers, 0, 0) <> 0)
    and (Waited < 35000) do   // above the worker's own worst case (~27 s)
  begin
    CheckSynchronize(10);
    Inc(Waited, 10);
  end;
  CheckSynchronize(0);   // drain closures queued by the last worker
  // The counter reaching zero only says that the worker's finally ran. Wait
  // for the THREADS: this package is unmapped a few statements from here,
  // and their epilogue still executes its code.
  if not JoinNotedWorkers then
    NoteShutdownProblem('A live quick-fix worker did not finish in time.');
  FreeAndNil(GLive);
end;

function LiveFreshInfo(const AFile: string; out ACount: Integer): Boolean;
var
  Seen: TDictionary<string, Boolean>;
begin
  // Counts only DISTINCT add-unit identifiers: the consumer is the
  // "Add unit for identifier at cursor" menu entry, whose action handles
  // exactly that case - rename/uses-repair/header fixes would inflate the
  // count with work that action cannot perform.
  ACount := 0;
  Result := (GLive <> nil) and GLive.HasFresh(AFile);
  if not Result then Exit;
  Seen := TDictionary<string, Boolean>.Create;
  try
    for var F in GLive.FResults do
      if (F.Kind = qfAddUnit) and not Seen.ContainsKey(UpperCase(F.Identifier)) then
      begin
        Seen.Add(UpperCase(F.Identifier), True);
        Inc(ACount);
      end;
  finally
    Seen.Free;
  end;
end;

procedure LiveReportErrorDiags(const AFile, AContent: string;
  const ADiags: TArray<TLspErrorDiag>; const ASource: string);
begin
  // The raw diagnostics per source, bound to the content they describe -
  // what the MCP bridge reports (the live checker keeps only the fixes).
  StoreDiagnostics(AFile, ASource, AContent, ADiags);
  if GLive <> nil then
    GLive.ApplyExternalDiags(AFile, AContent, ADiags, ASource);
end;

function LiveShowFixAtCaret(const AFile: string): Boolean;
var
  Pt: TPoint;
  Fixes: TArray<TQuickFix>;
begin
  Result := False;
  if (GLive = nil) or not SameText(GLive.FFile, AFile) then Exit;
  if not GLive.FindFixesAtCaretLine(Fixes) then Exit;
  var Popup := TQuickFixPopup.CreatePopup(AFile, Fixes);
  if CaretScreenPos(Pt) then Popup.ShowAt(Pt)
  else Popup.ShowAt(Mouse.CursorPos);
  Result := True;
end;

function LiveHintBlocker: string;
begin
  Result := '';
  if GLive <> nil then Result := GLive.FBlockCls;
end;

procedure LiveSourceStats(out AStructure, ALsp: string);
begin
  AStructure := '';
  ALsp := '';
  if GLive = nil then Exit;
  AStructure := GLive.FSrcStructure;
  ALsp := GLive.FSrcLsp;
end;

procedure LiveDiagStats(out ASeen, AHandled: Integer; out ACodes: string);
begin
  ASeen := 0;
  AHandled := 0;
  ACodes := '';
  if GLive = nil then Exit;
  ASeen := GLive.FDiagSeen;
  AHandled := GLive.FDiagHandled;
  ACodes := GLive.FDiagCodes;
end;

function LiveDeclineNote: string;
begin
  Result := '';
  if GLive <> nil then Result := GLive.FDiagNote;
end;

function LiveResolveBusy: Boolean;
begin
  Result := (GLive <> nil)
    and (GLive.FResolving or GLive.FHasPending or GLive.FAnalysing);
end;

function LiveMemoryBytes: Int64;
begin
  Result := 0;
  if GLive = nil then Exit;
  Inc(Result, StringHeapBytes(GLive.FPendContent));
  Inc(Result, ArrayHeapBytes(Length(GLive.FPendDiags), SizeOf(TLspErrorDiag)));
  for var I := 0 to High(GLive.FPendDiags) do
    Inc(Result, StringHeapBytes(GLive.FPendDiags[I].Code)
      + StringHeapBytes(GLive.FPendDiags[I].Message));
  Inc(Result, ArrayHeapBytes(Length(GLive.FResults), SizeOf(TQuickFix)));
  for var I := 0 to High(GLive.FResults) do
    with GLive.FResults[I] do
    begin
      Inc(Result, StringHeapBytes(Caption) + StringHeapBytes(NewText)
        + StringHeapBytes(Identifier) + StringHeapBytes(FollowUpUnit)
        + StringHeapBytes(OldUnit) + ArrayHeapBytes(Length(UnitNames), SizeOf(Pointer)));
      for var U in UnitNames do
        Inc(Result, StringHeapBytes(U));
    end;
end;

procedure LiveStatusInfo(out AFile: string; out AAnalysing, AResolving,
  AFromLsp, AFresh: Boolean; out AFixCount: Integer);
begin
  AFile := '';
  AAnalysing := False;
  AResolving := False;
  AFromLsp := False;
  AFresh := False;
  AFixCount := 0;
  if GLive = nil then Exit;
  AFile := GLive.FFile;
  AAnalysing := GLive.FAnalysing;
  AResolving := GLive.FResolving;
  AFromLsp := GLive.FResFromLsp;
  // "Fresh" = the published results belong to the buffer state we are
  // currently watching (same file AND same content hash).
  AFresh := (GLive.FResFile <> '') and SameText(GLive.FResFile, GLive.FFile)
    and (GLive.FResHash = GLive.FHash);
  AFixCount := Length(GLive.FResults);
end;

function LiveStoppedReason: string;
begin
  if GLive = nil then Exit('');
  Result := GLive.FTickError;
end;

procedure LiveRefreshAfterCompile;
begin
  if GLive <> nil then
    GLive.FCompileRefreshPending := True;   // state only - tick acts on it
end;

function LiveFixesForLine(const AFile: string; ALine0: Integer): TArray<TQuickFix>;
begin
  Result := nil;
  if (GLive = nil) or not GLive.HasFresh(AFile) then Exit;
  for var F in GLive.FResults do
    if F.Line = ALine0 then
      Result := Result + [F];
end;

function LiveAllFixes(const AFile: string; out AFixes: TArray<TQuickFix>): Boolean;
begin
  AFixes := nil;
  Result := (GLive <> nil) and GLive.HasFresh(AFile);
  if Result then
    AFixes := Copy(GLive.FResults);
end;

procedure LiveResetResults;
begin
  if GLive = nil then Exit;
  // State only - no window operation (this can arrive from an IDE
  // notifier). The next poll tick re-arms the analysis for the active
  // buffer and hides the hint while there are no results.
  GLive.FResults := nil;
  GLive.FResSource := '';
  GLive.FResDiagSig := 0;
  GLive.FResFile := '';
  GLive.FResHash := 0;
  GLive.FResFromLsp := False;
  GLive.FHasPending := False;
  GLive.FFile := '';
  GLive.FHash := 0;
  GLive.FDirty := False;
end;

// ---------------------------------------------------------------------------
//  "Show all quick fixes" overview dialog
// ---------------------------------------------------------------------------

type
  TQuickFixListDialog = class(TForm)
  private
    FList: TListView;
    FFixes: TArray<TQuickFix>;
    FBtnGoto: TButton;
    FBtnClose: TButton;
    FBtnKind: TButton;
    FBtnApply: TButton;
    procedure DoDblClick(Sender: TObject);
    procedure DoGotoClick(Sender: TObject);
    procedure DoCloseClick(Sender: TObject);
    procedure DoKindClick(Sender: TObject);
    procedure DoApplyClick(Sender: TObject);
    procedure DoItemChecked(Sender: TObject; Item: TListItem);
  public
    HasChosen: Boolean;
    ChosenFix: TQuickFix;
    /// <summary>The unit the fixes belong to (for "Apply ticked").</summary>
    FileName: string;
    /// <summary>After "Apply ticked": what happened.</summary>
    BatchReport: string;
    constructor CreateDialog(AOwner: TComponent;
      const AFixes: TArray<TQuickFix>);
  end;

constructor TQuickFixListDialog.CreateDialog(AOwner: TComponent;
  const AFixes: TArray<TQuickFix>);
var
  Col: TListColumn;
  Item: TListItem;
  Panel: TPanel;
begin
  inherited CreateNew(AOwner);
  Caption := 'Quick fixes in this unit';
  Width := 760;
  Height := 440;
  Position := poScreenCenter;
  BorderStyle := bsSizeable;
  HasChosen := False;

  // Line-sorted copy; rows map back through Item.Data (sortable list).
  FFixes := Copy(AFixes);
  TArray.Sort<TQuickFix>(FFixes, TComparer<TQuickFix>.Construct(
    function(const L, R: TQuickFix): Integer
    begin
      Result := L.Line - R.Line;
      if Result = 0 then Result := L.Col - R.Col;
    end));

  FList := TListView.Create(Self);
  FList.Parent := Self;
  FList.Align := alClient;
  FList.AlignWithMargins := True;
  FList.ViewStyle := vsReport;
  FList.ReadOnly := True;
  FList.RowSelect := True;
  FList.Checkboxes := True;   // batch: tick fixes, "Apply ticked"
  FList.OnDblClick := DoDblClick;
  FList.OnItemChecked := DoItemChecked;
  Col := FList.Columns.Add; Col.Caption := 'Line';    Col.Width := 70;
    Col.Alignment := taRightJustify;
  Col := FList.Columns.Add; Col.Caption := 'Kind';    Col.Width := 190;
  Col := FList.Columns.Add; Col.Caption := 'Fix';     Col.Width := 300;
  Col := FList.Columns.Add; Col.Caption := 'Details'; Col.Width := 260;

  Panel := TPanel.Create(Self);
  Panel.Parent := Self;
  Panel.Align := alBottom;
  Panel.Height := 40;
  Panel.BevelOuter := bvNone;

  FBtnClose := TButton.Create(Self);
  FBtnClose.Parent := Panel;
  FBtnClose.Caption := '&Close';
  FBtnClose.Align := alRight;
  FBtnClose.AlignWithMargins := True;
  FBtnClose.Cancel := True;
  FBtnClose.OnClick := DoCloseClick;

  FBtnGoto := TButton.Create(Self);
  FBtnGoto.Parent := Panel;
  FBtnGoto.Caption := '&Go to && fix';
  FBtnGoto.Align := alRight;
  FBtnGoto.Width := 110;
  FBtnGoto.AlignWithMargins := True;
  FBtnGoto.Default := True;
  FBtnGoto.OnClick := DoGotoClick;

  FBtnApply := TButton.Create(Self);
  FBtnApply.Parent := Panel;
  FBtnApply.Caption := '&Apply ticked';
  FBtnApply.Align := alRight;
  FBtnApply.Width := 110;
  FBtnApply.AlignWithMargins := True;
  FBtnApply.Enabled := False;
  FBtnApply.OnClick := DoApplyClick;

  FBtnKind := TButton.Create(Self);
  FBtnKind.Parent := Panel;
  FBtnKind.Caption := '&Tick all of this kind';
  FBtnKind.Align := alLeft;
  FBtnKind.Width := 150;
  FBtnKind.AlignWithMargins := True;
  FBtnKind.OnClick := DoKindClick;

  FList.Items.BeginUpdate;
  try
    for var I := 0 to High(FFixes) do
    begin
      Item := FList.Items.Add;
      Item.Data := Pointer(NativeInt(I));
      Item.Caption := IntToStr(FFixes[I].Line + 1);
      Item.SubItems.Add(QuickFixKindText(FFixes[I].Kind));
      Item.SubItems.Add(FFixes[I].Caption);
      case FFixes[I].Kind of
        qfAddUnit:
          Item.SubItems.Add('uses: ' + string.Join(', ', FFixes[I].UnitNames));
        qfRenameIdent, qfFixUsesName:
          Item.SubItems.Add('-> ' + FFixes[I].NewText);
        qfRemoveUses:
          Item.SubItems.Add('remove ' + FFixes[I].OldUnit);
      else
        Item.SubItems.Add('');
      end;
    end;
    if FList.Items.Count > 0 then
      FList.Items[0].Selected := True;
  finally
    FList.Items.EndUpdate;
  end;

  EnableListViewSorting(FList);
  EnableThemes(Self);
  PrepareDialog(Self, AOwner);
end;

procedure TQuickFixListDialog.DoGotoClick(Sender: TObject);
begin
  if FList.Selected = nil then Exit;
  var Idx := NativeInt(FList.Selected.Data);
  if (Idx < 0) or (Idx > High(FFixes)) then Exit;
  ChosenFix := FFixes[Idx];
  HasChosen := True;
  ModalResult := mrOk;
end;

procedure TQuickFixListDialog.DoDblClick(Sender: TObject);
begin
  DoGotoClick(Sender);
end;

procedure TQuickFixListDialog.DoItemChecked(Sender: TObject; Item: TListItem);
begin
  var Any := False;
  for var I := 0 to FList.Items.Count - 1 do
    if FList.Items[I].Checked then Any := True;
  FBtnApply.Enabled := Any;
end;

// ticks every fix of the SELECTED row's kind ("remove all unused variables")
procedure TQuickFixListDialog.DoKindClick(Sender: TObject);
begin
  if FList.Selected = nil then
  begin
    ShowThemedMessage('Select a fix of the kind to tick first.');
    Exit;
  end;
  var Kind := FFixes[NativeInt(FList.Selected.Data)].Kind;
  for var I := 0 to FList.Items.Count - 1 do
    if FFixes[NativeInt(FList.Items[I].Data)].Kind = Kind then
      FList.Items[I].Checked := True;
end;

procedure TQuickFixListDialog.DoApplyClick(Sender: TObject);
var
  Ticked: TArray<TQuickFix>;
  Report: string;
begin
  Ticked := nil;
  for var I := 0 to FList.Items.Count - 1 do
    if FList.Items[I].Checked then
      Ticked := Ticked + [FFixes[NativeInt(FList.Items[I].Data)]];
  if Length(Ticked) = 0 then Exit;
  var Applied := ApplyQuickFixBatch(FileName, Ticked, nil, Report);
  BatchReport := Format('%d of %d fix(es) applied (in the editor - Ctrl+Z undoes ' +
    'them one by one).', [Applied, Length(Ticked)]);
  if Report <> '' then
    BatchReport := BatchReport + sLineBreak + sLineBreak + 'Not applied:' + sLineBreak + Report;
  // the list is stale now - the live check re-analyses the unit
  ModalResult := mrOk;
end;

procedure TQuickFixListDialog.DoCloseClick(Sender: TObject);
begin
  ModalResult := mrCancel;
end;

procedure ShowAllQuickFixes;
var
  Ctx: TEditorContext;
  Fixes: TArray<TQuickFix>;
  Waited: Integer;
begin
  if Editor = nil then Exit;
  Ctx := Editor.GetCurrentContext;
  if (Ctx.FileName = '') or not SameText(ExtractFileExt(Ctx.FileName), '.pas') then
  begin
    ShowThemedMessage('Open a .pas unit first.');
    Exit;
  end;

  if not LiveAllFixes(Ctx.FileName, Fixes) then
  begin
    // NOTHING CAN ANSWER? Then do not make the user wait (audit #37,
    // L3o): without an LSP session - or with the live checker stopped -
    // the 8 s hourglass below ended in "try again in a moment" every
    // time. Say what is missing instead.
    var Stopped := LiveStoppedReason;
    if Stopped <> '' then
    begin
      ShowThemedMessage('The live checker stopped after an error, so there ' +
        'is nothing to show:' + sLineBreak + sLineBreak + Stopped);
      Exit;
    end;
    if TLspManager.Instance.PeekClient = nil then
    begin
      ShowThemedMessage('No DelphiLSP session is running for this project, ' +
        'so there are no live quick fixes yet. Open or edit a unit (or run ' +
        'a refactoring) to start one, then try again.');
      Exit;
    end;
    // No fresh analysis for the current buffer state yet: re-arm one (the
    // same state-only signal the post-compile refresh uses - the poll
    // tick acts on it) and wait briefly for the result.
    LiveRefreshAfterCompile;
    Waited := 0;
    Screen.Cursor := crHourGlass;
    try
      while (Waited < 8000) and not LiveAllFixes(Ctx.FileName, Fixes) do
      begin
        Sleep(100);
        Inc(Waited, 100);
        Application.ProcessMessages;   // live tick + queued results run here
      end;
    finally
      Screen.Cursor := crDefault;
    end;
    if not LiveAllFixes(Ctx.FileName, Fixes) then
    begin
      ShowThemedMessage('The live analysis produced no result for this unit yet - ' +
        'try again in a moment.');
      Exit;
    end;
  end;

  if Length(Fixes) = 0 then
  begin
    ShowThemedMessage('No quick fixes found in this unit.');
    Exit;
  end;

  var Dlg := TQuickFixListDialog.CreateDialog(Application.MainForm, Fixes);
  try
    Dlg.FileName := Ctx.FileName;
    Dlg.ShowModal;
    if Dlg.BatchReport <> '' then
      ShowThemedMessage(Dlg.BatchReport)
    else if Dlg.HasChosen then
    begin
      // Jump to the fix and open the regular chooser popup there - it
      // offers the unit choice / target section exactly like the caret
      // lightbulb does.
      Editor.GotoLocation(Ctx.FileName, Dlg.ChosenFix.Line, Dlg.ChosenFix.Col,
        Dlg.ChosenFix.TokenLen);
      Application.ProcessMessages;   // let the editor scroll + place the caret
      LiveShowFixAtCaret(Ctx.FileName);
    end;
  finally
    Dlg.Free;
  end;
end;

// ---------------------------------------------------------------------------
//  Public entry points
// ---------------------------------------------------------------------------

procedure WithWaitCursor(AProc: TProc);
begin
  Screen.Cursor := crHourGlass;
  try AProc; finally Screen.Cursor := crDefault; end;
end;

procedure AddUnitForIdentifierAtCursor;
var
  Ctx: TEditorContext;
  Missing: TArray<TMissingIdent>;
  Chosen: TMissingIdent;
  Found: Boolean;
begin
  if Editor = nil then Exit;
  Ctx := Editor.GetCurrentContext;
  if Ctx.FileName = '' then Exit;

  Missing := nil;
  WithWaitCursor(procedure begin Missing := GatherMissing(Ctx.FileName, nil); end);

  // Prefer the missing identifier at the caret; else the word under it.
  Found := False;
  for var M in Missing do
    if (M.Line + 1 = Ctx.Line) and SameText(M.Identifier, Ctx.WordAtCursor) then
    begin Chosen := M; Found := True; Break; end;
  if not Found then
    for var M in Missing do
      if SameText(M.Identifier, Ctx.WordAtCursor) then
      begin Chosen := M; Found := True; Break; end;

  if not Found then
  begin
    // Not flagged by LSP - offer it anyway if the index knows the word.
    var Hits := DedupeByUnitName(TUnitIndex.Instance.Lookup(Ctx.WordAtCursor));
    if Length(Hits) = 0 then
    begin
      ShowThemedMessage(Format('No unit found for "%s" (and it is not reported as ' +
        'an undeclared identifier).', [Ctx.WordAtCursor]));
      Exit;
    end;
    Chosen.Identifier := Ctx.WordAtCursor;
    Chosen.Line := Ctx.Line - 1;
    Chosen.Units := Hits;
    Chosen.Section := usInterface;
    // No diagnostic line at hand: mark generic when only generic
    // declarations exist (the word can only be used as "Name<...>").
    Chosen.GenericUse := True;
    for var H in Hits do
      if not H.IsGeneric then
      begin
        Chosen.GenericUse := False;
        Break;
      end;
  end;

  // One obvious choice -> apply straight away; else show the chooser popup.
  if Length(Chosen.Units) = 1 then
  begin
    if not ApplyOne(Ctx.FileName, Chosen.Units[0].UnitName, Chosen.Section) then
      ShowThemedMessage(Format('"%s" is already reachable in uses, or the clause ' +
        'could not be rewritten (e.g. IFDEFs inside it).',
        [Chosen.Units[0].UnitName]));
    Exit;
  end;

  // Several candidates -> the quick-fix chooser popup at the caret.
  var Disp := Chosen.Identifier;
  if Chosen.GenericUse then Disp := Disp + '<>';
  var F := Default(TQuickFix);
  F.Kind := qfAddUnit;
  F.Line := Chosen.Line;
  F.Identifier := Disp;
  F.Section := Chosen.Section;
  F.Caption := Format('Add unit for "%s"', [Disp]);
  for var H in Chosen.Units do
    F.UnitNames := F.UnitNames + [H.UnitName];

  var Pt: TPoint;
  var Popup := TQuickFixPopup.CreatePopup(Ctx.FileName, [F]);
  if CaretScreenPos(Pt) then Popup.ShowAt(Pt)
  else Popup.ShowAt(Mouse.CursorPos);
end;

procedure ResolveMissingUnits;
var
  Ctx: TEditorContext;
  Missing: TArray<TMissingIdent>;
begin
  if Editor = nil then Exit;
  Ctx := Editor.GetCurrentContext;
  if Ctx.FileName = '' then
  begin ShowThemedMessage('No active editor file.'); Exit; end;

  Missing := nil;
  WithWaitCursor(procedure begin Missing := GatherMissing(Ctx.FileName, nil); end);
  if Length(Missing) = 0 then
  begin
    ShowThemedMessage('No unresolved identifiers with a known unit were found.');
    Exit;
  end;
  var Dlg := TAutoImportDialog.CreateDialog(Application.MainForm, Ctx.FileName, Missing);
  try
    Dlg.ShowModal;
  finally
    Dlg.Free;
  end;
end;

// The last line of the top-level section AKeyword inside [AFrom, ATo], or
// -1. A section ends at the next top-level keyword.
function UnitSectionEnd(const ALines: TArray<string>; const AKeyword: string;
  AFrom, ATo: Integer): Integer;
const
  // CONSTRUCTOR / DESTRUCTOR were missing until issue #57: a const section
  // followed by a constructor implementation ran to the END OF THE FILE, and
  // "declare as constant" appended its line behind the last routine's 'end;'.
  // BEGIN is only ever reached when none of the routine keywords broke first,
  // i.e. a program's own main block.
  Enders: array[0..15] of string = ('TYPE', 'CONST', 'VAR', 'RESOURCESTRING',
    'THREADVAR', 'PROCEDURE', 'FUNCTION', 'CONSTRUCTOR', 'DESTRUCTOR',
    'CLASS', 'IMPLEMENTATION', 'INTERFACE', 'INITIALIZATION', 'FINALIZATION',
    'BEGIN', 'END.');
var
  I, J, Last: Integer;
  T, U: string;
  Masked: TArray<string>;

  function TopLevel(ALine: Integer): Boolean;
  begin
    Result := Length(ALines[ALine]) - Length(TrimLeft(ALines[ALine])) <= 2;
  end;

  // A banner comment ('{ TFoo }') or a doc block before the next routine is
  // NOT part of the section above it, so it must not extend it - otherwise
  // the new declaration lands between the comment and what it documents.
  // Read off the masked text, so a comment spanning several lines counts
  // as a whole.
  function CarriesCode(ALine: Integer): Boolean;
  begin
    Result := (ALine <= High(Masked)) and (Trim(Masked[ALine]) <> '');
  end;

  function StartsAnother(const AUpper: string): Boolean;
  var
    E: string;
  begin
    for E in Enders do
      if (AUpper = E) or AUpper.StartsWith(E + ' ') then Exit(True);
    Result := False;
  end;

begin
  Result := -1;
  Masked := MaskCommentsAndStrings(ALines);
  for I := Max(0, AFrom) to Min(High(ALines), ATo) do
  begin
    T := Trim(StripLineComment(ALines[I]));
    U := UpperCase(T);
    if not TopLevel(I) then Continue;
    if (U = UpperCase(AKeyword)) or U.StartsWith(UpperCase(AKeyword) + ' ') then
    begin
      // walk to the end of THIS section
      Last := I;
      for J := I + 1 to Min(High(ALines), ATo) do
      begin
        T := Trim(StripLineComment(ALines[J]));
        U := UpperCase(T);
        if (T <> '') and TopLevel(J) and StartsAnother(U) then Break;
        if (T <> '') and CarriesCode(J) then Last := J;
      end;
      Result := Last;
    end;
  end;
end;

// Where a NEW top-level section goes in [AFrom, ATo]: before the first
// type / var / routine, which is also where a constant must stand when a
// type below it uses it.
function UnitSectionAnchor(const ALines: TArray<string>; AFrom,
  ATo: Integer): Integer;
var
  I, Stop: Integer;
  T, U: string;
begin
  Stop := Min(High(ALines), ATo);
  Result := Min(High(ALines) + 1, Max(0, AFrom));
  I := Max(0, AFrom);
  while I <= Stop do
  begin
    T := Trim(StripLineComment(ALines[I]));
    U := UpperCase(T);
    if T = '' then
    begin
      Inc(I);
      Continue;
    end;
    // skip the section's own uses clause - it may wrap over lines
    if U.StartsWith('USES') then
    begin
      while (I <= Stop) and (Pos(';', StripLineComment(ALines[I])) = 0) do Inc(I);
      Inc(I);
      Result := I;
      Continue;
    end;
    if (U = 'TYPE') or U.StartsWith('TYPE ') or (U = 'VAR') or U.StartsWith('VAR ')
      or (U = 'CONST') or U.StartsWith('CONST ') or (U = 'RESOURCESTRING')
      or U.StartsWith('PROCEDURE ') or U.StartsWith('FUNCTION ')
      or U.StartsWith('CLASS ') or (U = 'IMPLEMENTATION') or (U = 'END.') then
      Exit(I);
    Inc(I);
  end;
end;

end.

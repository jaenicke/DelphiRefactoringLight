(*
 * Copyright (c) 2026 Sebastian Jänicke (github.com/jaenicke)
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *)
unit Expert.ExtractInterfaceWizard;

{
  Wizard plumbing for "Extract interface from class" and "Add to existing
  interface". Both entry points share the same dialog.

  Flow:
    1. Read editor cursor; parse the enclosing class via Expert.Extract-
       Interface (text-based).
    2. For Add-to-existing: scan all project units for IXxx = interface
       declarations and pass them as a picker.
    3. Open the modal dialog. User selects members + interface name +
       target file (extract) or target interface (add).
    4. On OK:
         - For ExtractNew: write the new unit file to disk; insert a
           Forms/uses reference to it into the source unit and add
           Interface to the class's ancestor list; for any selected
           field, synthesise property + getter + setter on the class.
         - For AddToExisting: splice the new declarations into the
           existing interface body; rewrite the class same way as above.
    5. All edits to the source unit run through IOTAEditWriter so they
       are undoable.
}

interface

uses
  Expert.ExtractInterface;

procedure ExtractInterfaceFromClass;
procedure AddToExistingInterface;
/// <summary>For a class that does NOT descend from TInterfacedObject,
///  adds full IInterface support directly to the class: `IInterface`
///  in the ancestor list, FRefCount field, NewInstance + After-
///  Construction overrides (to mirror TInterfacedObject's
///  initial-refcount-1 trick) and the three IInterface methods
///  (QueryInterface / _AddRef / _Release). Once applied the instance
///  is held purely as an IInterface and frees itself when the last
///  reference drops.</summary>
procedure DelegateInterfaceImplementation;

/// <summary>Adds IInterface support to the class at (AFile, ALine1) without
///  any UI. APREVIEW writes nothing and returns the generated declaration
///  and implementation in AReport; otherwise AReport is the summary the menu
///  entry shows. MAIN THREAD.</summary>
function DelegateIInterfaceHeadless(const AFile: string; ALine1: Integer;
  APreview: Boolean; out AReport, AError: string): Boolean;

/// <summary>Extract-interface without any UI: APREVIEW returns the
///  interface text that WOULD be written (AInterfaceText) and the parsed
///  class in AInfo, otherwise the same apply the dialog triggers runs.
///  AMEMBERS (member names) replaces the dialog's selection; empty = the
///  dialog's default (public + published methods and properties).
///  ACHANGEBASETO is a base class to derive from instead, applied with the
///  extraction - AInfo.IInterface suggests one when the class cannot carry
///  an interface as it stands (issue #46); '' leaves the ancestor alone.
///  AADDIINTERFACE is the other half of that offer: QueryInterface /
///  _AddRef / _Release go into the CLASS, its ancestor stays.
///  AGROUPPROPERTIES puts the interface's properties at its end (issue
///  #59). The tool decides this per call rather than from the IDE setting
///  the dialog remembers, so an answer does not depend on hidden state.
///  AInfo.SourceUnitTypes names the types the interface needs that the
///  SOURCE unit itself declares (issue #60) - the new unit does not
///  compile until they are moved, and a uses entry back would be a
///  circular reference.
///  MAIN THREAD.</summary>
function ExtractInterfaceHeadless(const AFile: string; ALine1: Integer;
  AAddToExisting: Boolean; const AInterfaceName, ATargetFile: string;
  const AMembers: TArray<string>; APreview: Boolean;
  out AInfo: TExtractInterfaceInfo; out AInterfaceText, AError: string;
  const AChangeBaseTo: string = ''; AAddIInterface: Boolean = False;
  AGroupProperties: Boolean = False): Boolean;

implementation

uses
  System.SysUtils, System.Classes, System.IOUtils, System.StrUtils,
  System.Character, System.Generics.Collections,
  System.UITypes,
  Vcl.Dialogs, Vcl.Forms, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls,
  {$IFNDEF STANDALONE_BUILD}ToolsAPI,{$ENDIF} 
  Expert.EditorHelperIntf, Expert.ExtractInterfaceDialog,   // engine: interface uses
  Expert.DialogHelper, Expert.LspManager, Lsp.Client, Lsp.Uri, Lsp.Protocol,
  Expert.InterfaceLinks, Expert.ScopeFiles,
  Expert.MethodEdit, Expert.UnitIndex,   // the units the interface needs
  Expert.UsesEditor,   // the existing target gets what it needs
  Delphi.FileEncoding, Expert.PascalScanner;

function StringListToArray(ASL: TStringList): TArray<string>;
var
  I: Integer;
begin
  SetLength(Result, ASL.Count);
  for I := 0 to ASL.Count - 1 do Result[I] := ASL[I];
end;

procedure WriteLinesEnc(const AFile: string; const ALines: TArray<string>);
var
  Enc: TEncoding;
  Content: string;
begin
  if TFile.Exists(AFile) then
    Enc := TDelphiFileEncoding.Detect(AFile)
  else
    Enc := TEncoding.UTF8;
  Content := string.Join(sLineBreak, ALines);
  TDelphiFileEncoding.WriteAll(AFile, Content, Enc);
end;

procedure WriteTextEnc(const AFile, AContent: string);
var
  Enc: TEncoding;
begin
  if TFile.Exists(AFile) then
    Enc := TDelphiFileEncoding.Detect(AFile)
  else
    Enc := TEncoding.UTF8;
  TDelphiFileEncoding.WriteAll(AFile, AContent, Enc);
end;

/// <summary>Reads the lines of a unit, preferring the IDE's live editor
///  buffer over the on-disk file. Ensures we modify the user's current
///  unsaved state, not a stale copy.</summary>
/// <summary>True for a constructor / destructor / class member - none of
///  which an interface can declare (audit #39, M38b).</summary>
function IsCtorOrDtor(const AMember: TClassMember): Boolean;
var
  U: string;
begin
  U := UpperCase(TrimLeft(AMember.Signature));
  Result := AMember.IsClassMember
    or U.StartsWith('CONSTRUCTOR') or U.StartsWith('DESTRUCTOR')
    or U.StartsWith('CLASS ');
end;

function ReadSourceLines(const AFile: string): TArray<string>;
var
  Content: string;
begin
  if Editor.ReadEditorContent(AFile, Content) then
    // ANY line ending (audit #39, M38f): splitting on sLineBreak alone
    // returned an LF-only buffer - a unit checked out without autocrlf -
    // as ONE line, and then "no class declaration found around line 4".
    Result := Content.Replace(#13#10, #10).Replace(#13, #10).Split([#10],
      TStringSplitOptions.None)
  else
    Result := TDelphiFileEncoding.ReadLines(AFile);
end;

/// <summary>Writes lines back to a unit. Pushes through IOTAEditWriter
///  via Editor.ReplaceFileContent so the IDE sees the change
///  instantly and it is part of the undo stack. Falls back to a direct
///  disk write only if the file is not open in the IDE.</summary>
procedure WriteSourceLines(const AFile: string; const ALines: TArray<string>);
var
  NewContent: string;
begin
  NewContent := string.Join(sLineBreak, ALines);
  if not Editor.ReplaceFileContent(AFile, NewContent) then
    WriteLinesEnc(AFile, ALines);
end;

/// <summary>Adds AFile to the active project. Goes through the
///  IEditorHelper, which uses IOTAProject.AddFile in the IDE and a
///  direct .dproj XML edit in standalone. Idempotent.</summary>
procedure AddFileToActiveProject(const AFile: string);
begin
  Editor.AddFileToActiveProject(AFile);
end;

function IsPrimitiveType(const AUpper: string): Boolean;
begin
  Result :=
    (AUpper = 'INTEGER') or (AUpper = 'STRING') or (AUpper = 'BOOLEAN') or
    (AUpper = 'BYTE') or (AUpper = 'WORD') or (AUpper = 'CARDINAL') or
    (AUpper = 'INT64') or (AUpper = 'UINT64') or
    (AUpper = 'CHAR') or (AUpper = 'ANSICHAR') or (AUpper = 'WIDECHAR') or
    (AUpper = 'DOUBLE') or (AUpper = 'EXTENDED') or (AUpper = 'SINGLE') or
    (AUpper = 'REAL') or (AUpper = 'CURRENCY') or
    (AUpper = 'POINTER') or (AUpper = 'VARIANT') or (AUpper = 'PCHAR') or
    (AUpper = 'PANSICHAR') or (AUpper = 'PWIDECHAR') or
    (AUpper = 'NATIVEINT') or (AUpper = 'NATIVEUINT') or
    (AUpper = 'SHORTINT') or (AUpper = 'SMALLINT') or (AUpper = 'LONGINT') or
    (AUpper = 'TOBJECT');
end;

procedure CollectTypesFromSignature(const ASig: string;
  ATypes: TDictionary<string, Boolean>);
// Walks a Pascal signature, harvesting every identifier that appears
// in a type position: after a ':', inside '<...>' generic angles.
var
  I, Start: Integer;
  Ident, U: string;
begin
  I := 1;
  while I <= Length(ASig) do
  begin
    if (ASig[I] = ':') or (ASig[I] = '<') or (ASig[I] = ',') then
    begin
      Inc(I);
      while (I <= Length(ASig)) and (ASig[I] = ' ') do Inc(I);
      Start := I;
      while (I <= Length(ASig)) and (IsIdentChar(ASig[I]) or (ASig[I] = '.')) do Inc(I);
      if I > Start then
      begin
        Ident := Copy(ASig, Start, I - Start);
        U := UpperCase(Ident);
        if (Ident <> '') and Ident[1].IsLetter and not IsPrimitiveType(U) then
          ATypes.AddOrSetValue(Ident, True);
      end;
    end
    else
      Inc(I);
  end;
end;

/// <summary>LSP-based: for every type identifier referenced by the
///  selected interface members, calls textDocument/definition on a
///  position in the source file where that identifier occurs and maps
///  the resolved file path back to a unit name. Returns the dedup'd
///  list of unit names. Used to seed the new interface unit's uses
///  with exactly the units that are actually needed - not everything
///  the source unit happened to bring along.</summary>
/// <summary>Stats from one ResolveUsesViaLsp run, populated even on
///  partial failure. Used by callers to surface what actually happened
///  in the success message (so the user can tell whether LSP ran).</summary>
type
  TResolveUsesStats = record
    TypesAttempted: Integer;
    TypesResolved: Integer;
    LspAvailable: Boolean;
    LspError: string;
    /// <summary>The target unit was there and got the interface ADDED -
    /// the message says which of the two happened.</summary>
    ExtendedExisting: Boolean;
    /// <summary>Units the interface needs that could not be added to an
    /// existing target's uses clause (a conditional clause, say). Named
    /// rather than written in silence.</summary>
    UnresolvedNote: string;
    /// <summary>Types the interface needs that are declared in the SOURCE
    ///  unit itself (issue #60). A uses entry back to it cannot be the
    ///  answer - both clauses would name each other and that is F2047 - so
    ///  the new unit does not compile until those declarations are moved
    ///  by hand. It used to happen in silence; now it is reported.</summary>
    TypesFromSourceUnit: TArray<string>;
  end;

type
  TTypeRef = record
    TypeName: string;
    /// <summary>1-based source line where the member that referenced
    ///  this type lives. We search inside this line (and a couple of
    ///  surrounding lines for multi-line method signatures) instead of
    ///  walking the whole file.</summary>
    SourceLine: Integer;
  end;

/// <summary>The units the INTERFACE TEXT itself needs, for what DelphiLSP
///  could not resolve: every identifier of the generated interface is
///  looked up in the identifier index, and a unit is only named when the
///  SOURCE unit's own uses clause has it - the class compiled there, so
///  that is where its types come from. The same rule the method move
///  follows (1.21.0).
///  WHY, user 2026-10-17: "In der Interfaceunit sind alle Units in der
///  uses kopiert. Dabei will man mit Interfaces ja gerade entkoppeln." The
///  fallback used to be the source's WHOLE interface-uses clause, which is
///  exactly the coupling an extracted interface is meant to remove.</summary>
function UnitsTheInterfaceNeeds(const AInfo: TExtractInterfaceInfo;
  const ASoFar: TArray<string>; out AIdents: TArray<string>): TArray<string>;
var
  Info: TExtractInterfaceInfo;
  Snap: IUnitSnapshot;
begin
  Result := nil;
  AIdents := nil;
  Snap := TUnitIndex.Instance.Snapshot;
  if Snap = nil then Exit;
  Info := AInfo;
  Info.NewUnitUses := ASoFar;
  Result := UnitsMovedCodeNeeds(
    ReadSourceLines(AInfo.SourceFile),
    SplitEditorLines(TExtractInterfaceEngine.BuildNewUnitText(Info)),
    SplitEditorLines(TExtractInterfaceEngine.BuildInterfaceText(Info)),
    function(const AIdent: string): TArray<string>
    begin
      Result := nil;
      for var H in Snap.Lookup(AIdent) do
      begin
        var Known := False;
        for var U in Result do
          if SameText(U, H.UnitName) then Known := True;
        if not Known then Result := Result + [H.UnitName];
      end;
    end, AIdents);
end;

function ResolveUsesViaLsp(const ASourceFile: string;
  const AMembers: TArray<TClassMember>;
  AStatusCallback: TProc<string>;
  out AStats: TResolveUsesStats): TArray<string>;
var
  TypeRefs: TList<TTypeRef>;
  SeenTypes: TDictionary<string, Boolean>;
  Units: TDictionary<string, Boolean>;
  Result_: TList<string>;
  SL: TStringList;
  Lines: TArray<string>;
  Client: TLspClient;
  M: TClassMember;
  Ref: TTypeRef;
  Content, Dproj, Pr, Dj: string;
  procedure Status(const S: string);
  begin
    if Assigned(AStatusCallback) then AStatusCallback(S);
  end;
  procedure AddTypeRef(const ATypeName: string; ALine: Integer);
  var
    Sig: TTypeRef;
    Key: string;
  begin
    if (ATypeName = '') or IsPrimitiveType(UpperCase(ATypeName)) then Exit;
    Key := UpperCase(ATypeName);
    if SeenTypes.ContainsKey(Key) then Exit;
    SeenTypes.Add(Key, True);
    Sig.TypeName := ATypeName;
    Sig.SourceLine := ALine;
    TypeRefs.Add(Sig);
  end;
  procedure CollectTypesAndLines(const M2: TClassMember);
  var
    Types: TDictionary<string, Boolean>;
    Tn: string;
  begin
    Types := TDictionary<string, Boolean>.Create;
    try
      CollectTypesFromSignature(M2.Signature, Types);
      if (M2.TypeName <> '') then Types.AddOrSetValue(M2.TypeName, True);
      for Tn in Types.Keys do
        AddTypeRef(Tn, M2.LineStart);
    finally
      Types.Free;
    end;
  end;
begin
  Result := nil;
  AStats := Default(TResolveUsesStats);
  TypeRefs := TList<TTypeRef>.Create;
  SeenTypes := TDictionary<string, Boolean>.Create;
  Units := TDictionary<string, Boolean>.Create;
  Result_ := TList<string>.Create;
  try
    for M in AMembers do
      if M.Selected then CollectTypesAndLines(M);
    AStats.TypesAttempted := TypeRefs.Count;
    if TypeRefs.Count = 0 then Exit;

    try
      Dproj := Editor.GetCurrentProjectDproj;
      Pr := Editor.GetProjectRoot;
      if Pr = '' then Pr := ExtractFilePath(ASourceFile);
      Dj := Editor.FindDelphiLspJson;
      Client := TLspManager.Instance.GetClient(Pr, Dproj, Dj);
      AStats.LspAvailable := True;
      Status('LSP: warming up source file for type resolution...');
      Client.EnsureFileAnalysed(ASourceFile, 30000, 10000, AStatusCallback);
    except
      on E: Exception do
      begin
        AStats.LspError := E.ClassName + ': ' + E.Message;
        Exit;
      end;
    end;

    // Use TStringList to split content - it handles CR / LF / CRLF
    // uniformly, where Split([sLineBreak]) misbehaves on mixed line
    // endings (which is exactly how the off-by-line bugs sneaked in
    // earlier: positions ended up pointing to the wrong line).
    SL := TStringList.Create;
    try
      if not Editor.ReadEditorContent(ASourceFile, Content) then
        Content := TDelphiFileEncoding.ReadAll(ASourceFile);
      SL.Text := Content;
      SetLength(Lines, SL.Count);
      for var I := 0 to SL.Count - 1 do Lines[I] := SL[I];
    finally
      SL.Free;
    end;

    for Ref in TypeRefs do
    begin
      // Search the member's known source line first. If we don't find
      // the identifier there (multi-line method signatures, comments,
      // ...) fall back to a small window around the member's line.
      var FoundLine: Integer := -1;
      var FoundCol: Integer := -1;
      var Tn := Ref.TypeName;
      var SearchStart: Integer := Ref.SourceLine - 1;       // 0-based
      var SearchEnd: Integer := Ref.SourceLine + 3;         // small look-ahead window
      if SearchStart < 0 then SearchStart := 0;
      if SearchEnd > High(Lines) then SearchEnd := High(Lines);
      for var I := SearchStart to SearchEnd do
      begin
        var L := Lines[I];
        var P: Integer := 1;
        while P > 0 do
        begin
          P := PosEx(Tn, L, P);
          if P = 0 then Break;
          var BeforeOK := (P = 1) or not IsIdentChar(L[P - 1]);
          var AfterOK := (P + Length(Tn) - 1 >= Length(L))
            or not IsIdentChar(L[P + Length(Tn)]);
          if BeforeOK and AfterOK then
          begin
            FoundLine := I;
            FoundCol := P - 1;
            Break;
          end;
          P := P + 1;
        end;
        if FoundLine >= 0 then Break;
      end;
      if FoundLine < 0 then Continue;

      Status('LSP: resolving ' + Tn + '...');
      try
        var Locs := Client.GotoDefinition(ASourceFile, FoundLine, FoundCol);
        if Length(Locs) > 0 then
        begin
          Inc(AStats.TypesResolved);
          var Path := TLspUri.FileUriToPath(Locs[0].Uri);
          if Path = '' then Continue;
          if SameText(ExtractFileName(Path), ExtractFileName(ASourceFile)) then
          begin
            // Declared in the unit we are extracting FROM: see
            // TResolveUsesStats.TypesFromSourceUnit.
            var KnownType := False;
            for var Known in AStats.TypesFromSourceUnit do
              if SameText(Known, Ref.TypeName) then KnownType := True;
            if not KnownType then
              AStats.TypesFromSourceUnit := AStats.TypesFromSourceUnit +
                [Ref.TypeName];
            Continue;
          end;
          var UnitName := ChangeFileExt(ExtractFileName(Path), '');
          var UU := UpperCase(UnitName);
          if (UnitName <> '') and not Units.ContainsKey(UU) then
          begin
            Units.Add(UU, True);
            Result_.Add(UnitName);
          end;
        end;
      except
        // single-type resolve failure is non-fatal
      end;
    end;
    Result := Result_.ToArray;
  finally
    TypeRefs.Free;
    SeenTypes.Free;
    Units.Free;
    Result_.Free;
  end;
end;

/// <summary>Extracts the interface-section uses clause of AFile as a
///  list of unit names (no trailing comma/semicolon, whitespace
///  trimmed). Used as a fallback when LSP resolution fails.</summary>
/// <summary>Returns A unioned with the entries of B that are not
///  already in A (case-insensitive). Used to top off LSP-resolved
///  uses with the source unit's own interface-uses as a safety net
///  when LSP could not resolve every type.</summary>
function UnionUnitNames(const A, B: TArray<string>): TArray<string>;
var
  Seen: TDictionary<string, Boolean>;
  L: TList<string>;
  S: string;
begin
  Seen := TDictionary<string, Boolean>.Create;
  L := TList<string>.Create;
  try
    for S in A do
      if S <> '' then
      begin
        if not Seen.ContainsKey(UpperCase(S)) then
        begin
          Seen.Add(UpperCase(S), True);
          L.Add(S);
        end;
      end;
    for S in B do
      if S <> '' then
      begin
        if not Seen.ContainsKey(UpperCase(S)) then
        begin
          Seen.Add(UpperCase(S), True);
          L.Add(S);
        end;
      end;
    Result := L.ToArray;
  finally
    L.Free;
    Seen.Free;
  end;
end;

function ExtractInterfaceUses(const AFile: string): TArray<string>;
var
  Lines: TArray<string>;
  I, Idx: Integer;
  U, L: string;
  InInterface: Boolean;
  Acc: string;
  Token: string;
  K: Integer;
  List: TList<string>;
begin
  Result := nil;
  Lines := TDelphiFileEncoding.ReadLines(AFile);
  InInterface := False;
  Idx := -1;
  for I := 0 to High(Lines) do
  begin
    U := UpperCase(Trim(Lines[I]));
    if U = 'INTERFACE' then InInterface := True
    else if U = 'IMPLEMENTATION' then Break;
    if InInterface and StartsText('USES', U) then begin Idx := I; Break; end;
  end;
  if Idx < 0 then Exit;
  // MASKED (audit #39, L7g): the raw text was concatenated, so
  // "System.SysUtils, // the RTL" and the next line ended up on ONE line
  // of the new unit - where the comment swallows the rest of the clause
  // including its ';'. Masking blanks comments, directives and strings
  // and keeps the positions, so the ';' we look for is a real one.
  var MaskedLines := MaskCommentsAndStrings(Lines);
  Acc := '';
  for I := Idx to High(MaskedLines) do
  begin
    Acc := Acc + ' ' + MaskedLines[I];
    if Pos(';', MaskedLines[I]) > 0 then Break;
  end;
  // Strip leading 'uses', trailing ';' and split by ','.
  L := Trim(Acc);
  if StartsText('uses', L) then Delete(L, 1, 4);
  L := Trim(L);
  if (L <> '') and (L[Length(L)] = ';') then
    L := Trim(Copy(L, 1, Length(L) - 1));
  List := TList<string>.Create;
  try
    for Token in L.Split([',']) do
    begin
      var T := Trim(Token);
      // Strip "in '<file>'" suffix on dpr-style entries.
      K := Pos(' in ', T);
      if K > 0 then T := Trim(Copy(T, 1, K - 1));
      if T <> '' then List.Add(T);
    end;
    Result := List.ToArray;
  finally
    List.Free;
  end;
end;

/// <summary>Opens AFile in the IDE so the user sees the freshly written
///  unit immediately.</summary>
procedure OpenModuleInIDE(const AFile: string);
{$IFNDEF STANDALONE_BUILD}
var
  MS: IOTAModuleServices;
{$ENDIF}
begin
{$IFNDEF STANDALONE_BUILD}
  // Never OpenModule a path that is not there: the IDE then tries to
  // CREATE the file and puts up a modal error box.
  if not TFile.Exists(AFile) then Exit;
  if Supports(BorlandIDEServices, IOTAModuleServices, MS) then
    MS.OpenModule(AFile);
{$ELSE}
  // Standalone has no IDE module manager. The new file lives on disk;
  // the user can open it manually. No-op.
{$ENDIF}
end;

function GetEditorCursorLine(out AFile: string; out ALine: Integer): Boolean;
var
  Ctx: TEditorContext;
begin
  Ctx := Editor.GetCurrentContext;
  AFile := Ctx.FileName;
  ALine := Ctx.Line;
  Result := (AFile <> '') and (ALine > 0);
end;

procedure ReplaceLinesInFile(const AFile: string; AStartLine, AEndLine: Integer;
  const ANewText: string);
var
  Lines: TArray<string>;
  Buf: TStringList;
  I: Integer;
begin
  Lines := TDelphiFileEncoding.ReadLines(AFile);
  Buf := TStringList.Create;
  try
    for I := 0 to AStartLine - 2 do Buf.Add(Lines[I]);
    Buf.Add(ANewText);
    for I := AEndLine to High(Lines) do Buf.Add(Lines[I]);
    WriteLinesEnc(AFile, StringListToArray(Buf));
  finally
    Buf.Free;
  end;
end;

procedure InsertAtLineInFile(const AFile: string; AAtLine: Integer;
  const ANewText: string);
var
  Lines: TArray<string>;
  Buf: TStringList;
  I: Integer;
begin
  Lines := TDelphiFileEncoding.ReadLines(AFile);
  Buf := TStringList.Create;
  try
    for I := 0 to AAtLine - 2 do Buf.Add(Lines[I]);
    Buf.Add(ANewText);
    for I := AAtLine - 1 to High(Lines) do Buf.Add(Lines[I]);
    WriteLinesEnc(AFile, StringListToArray(Buf));
  finally
    Buf.Free;
  end;
end;

procedure EnsureUsesContainsInLines(var ALines: TArray<string>;
  const AUnitName: string); forward;

{ ---------- IInterface: what the class needs before it can carry one ----------

  Extracting an interface rewrites the class header to "TFoo = class(TBase,
  IFoo)", and that only compiles when the class provides IInterface's three
  methods. Issue #46 reported the consequence: the extracted interface was
  right and the class stopped compiling, because it descended from TObject.
  The rule itself is pure (TExtractInterfaceEngine.IInterfaceNeedOf); what
  lives here is the part that needs the IDE - resolving a base class we do
  not know by name through the type graph and the identifier index. }

/// <summary>Walks a base class's ancestors: ibkImplements as soon as one of
///  them lists IInterface / IUnknown or is a known implementer, ibkOther
///  when the chain is resolved and ends without one (changing THAT ancestor
///  would drop the chain), ibkUnknown when a name cannot be resolved -
///  which is reported rather than guessed at.</summary>
function IInterfaceBaseResolverFor(AGraph: TTypeGraph): TIInterfaceBaseResolver;
begin
  Result :=
    function(const ABaseClass: string): TIInterfaceBaseKind
    var
      Name: string;
      Decl: TTypeDecl;
    begin
      Name := ABaseClass;
      // A hierarchy, not a cycle - but a broken source could be one.
      for var Step := 1 to 16 do
      begin
        case TExtractInterfaceEngine.KnownIInterfaceBaseKind(Name) of
          ibkImplements: Exit(ibkImplements);
          // TObject / TPersistent: resolved, and nothing on the way
          // implemented it.
          ibkTObjectLike: Exit(ibkOther);
        end;
        if (AGraph = nil) or not AGraph.FindType(Name, Decl) then Exit(ibkUnknown);
        if Decl.IsInterface then Exit(ibkUnknown);
        for var Parent in Decl.Parents do
          if SameText(Parent, 'IInterface') or SameText(Parent, 'IUnknown') then
            Exit(ibkImplements);
        // "TFoo = class" with no list is a TObject descendant.
        if Length(Decl.Parents) = 0 then Exit(ibkOther);
        Name := Decl.Parents[0];
      end;
      Result := ibkUnknown;
    end;
end;

/// <summary>Fills AInfo.IInterface. The graph is built over the source file
///  alone and resolves everything else through the identifier index, so a
///  VCL base (TForm -> ... -> TComponent) costs a handful of lookups and no
///  project scan. Main thread: the reader looks at editor buffers.</summary>
procedure FillIInterfaceVerdict(const ALines: TArray<string>;
  var AInfo: TExtractInterfaceInfo);
var
  Graph: TTypeGraph;
begin
  Graph := nil;
  try
    try
      Graph := TTypeGraph.Create([AInfo.SourceFile], EditorOrDiskReader());
    except
      // Without a graph only the names the engine knows are decided, and
      // the verdict says "could not be determined" for the rest. A failing
      // index must never cost the extraction.
      Graph := nil;
    end;
    AInfo.IInterface := TExtractInterfaceEngine.IInterfaceNeedOf(ALines,
      AInfo.ClassDeclLine, AInfo.ClassEndLine, AInfo.ClassName,
      IInterfaceBaseResolverFor(Graph));
  finally
    Graph.Free;
  end;
end;

/// <summary>Changes the class's base class when AInfo asks for it. Runs
///  BEFORE the interface joins the ancestor list, because the plan replaces
///  the FIRST entry - which the interface would otherwise be.</summary>
procedure ChangeBaseClassInLines(var ALines: TArray<string>; ADeclLine: Integer;
  const AInfo: TExtractInterfaceInfo);
var
  NewLine, Why: string;
begin
  if Trim(AInfo.ChangeBaseTo) = '' then Exit;
  if (ADeclLine < 1) or (ADeclLine > Length(ALines)) then Exit;
  if not TExtractInterfaceEngine.PlanBaseClassChange(ALines[ADeclLine - 1],
    AInfo.ChangeBaseTo, NewLine, Why) then
    raise Exception.CreateFmt(
      'The ancestor of %s was not changed to %s: %s. Nothing was written.',
      [AInfo.ClassName, AInfo.ChangeBaseTo, Why]);
  ALines[ADeclLine - 1] := NewLine;
  // TInterfacedObject lives in System, which needs no uses entry;
  // TInterfacedPersistent is declared in System.Classes.
  if SameText(AInfo.ChangeBaseTo, 'TInterfacedPersistent') then
    EnsureUsesContainsInLines(ALines, 'System.Classes');
end;

procedure AddAncestorToClassLines(var ALines: TArray<string>; ADeclLine: Integer;
  const AInterfaceName: string);
var
  Line, NewLine: string;
  ParenOpen, ParenClose, ClassPos: Integer;
begin
  if (ADeclLine < 1) or (ADeclLine > Length(ALines)) then Exit;
  Line := ALines[ADeclLine - 1];
  // The "class" after '=', not the one in a name like TMyClass, which
  // became "TMyClass(TObject, IFoo) = class".
  ClassPos := TExtractInterfaceEngine.TypeKeywordPos(Line, ['class']);
  if ClassPos = 0 then Exit;

  ParenOpen := Pos('(', Copy(Line, ClassPos, MaxInt));
  if ParenOpen > 0 then
  begin
    var Abs_ := ClassPos + ParenOpen - 1;
    ParenClose := Pos(')', Copy(Line, Abs_, MaxInt));
    if ParenClose = 0 then Exit;
    var Body := Copy(Line, Abs_ + 1, ParenClose - 2);
    // Already listed? ENTRY BY ENTRY (audit #39, M38e): a substring test
    // meant "class(TInterfacedObject, IFooBar)" never got IFoo, because
    // IFooBar contains it.
    for var Entry in Body.Split([',']) do
      if SameText(Trim(Entry), AInterfaceName) then Exit;
    var Insert := Body + ', ' + AInterfaceName;
    NewLine := Copy(Line, 1, Abs_) + Insert + Copy(Line, Abs_ + ParenClose - 1, MaxInt);
  end
  else
  begin
    // No ancestor list yet: "TFoo = class" -> "TFoo = class(TObject, IFoo)"
    var Tail := Trim(Copy(Line, ClassPos + 5, MaxInt));
    // A CLASS MODIFIER has to stay BEFORE the ancestor list (audit #39,
    // M38e): "TFoo = class abstract" became "class(TObject, IFoo) abstract",
    // which does not compile. The modifier keeps its place and the list
    // goes after it.
    var Modifier := '';
    var TailU := UpperCase(Tail);
    for var Mod_ in ['ABSTRACT', 'SEALED'] do
      if (TailU = Mod_) or TailU.StartsWith(Mod_ + ' ')
        or TailU.StartsWith(Mod_ + ';') then
      begin
        Modifier := ' ' + Copy(Tail, 1, Length(Mod_));
        Tail := Trim(Copy(Tail, Length(Mod_) + 1, MaxInt));
        Break;
      end;
    if (Tail = '') or (Tail[1] = ';') then
      NewLine := Copy(Line, 1, ClassPos + 4) + Modifier +
        '(TObject, ' + AInterfaceName + ')' + Tail
    else
      NewLine := Copy(Line, 1, ClassPos + 4) + Modifier +
        '(TObject, ' + AInterfaceName + ')' + ' ' + Tail;
  end;

  ALines[ADeclLine - 1] := NewLine;
end;

procedure EnsureUsesContainsInLines(var ALines: TArray<string>;
  const AUnitName: string);
var
  I, Idx: Integer;
  L, U: string;
  InInterface: Boolean;
begin
  InInterface := False;
  Idx := -1;
  for I := 0 to High(ALines) do
  begin
    U := UpperCase(Trim(ALines[I]));
    if U = 'INTERFACE' then InInterface := True
    else if U = 'IMPLEMENTATION' then InInterface := False;
    if InInterface and StartsText('USES', U) then begin Idx := I; Break; end;
  end;

  if Idx < 0 then
  begin
    // Source unit has no interface-section uses clause. Inject one
    // right after the "interface" keyword line.
    for I := 0 to High(ALines) do
    begin
      U := UpperCase(Trim(ALines[I]));
      if U = 'INTERFACE' then
      begin
        // Insert a uses clause after this line.
        var NewLines: TArray<string>;
        SetLength(NewLines, Length(ALines) + 3);
        var J: Integer;
        for J := 0 to I do NewLines[J] := ALines[J];
        NewLines[I + 1] := '';
        NewLines[I + 2] := 'uses';
        NewLines[I + 3] := '  ' + AUnitName + ';';
        for J := I + 1 to High(ALines) do NewLines[J + 3] := ALines[J];
        ALines := NewLines;
        Exit;
      end;
    end;
    Exit;
  end;

  // Walk forward until ';' that ends uses, search for the unit name
  // and remember the line that carries the closing semicolon.
  var Acc := '';
  var EndIdx := Idx;
  for I := Idx to High(ALines) do
  begin
    Acc := Acc + ' ' + ALines[I];
    if Pos(';', ALines[I]) > 0 then begin EndIdx := I; Break; end;
  end;
  if Pos(UpperCase(AUnitName), UpperCase(Acc)) > 0 then Exit; // already present

  // Append at the END of the uses clause (Delphi convention). Find
  // the ';' on EndIdx and turn ", <newunit>;" in front of it.
  L := ALines[EndIdx];
  var SemPos := Pos(';', L);
  if SemPos = 0 then Exit;
  // Drop trailing spaces immediately before ';' so the insert is clean.
  var Before := Copy(L, 1, SemPos - 1);
  while (Before <> '') and (Before[Length(Before)] = ' ') do
    Before := Copy(Before, 1, Length(Before) - 1);
  // If the uses list spans a single line ("uses A, B;") put the new
  // unit on that same line. If it spans multiple lines (each unit on
  // its own line), put the new unit on its own new line with the same
  // indent that the previous unit on EndIdx used.
  if EndIdx = Idx then
    L := Before + ', ' + AUnitName + Copy(L, SemPos, MaxInt)
  else
  begin
    // Multi-line: turn EndIdx into "... <prev>," and add a new line
    // "  <newunit>;" with the same leading indentation as EndIdx.
    var Indent := '';
    var K: Integer := 1;
    while (K <= Length(L)) and (L[K] = ' ') do begin Indent := Indent + ' '; Inc(K); end;
    if Indent = '' then Indent := '  ';
    ALines[EndIdx] := Before + ',';
    // Splice a new line right after EndIdx.
    var NewLines: TArray<string>;
    SetLength(NewLines, Length(ALines) + 1);
    for K := 0 to EndIdx do NewLines[K] := ALines[K];
    NewLines[EndIdx + 1] := Indent + AUnitName + Copy(L, SemPos, MaxInt);
    for K := EndIdx + 1 to High(ALines) do NewLines[K + 1] := ALines[K];
    ALines := NewLines;
    Exit;
  end;
  ALines[EndIdx] := L;
end;


function FindLastPrivateSectionInClass(const ALines: TArray<string>;
  AClassDeclLine, AClassEndLine: Integer; out AInsertBeforeLine: Integer): Boolean;
// Looks for an existing 'private' (or 'strict private') section inside
// the class body. Returns the LAST such section (closest to 'end;') so
// new synth declarations get appended to the user's intended private
// area instead of growing a duplicate one at the bottom.
//
// On success, AInsertBeforeLine is the 1-based line index of the FIRST
// line that follows the private section's last member - i.e. the next
// visibility keyword ('protected'/'public'/'published'/'private') or
// the class's terminating 'end;'. The caller inserts new lines just
// before this index.
var
  I: Integer;
  T, U: string;
  LastPrivateLine: Integer;
begin
  Result := False;
  AInsertBeforeLine := -1;
  LastPrivateLine := -1;
  // 1-based class body: between (AClassDeclLine + 1) and (AClassEndLine - 1).
  for I := AClassDeclLine to AClassEndLine - 2 do
  begin
    if (I < 0) or (I >= Length(ALines)) then Continue;
    U := UpperCase(Trim(ALines[I]));
    // Strip trailing ';' if any (rare on visibility keywords, but safe).
    if (U <> '') and (U[Length(U)] = ';') then
      U := Trim(Copy(U, 1, Length(U) - 1));
    if (U = 'PRIVATE') or (U = 'STRICT PRIVATE') then
      LastPrivateLine := I;
  end;
  if LastPrivateLine < 0 then Exit;

  // Walk forward from the private keyword to find where the section
  // ends: either the next visibility keyword or the class end.
  for I := LastPrivateLine + 1 to AClassEndLine - 1 do
  begin
    if I >= Length(ALines) then Break;
    T := UpperCase(Trim(ALines[I]));
    if (T <> '') and (T[Length(T)] = ';') then
      T := Trim(Copy(T, 1, Length(T) - 1));
    if (T = 'PRIVATE') or (T = 'STRICT PRIVATE') or
       (T = 'PROTECTED') or (T = 'STRICT PROTECTED') or
       (T = 'PUBLIC') or (T = 'PUBLISHED') then
    begin
      AInsertBeforeLine := I + 1;
      Exit(True);
    end;
  end;
  // No following visibility keyword: insert right before the class end.
  AInsertBeforeLine := AClassEndLine;
  Result := True;
end;

procedure SynthesiseAllPropertiesOnLines(var ALines: TArray<string>;
  AClassDeclLine, AClassEndLine: Integer;
  const AMembers: TArray<TClassMember>);
// Splices all synthetic Get/Set declarations for AMembers into the
// class body. Prefers appending to an existing 'private' section so we
// do not introduce a duplicate one. Falls back to a fresh 'private'
// section just before the class 'end;' if no private section exists.
//
// We do NOT add a class property X - Pascal binds the interface's
// "property X read GetX write SetX" directly to those accessor methods,
// and a same-name class property would collide with an existing
// like-named field (e.g. a VCL component "Button1: TButton").
var
  Buf: TStringList;
  M: TClassMember;
  I, InsertBefore: Integer;
  Indent, Pn, T, Get, Setter: string;
  HasPrivate: Boolean;
  EmitLines: TList<string>;
begin
  if Length(AMembers) = 0 then Exit;
  if (AClassEndLine < 2) or (AClassEndLine > Length(ALines)) then Exit;

  Indent := '  ';

  // Build the lines we want to emit (just the method declarations -
  // the 'private' keyword is conditional on whether we're appending
  // to an existing section or opening a new one).
  EmitLines := TList<string>.Create;
  try
    for M in AMembers do
    begin
      Pn := M.ExposedName;
      T := M.TypeName;
      // The same rule the interface text uses, or the class would declare
      // an accessor the interface does not name (issue #44).
      Get := AccessorName('Get', Pn);
      Setter := AccessorName('Set', Pn);
      EmitLines.Add(Indent + Indent + 'function ' + Get + ': ' + T + ';');
      if not (M.IsReadOnly and (M.Kind <> mkField)) then
        EmitLines.Add(Indent + Indent + 'procedure ' + Setter + '(const AValue: ' + T + ');');
    end;

    HasPrivate := FindLastPrivateSectionInClass(ALines,
      AClassDeclLine, AClassEndLine, InsertBefore);

    Buf := TStringList.Create;
    try
      if HasPrivate then
      begin
        for I := 0 to InsertBefore - 2 do Buf.Add(ALines[I]);
        for var SL in EmitLines do Buf.Add(SL);
        for I := InsertBefore - 1 to High(ALines) do Buf.Add(ALines[I]);
      end
      else
      begin
        // No existing private section - open a fresh one before 'end;'.
        for I := 0 to AClassEndLine - 2 do Buf.Add(ALines[I]);
        Buf.Add(Indent + 'private');
        for var SL in EmitLines do Buf.Add(SL);
        for I := AClassEndLine - 1 to High(ALines) do Buf.Add(ALines[I]);
      end;
      ALines := StringListToArray(Buf);
    finally
      Buf.Free;
    end;
  finally
    EmitLines.Free;
  end;
end;

function SynthesiseImplementations(const AClassName: string;
  const M: TClassMember; const AFieldName: string): string;
var
  Pn, T, Get, Setter, Backing: string;
  SB: TStringBuilder;
begin
  Pn := M.ExposedName;
  T := M.TypeName;
  Get := AccessorName('Get', Pn);
  Setter := AccessorName('Set', Pn);
  Backing := AFieldName;
  SB := TStringBuilder.Create;
  try
    SB.AppendLine;
    SB.Append('function ').Append(AClassName).Append('.').Append(Get)
      .Append(': ').Append(T).Append(';').AppendLine;
    SB.Append('begin').AppendLine;
    SB.Append('  Result := ').Append(Backing).Append(';').AppendLine;
    SB.Append('end;').AppendLine;
    if not M.IsReadOnly then
    begin
      SB.AppendLine;
      SB.Append('procedure ').Append(AClassName).Append('.').Append(Setter)
        .Append('(const AValue: ').Append(T).Append(');').AppendLine;
      SB.Append('begin').AppendLine;
      SB.Append('  ').Append(Backing).Append(' := AValue;').AppendLine;
      SB.Append('end;').AppendLine;
    end;
    Result := SB.ToString;
  finally
    SB.Free;
  end;
end;

procedure AppendImplementationsInLines(var ALines: TArray<string>;
  const AClassName: string; const AMembers: TArray<TClassMember>);
var
  I, ImplLine: Integer;
  Buf: TStringList;
  S: string;
  M: TClassMember;
  Add: string;
begin
  ImplLine := -1;
  for I := High(ALines) downto 0 do
  begin
    S := UpperCase(Trim(ALines[I]));
    if (S = 'END.') then begin ImplLine := I + 1; Break; end;
  end;
  if ImplLine < 1 then Exit;

  Buf := TStringList.Create;
  try
    for I := 0 to ImplLine - 2 do Buf.Add(ALines[I]);
    for M in AMembers do
    begin
      if not M.Selected then Continue;
      Add := '';
      if M.Kind = mkField then
        Add := SynthesiseImplementations(AClassName, M, M.Name)
      else if (M.Kind = mkProperty) and M.NeedsSynthAccessors then
        Add := SynthesiseImplementations(AClassName, M, 'F' + M.ExposedName);
      if Add <> '' then
        for var L in Add.Split([sLineBreak]) do
          Buf.Add(L);
    end;
    for I := ImplLine - 1 to High(ALines) do Buf.Add(ALines[I]);
    ALines := StringListToArray(Buf);
  finally
    Buf.Free;
  end;
end;

/// <summary>Carries out the "add IInterface support" half of the offer,
///  after the extraction has been written. It parses the class out of the
///  FILE, so it runs last and finds the class again BY NAME - the
///  extraction moved its line. A failure raises: the interface is on disk
///  by then, and saying nothing would leave a class that does not
///  compile.</summary>
procedure AddIInterfaceSupportIfAsked(const AInfo: TExtractInterfaceInfo);
var
  Lines: TArray<string>;
  DeclLine, EndLine: Integer;
  Report, Error: string;
begin
  if not AInfo.AddIInterface then Exit;
  Lines := ReadSourceLines(AInfo.SourceFile);
  if not TExtractInterfaceEngine.RelocateClass(Lines, AInfo.ClassName,
    AInfo.ClassDeclLine, DeclLine, EndLine) then
    raise Exception.CreateFmt('The interface was written, but %s could not ' +
      'be found again - IInterface support was NOT added. Use "Add ' +
      'IInterface support to class" on it.', [AInfo.ClassName]);
  if not DelegateIInterfaceHeadless(AInfo.SourceFile, DeclLine, False,
    Report, Error) then
    raise Exception.CreateFmt('The interface was written, but IInterface ' +
      'support could not be added: %s', [Error]);
end;

procedure ApplyExtractNew(const AInfo: TExtractInterfaceInfo;
  out AStats: TResolveUsesStats; AStatusCallback: TProc<string>);
var
  UnitText, UnitName: string;
  M: TClassMember;
  NeedSynth: TArray<TClassMember>;
  Lines: TArray<string>;
begin
  AStats := Default(TResolveUsesStats);

  // 1. Create the new interface unit on disk, register it with the
  //    active project and open it in the IDE so the user can see it.
  //    Seed the new unit's uses clause with the source unit's
  //    interface-uses so type references (TButton, TListView, ...)
  //    resolve out of the box.
  begin
    var InfoWithUses: TExtractInterfaceInfo := AInfo;
    // LSP-first: resolve only the units that the chosen interface
    // members actually need (via textDocument/definition on every
    // referenced type identifier). Falls back to the source unit's
    // full interface-uses when LSP delivers nothing.
    InfoWithUses.NewUnitUses := ResolveUsesViaLsp(AInfo.SourceFile, AInfo.Members,
      AStatusCallback, AStats);
    // What LSP could not resolve is looked up by IDENTIFIER instead -
    // NOT by copying the source's whole uses clause, which is the
    // coupling the extraction exists to remove (user, 2026-10-17).
    if (not AStats.LspAvailable) or
       (AStats.TypesResolved < AStats.TypesAttempted) then
    begin
      var Idents: TArray<string>;
      InfoWithUses.NewUnitUses := UnionUnitNames(
        InfoWithUses.NewUnitUses,
        UnitsTheInterfaceNeeds(InfoWithUses, InfoWithUses.NewUnitUses,
          Idents));
    end;
    // An EXISTING target unit is EXTENDED, not replaced (user,
    // 2026-10-17). Overwriting it is what the version before offered,
    // and a unit that already holds interfaces is exactly where the next
    // one belongs.
    if TFile.Exists(AInfo.TargetFile) then
    begin
      var Existing := ReadSourceLines(AInfo.TargetFile);
      var Why: string;
      var NewLines: TArray<string>;
      if not PlanInterfaceIntoUnit(Existing,
        InfoWithUses.InterfaceName,
        TExtractInterfaceEngine.BuildInterfaceText(InfoWithUses),
        NewLines, Why) then
        raise Exception.CreateFmt('Nothing was written: %s.', [Why]);
      // Its OWN uses clause gets what the new interface needs - the same
      // list the new unit would have carried.
      var Content := string.Join(sLineBreak, NewLines);
      for var U in InfoWithUses.NewUnitUses do
      begin
        var WithUse: string;
        if PlanAddUnitToUsesText(Content, U, usInterface, WithUse) then
          Content := WithUse
        else
          AStats.UnresolvedNote := AStats.UnresolvedNote +
            IfThen(AStats.UnresolvedNote = '', '', ', ') + U;
      end;
      WriteTextEnc(AInfo.TargetFile, Content);
      AStats.ExtendedExisting := True;
      UnitText := '';
    end
    else
      UnitText := TExtractInterfaceEngine.BuildNewUnitText(InfoWithUses);
  end;
  // The new unit is written, but it is NOT handed to the project yet
  // (audit #39, L7h): the source edit below can fail - a read-only file,
  // a refused editor write - and the project then held an interface unit
  // for an extraction that never happened. Both steps happen at the end.
  if UnitText <> '' then WriteTextEnc(AInfo.TargetFile, UnitText);

  UnitName := ChangeFileExt(ExtractFileName(AInfo.TargetFile), '');

  // 2. Update the source unit through ONE buffer. Reading from the
  //    editor buffer (if open) and pushing back via IOTAEditWriter
  //    means the change is undoable and shows up in the IDE without
  //    a manual reload. All transformations operate on the in-memory
  //    line array so there is no line-number drift between steps.
  Lines := ReadSourceLines(AInfo.SourceFile);

  NeedSynth := nil;
  for M in AInfo.Members do
    if M.Selected and
       ((M.Kind = mkField) or
        ((M.Kind = mkProperty) and M.NeedsSynthAccessors)) then
      NeedSynth := NeedSynth + [M];

  // Order matters: synth-decls go BEFORE the class-end line. Since the
  // class-decl line sits above the synth area, it stays valid. The
  // ancestor edit modifies that line in place. AppendImplementations
  // finds the trailing 'end.' on its own, so it tolerates the shift
  // caused by the synth splice.
  if Length(NeedSynth) > 0 then
  begin
    SynthesiseAllPropertiesOnLines(Lines, AInfo.ClassDeclLine, AInfo.ClassEndLine, NeedSynth);
    AppendImplementationsInLines(Lines, AInfo.ClassName, NeedSynth);
  end;
  ChangeBaseClassInLines(Lines, AInfo.ClassDeclLine, AInfo);
  AddAncestorToClassLines(Lines, AInfo.ClassDeclLine, AInfo.InterfaceName);
  EnsureUsesContainsInLines(Lines, UnitName);

  // The source write is the step that can fail; everything the new unit
  // needs from the IDE happens only after it (audit #39, L7h). An
  // exception leaves the written .pas on disk - the caller reports it, and
  // a file nobody added to the project is harmless - but the project is
  // not changed behind a failure.
  WriteSourceLines(AInfo.SourceFile, Lines);
  AddIInterfaceSupportIfAsked(AInfo);
  AddFileToActiveProject(AInfo.TargetFile);
  OpenModuleInIDE(AInfo.TargetFile);
end;

/// <summary>0-based index of the "end;" of the interface AName in ALines,
///  found again by name (the declaration nearest to ANearLine). Raises
///  when it is not there, so nothing is spliced into the wrong type.</summary>
function FindInterfaceEndIdx(const ALines: TArray<string>; const AName: string;
  ANearLine: Integer; const AFile: string): Integer;
var
  Loc: TInterfaceDeclLocation;
begin
  if not TProjectInterfaceScanner.FindDecl(ALines, AName, ANearLine, Loc) then
    raise Exception.CreateFmt('The declaration of %s was not found in %s - ' +
      'nothing was written to it.', [AName, ExtractFileName(AFile)]);
  Result := Loc.EndLine - 1;
end;

/// <summary>Finds the class of AInfo again in ALines: an interface in the
///  same unit that was extended above it has moved it down. Raises when
///  it is not there, so the class edits do not land on another line.</summary>
procedure RelocateSourceClass(const ALines: TArray<string>;
  const AInfo: TExtractInterfaceInfo; out ADeclLine, AEndLine: Integer);
begin
  if not TExtractInterfaceEngine.RelocateClass(ALines, AInfo.ClassName,
    AInfo.ClassDeclLine, ADeclLine, AEndLine) then
    raise Exception.CreateFmt('The declaration of %s was not found again - ' +
      'the class was not changed.', [AInfo.ClassName]);
end;

procedure ApplyAddToExisting(const AInfo: TExtractInterfaceInfo;
  out AStats: TResolveUsesStats; AStatusCallback: TProc<string>);

  /// <summary>Builds a per-target FilteredInfo from AInfo, where only
  ///  the members selected for THIS target are marked Selected, plus
  ///  applies clash filtering against the target's existing interface
  ///  declarations.</summary>
  function BuildFilteredInfoForTarget(const ATarget: TInterfaceTarget): TExtractInterfaceInfo;
  var
    K: Integer;
    Existing: TArray<string>;
  begin
    Result := AInfo;
    Result.InterfaceName := ATarget.InterfaceName;
    Result.ExistingFile := ATarget.FileName;
    Result.ExistingDeclLine := ATarget.DeclLine;
    Result.ExistingEndLine := ATarget.EndLine;
    // Take selections from the target only - ignore the .Selected
    // flags carried by AInfo.Members (which reflect the last UI view).
    for K := 0 to High(Result.Members) do
      Result.Members[K].Selected :=
        (K <= High(ATarget.MemberSelected)) and ATarget.MemberSelected[K];
    Existing := TExtractInterfaceEngine.ParseExistingInterfaceNames(
      ATarget.FileName, ATarget.DeclLine, ATarget.EndLine);
    for K := 0 to High(Result.Members) do
      if Result.Members[K].Selected and
         TExtractInterfaceEngine.ClashesWithExisting(Result.Members[K], Existing) then
        Result.Members[K].Selected := False;
  end;

  /// <summary>Splices the body of AFilteredInfo's interface text into
  ///  the target file just before its terminating 'end;', AND extends
  ///  the target file's uses clause with the type units AFilteredInfo
  ///  needs. Stats are accumulated into AStats across all targets.</summary>
  procedure SpliceIntoOneTarget(const AFilteredInfo: TExtractInterfaceInfo);
  var
    ExistingLines: TArray<string>;
    EndLineIdx, I, LinesBefore: Integer;
    Splice: TArray<string>;
    PartialStats: TResolveUsesStats;
    Buf: TStringList;
  begin
    // Every selected member is already declared: nothing to write. A
    // whole "IFoo = interface ... end;" was spliced in here before.
    Splice := TExtractInterfaceEngine.InterfaceSpliceLines(AFilteredInfo);
    if Length(Splice) = 0 then Exit;

    ExistingLines := ReadSourceLines(AFilteredInfo.ExistingFile);
    LinesBefore := Length(ExistingLines);

    // Type resolution for THIS target's selected members.
    var NeededUses: TArray<string> :=
      ResolveUsesViaLsp(AFilteredInfo.SourceFile, AFilteredInfo.Members,
        AStatusCallback, PartialStats);
    for var TN in PartialStats.TypesFromSourceUnit do
    begin
      var KnownType := False;
      for var Have in AStats.TypesFromSourceUnit do
        if SameText(Have, TN) then KnownType := True;
      if not KnownType then
        AStats.TypesFromSourceUnit := AStats.TypesFromSourceUnit + [TN];
    end;
    AStats.TypesAttempted := AStats.TypesAttempted + PartialStats.TypesAttempted;
    AStats.TypesResolved := AStats.TypesResolved + PartialStats.TypesResolved;
    if PartialStats.LspAvailable then AStats.LspAvailable := True;
    if (AStats.LspError = '') and (PartialStats.LspError <> '') then
      AStats.LspError := PartialStats.LspError;
    if (not PartialStats.LspAvailable) or
       (PartialStats.TypesResolved < PartialStats.TypesAttempted) then
      NeededUses := UnionUnitNames(NeededUses,
        ExtractInterfaceUses(AFilteredInfo.SourceFile));

    var ExistingUnitName := UpperCase(
      ChangeFileExt(ExtractFileName(AFilteredInfo.ExistingFile), ''));
    for var UN in NeededUses do
      if not SameText(UN, ExistingUnitName) then
        EnsureUsesContainsInLines(ExistingLines, UN);

    // The uses edit can add lines above the interface, and an earlier
    // target in the same file has grown it too: find the declaration
    // again by name. Walking on from the old line could end at an
    // earlier type's 'end'.
    EndLineIdx := FindInterfaceEndIdx(ExistingLines, AFilteredInfo.InterfaceName,
      AFilteredInfo.ExistingDeclLine + Length(ExistingLines) - LinesBefore,
      AFilteredInfo.ExistingFile);

    Buf := TStringList.Create;
    try
      for I := 0 to EndLineIdx - 1 do Buf.Add(ExistingLines[I]);
      for var SL in Splice do Buf.Add(SL);
      for I := EndLineIdx to High(ExistingLines) do Buf.Add(ExistingLines[I]);
      WriteSourceLines(AFilteredInfo.ExistingFile, StringListToArray(Buf));
    finally
      Buf.Free;
    end;
  end;

var
  ExistingLines, SrcLines, Splice: TArray<string>;
  EndLineIdx, LinesBefore, ClassDecl, ClassEnd: Integer;
  M: TClassMember;
  NeedSynth: TArray<TClassMember>;
  Buf: TStringList;
  I: Integer;
begin
  AStats := Default(TResolveUsesStats);

  // Multi-target path: iterate every interface the user picked members
  // for. Each gets its own splice + uses edit; the class-side rewrite
  // happens ONCE afterwards on the union of all targets' synth-able
  // members so we don't synthesise duplicate Get/Set methods.
  if Length(AInfo.Targets) > 0 then
  begin
    // Union of class-side selections across all targets, then class-
    // side rewrite below.
    var UnionMembers: TArray<TClassMember> := AInfo.Members;
    for I := 0 to High(UnionMembers) do
      UnionMembers[I].Selected := False;

    for var Target in AInfo.Targets do
    begin
      var FilteredInfo := BuildFilteredInfoForTarget(Target);
      SpliceIntoOneTarget(FilteredInfo);
      for I := 0 to High(FilteredInfo.Members) do
        if FilteredInfo.Members[I].Selected then
          UnionMembers[I].Selected := True;
    end;

    // Class-side: one rewrite covering the union, plus an ancestor
    // entry and uses entry per target interface.
    NeedSynth := nil;
    for M in UnionMembers do
      if M.Selected and
         ((M.Kind = mkField) or
          ((M.Kind = mkProperty) and M.NeedsSynthAccessors)) then
        NeedSynth := NeedSynth + [M];
    SrcLines := ReadSourceLines(AInfo.SourceFile);
    RelocateSourceClass(SrcLines, AInfo, ClassDecl, ClassEnd);
    if Length(NeedSynth) > 0 then
    begin
      SynthesiseAllPropertiesOnLines(SrcLines, ClassDecl, ClassEnd, NeedSynth);
      AppendImplementationsInLines(SrcLines, AInfo.ClassName, NeedSynth);
    end;
    ChangeBaseClassInLines(SrcLines, ClassDecl, AInfo);
    for var Target in AInfo.Targets do
    begin
      AddAncestorToClassLines(SrcLines, ClassDecl, Target.InterfaceName);
      // an interface in the class's own unit needs no uses entry
      if not SameFileName(Target.FileName, AInfo.SourceFile) then
        EnsureUsesContainsInLines(SrcLines,
          ChangeFileExt(ExtractFileName(Target.FileName), ''));
    end;
    WriteSourceLines(AInfo.SourceFile, SrcLines);
    AddIInterfaceSupportIfAsked(AInfo);
    Exit;
  end;

  // Single-target legacy path (Targets empty -> falls through to the
  // original ExistingFile/DeclLine/EndLine fields).
  if (AInfo.ExistingFile = '') or (AInfo.ExistingEndLine < 1) then
  begin
    ShowThemedMessage('No target interface selected.');
    Exit;
  end;

  // Deselect any member whose would-emit names are already declared
  // in the target interface - otherwise we would splice duplicates and
  // the unit would not compile. We work on a local copy of AInfo so
  // the caller's selection state is left intact.
  var FilteredInfo: TExtractInterfaceInfo := AInfo;
  begin
    var Existing := TExtractInterfaceEngine.ParseExistingInterfaceNames(
      AInfo.ExistingFile, AInfo.ExistingDeclLine, AInfo.ExistingEndLine);
    for I := 0 to High(FilteredInfo.Members) do
      if FilteredInfo.Members[I].Selected and
         TExtractInterfaceEngine.ClashesWithExisting(
           FilteredInfo.Members[I], Existing) then
        FilteredInfo.Members[I].Selected := False;
  end;

  // 1. Splice the new declarations into the existing interface unit
  //    AND ensure all type identifiers used by the new members resolve
  //    via the existing unit's interface-uses clause. Both edits run
  //    on one in-memory buffer so they go through the editor in a
  //    single round-trip.
  // Every selected member is already declared: nothing to write to the
  // interface. A whole "IFoo = interface ... end;" was spliced in here.
  Splice := TExtractInterfaceEngine.InterfaceSpliceLines(FilteredInfo);
  if Length(Splice) > 0 then
  begin
    ExistingLines := ReadSourceLines(AInfo.ExistingFile);
    LinesBefore := Length(ExistingLines);

    // 1a. Resolve types via LSP and add any missing units to the
    //     existing interface unit's uses clause. (Without this step the
    //     unit would not compile after the splice when a referenced type
    //     - e.g. TButton - was not previously used by the interface
    //     unit.) If LSP returns nothing we fall back to seeding from the
    //     source unit's interface-uses.
    var NeededUses: TArray<string> :=
      ResolveUsesViaLsp(AInfo.SourceFile, FilteredInfo.Members,
        AStatusCallback, AStats);
    // Same safety net as ApplyExtractNew: top off with source uses when
    // LSP did not resolve every type.
    if (not AStats.LspAvailable) or
       (AStats.TypesResolved < AStats.TypesAttempted) then
      NeededUses := UnionUnitNames(NeededUses,
        ExtractInterfaceUses(AInfo.SourceFile));
    var ExistingUnitName := UpperCase(
      ChangeFileExt(ExtractFileName(AInfo.ExistingFile), ''));
    for var UN in NeededUses do
      // Don't add the existing interface unit to its own uses.
      if not SameText(UN, ExistingUnitName) then
        EnsureUsesContainsInLines(ExistingLines, UN);

    // The uses edit can add lines above the interface: find the
    // declaration again by name. Walking on from the old line could end
    // at an earlier type's 'end'.
    EndLineIdx := FindInterfaceEndIdx(ExistingLines, AInfo.InterfaceName,
      AInfo.ExistingDeclLine + Length(ExistingLines) - LinesBefore, AInfo.ExistingFile);

    Buf := TStringList.Create;
    try
      for I := 0 to EndLineIdx - 1 do Buf.Add(ExistingLines[I]);
      for var SL in Splice do Buf.Add(SL);
      for I := EndLineIdx to High(ExistingLines) do Buf.Add(ExistingLines[I]);
      WriteSourceLines(AInfo.ExistingFile, StringListToArray(Buf));
    finally
      Buf.Free;
    end;
  end;

  // 2. Class-side: ancestor + synth + impls + uses, all via one
  //    in-memory buffer pushed back through the IDE. Use FilteredInfo
  //    so synthesised accessors are NOT emitted for members that
  //    already live in the target interface.
  NeedSynth := nil;
  for M in FilteredInfo.Members do
    if M.Selected and
       ((M.Kind = mkField) or
        ((M.Kind = mkProperty) and M.NeedsSynthAccessors)) then
      NeedSynth := NeedSynth + [M];

  SrcLines := ReadSourceLines(AInfo.SourceFile);
  RelocateSourceClass(SrcLines, AInfo, ClassDecl, ClassEnd);
  if Length(NeedSynth) > 0 then
  begin
    SynthesiseAllPropertiesOnLines(SrcLines, ClassDecl, ClassEnd, NeedSynth);
    AppendImplementationsInLines(SrcLines, AInfo.ClassName, NeedSynth);
  end;
  ChangeBaseClassInLines(SrcLines, ClassDecl, AInfo);
  AddAncestorToClassLines(SrcLines, ClassDecl, AInfo.InterfaceName);
  // an interface in the class's own unit needs no uses entry
  if not SameFileName(AInfo.ExistingFile, AInfo.SourceFile) then
    EnsureUsesContainsInLines(SrcLines,
      ChangeFileExt(ExtractFileName(AInfo.ExistingFile), ''));
  WriteSourceLines(AInfo.SourceFile, SrcLines);
end;


// ---------------------------------------------------------------------------
//  The same extraction without the dialog (MCP, user request 2026-09-29)
// ---------------------------------------------------------------------------
//
// Builds the SAME TExtractInterfaceInfo RunWizard builds (parse the class,
// preselect the public/published methods and properties) and hands it to
// the SAME ApplyExtractNew / ApplyAddToExisting. Only the member choice
// comes from arguments instead of a list box.
function ExtractInterfaceHeadless(const AFile: string; ALine1: Integer;
  AAddToExisting: Boolean; const AInterfaceName, ATargetFile: string;
  const AMembers: TArray<string>; APreview: Boolean;
  out AInfo: TExtractInterfaceInfo; out AInterfaceText, AError: string;
  const AChangeBaseTo: string; AAddIInterface: Boolean;
  AGroupProperties: Boolean): Boolean;
var
  Lines: TArray<string>;
  Info: TExtractInterfaceInfo;
  Stats: TResolveUsesStats;

  function Wanted(const AName: string): Boolean;
  begin
    Result := False;
    for var W in AMembers do
      if SameText(W, AName) then Exit(True);
  end;

begin
  Result := False;
  AError := '';
  AInterfaceText := '';
  AInfo := Default(TExtractInterfaceInfo);
  Editor.SaveAllFiles;
  if not TFile.Exists(AFile) then
  begin
    AError := 'file not found: ' + AFile;
    Exit;
  end;
  Lines := ReadSourceLines(AFile);
  if not TExtractInterfaceEngine.ParseClassAtLine(Lines, AFile, ALine1, Info) then
  begin
    AError := Format('no class declaration found around line %d', [ALine1]);
    Exit;
  end;
  // Issue #46: whether the class can carry an interface at all is part of
  // the answer, not something the caller finds out from the compiler.
  FillIInterfaceVerdict(Lines, Info);
  Info.ChangeBaseTo := AChangeBaseTo;
  Info.AddIInterface := AAddIInterface;
  Info.GroupProperties := AGroupProperties;
  if AAddToExisting then Info.Mode := eimAddToExisting
  else Info.Mode := eimExtractNew;

  // Default selection: all public + published methods and properties -
  // the dialog's default. A given list picks exactly those members.
  var Picked := 0;
  for var I := 0 to High(Info.Members) do
  begin
    var M := Info.Members[I];
    if Length(AMembers) > 0 then
      Info.Members[I].Selected := Wanted(M.Name)
    else
      Info.Members[I].Selected :=
        // An interface holds no constructor, destructor or CLASS member
        // (audit #39, M38b): those were pre-ticked, so the default
        // extraction produced an interface the class cannot implement.
        (M.Visibility in [mvPublic, mvPublished]) and (M.Kind <> mkField)
        and not M.IsClassMember and not IsCtorOrDtor(M);
    if Info.Members[I].Selected then Inc(Picked);
  end;
  if Picked = 0 then
  begin
    if Length(AMembers) > 0 then
      AError := 'none of the given members is declared in ' + Info.ClassName
    else
      AError := Info.ClassName + ' declares no public or published method or ' +
        'property to extract';
    Exit;
  end;

  if AAddToExisting then
  begin
    if AInterfaceName = '' then
    begin
      AError := 'pass "interface_name" - the interface to extend';
      Exit;
    end;
    var Found := False;
    for var Loc in TProjectInterfaceScanner.ScanProject(Editor.GetProjectSourceFiles) do
      if SameText(Loc.InterfaceName, AInterfaceName) then
      begin
        Info.InterfaceName := Loc.InterfaceName;
        Info.ExistingFile := Loc.FileName;
        Info.ExistingDeclLine := Loc.DeclLine;
        Info.ExistingEndLine := Loc.EndLine;
        Found := True;
        Break;
      end;
    if not Found then
    begin
      AError := 'no interface "' + AInterfaceName + '" in the project';
      Exit;
    end;
  end
  else
  begin
    Info.InterfaceName := AInterfaceName;
    if Info.InterfaceName = '' then
      Info.InterfaceName := TExtractInterfaceEngine.SuggestInterfaceName(Info.ClassName);
    Info.Guid := TExtractInterfaceEngine.NewGuidLiteral;
    Info.TargetFile := ATargetFile;
    if Info.TargetFile = '' then
      Info.TargetFile := TExtractInterfaceEngine.SuggestTargetFile(AFile,
        Info.InterfaceName)
    else if ExtractFilePath(Info.TargetFile) = '' then
      Info.TargetFile := ExtractFilePath(AFile) + Info.TargetFile;
    if ExtractFileExt(Info.TargetFile) = '' then
      Info.TargetFile := Info.TargetFile + '.pas';
  end;

  AInterfaceText := TExtractInterfaceEngine.BuildInterfaceText(Info);
  AInfo := Info;
  if APreview then Exit(True);

  if not AAddToExisting and TFile.Exists(Info.TargetFile) then
  begin
    // the dialog asks here; without one, refusing is the only honest answer
    AError := Info.TargetFile + ' already exists - pass "target_file" with ' +
      'another name, or use add_to_existing';
    Exit;
  end;
  try
    if AAddToExisting then ApplyAddToExisting(Info, Stats, nil)
    else ApplyExtractNew(Info, Stats, nil);
    AInfo.SourceUnitTypes := Stats.TypesFromSourceUnit;
    Result := True;
  except
    on E: Exception do AError := E.ClassName + ': ' + E.Message;
  end;
end;

procedure RunWizard(AMode: TInterfaceMode);
var
  Src: string;
  CurLine: Integer;
  Lines: TArray<string>;
  Info, Result_: TExtractInterfaceInfo;
  Existing: TArray<TInterfaceDeclLocation>;
  M: TClassMember;
  ProjFiles: TArray<string>;
begin
  Editor.SaveAllFiles;
  if not GetEditorCursorLine(Src, CurLine) then
  begin
    ShowThemedMessage('No editor file at cursor.');
    Exit;
  end;
  Lines := TDelphiFileEncoding.ReadLines(Src);
  if not TExtractInterfaceEngine.ParseClassAtLine(Lines, Src, CurLine, Info) then
  begin
    ShowThemedMessage('No class declaration found around the cursor.');
    Exit;
  end;
  FillIInterfaceVerdict(Lines, Info);

  Info.Mode := AMode;

  // Default selection: all public + published methods/properties.
  for var I := 0 to High(Info.Members) do
  begin
    M := Info.Members[I];
    Info.Members[I].Selected :=
      (M.Visibility in [mvPublic, mvPublished]) and (M.Kind <> mkField)
      and not M.IsClassMember and not IsCtorOrDtor(M);   // audit #39, M38b
  end;

  Existing := nil;
  if AMode = eimAddToExisting then
  begin
    ProjFiles := Editor.GetProjectSourceFiles;
    var AllProjectInterfaces := TProjectInterfaceScanner.ScanProject(ProjFiles);
    if Length(AllProjectInterfaces) = 0 then
    begin
      ShowThemedMessage('No interface declarations found in the project.');
      Exit;
    end;

    // Filter: prefer interfaces the class already implements (its
    // ancestor list past the base class). Fallback: all project
    // interfaces, in case the class implements none yet.
    var BaseClass: string;
    var Implemented := TExtractInterfaceEngine.ParseClassAncestors(
      Lines[Info.ClassDeclLine - 1], BaseClass);
    if Length(Implemented) > 0 then
    begin
      var Filtered: TArray<TInterfaceDeclLocation>;
      for var Loc in AllProjectInterfaces do
        for var IfName in Implemented do
          if SameText(Loc.InterfaceName, IfName) then
            Filtered := Filtered + [Loc];
      if Length(Filtered) > 0 then
        Existing := Filtered
      else
        Existing := AllProjectInterfaces;
    end
    else
      Existing := AllProjectInterfaces;
  end;

  if not TExtractInterfaceDialog.Choose(Application.MainForm, AMode, Info,
    Existing, Result_) then Exit;

  // Visible status feedback during apply. The Application title gets
  // updated for each LSP step so the user sees "warming up..." /
  // "resolving TButton..." pass by even though there is no modal
  // status dialog.
  var OriginalTitle: string := Application.Title;
  var StatusCb: TProc<string> :=
    procedure(S: string)
    begin
      Application.Title := 'Refactoring Light: ' + S;
      Application.ProcessMessages;
    end;

  var Stats: TResolveUsesStats;
  try
    Screen.Cursor := crHourGlass;
    try
      if AMode = eimExtractNew then
        ApplyExtractNew(Result_, Stats, StatusCb)
      else
        ApplyAddToExisting(Result_, Stats, StatusCb);
    finally
      Screen.Cursor := crDefault;
      Application.Title := OriginalTitle;
    end;

    // Build a diagnostic message so the user can verify what LSP did.
    var Diag: string := sLineBreak + sLineBreak + 'LSP type resolution:' + sLineBreak;
    if not Stats.LspAvailable then
      Diag := Diag + '  - LSP client could not be acquired (' +
        IfThen(Stats.LspError = '', LspConfigMissingHint, Stats.LspError) + ').' + sLineBreak +
        '  - The units were derived from the interface''s own ' +
        'identifiers instead.'
    else
      Diag := Diag + Format(
        '  - %d distinct type(s) collected from selected members.' + sLineBreak +
        '  - %d resolved via textDocument/definition.' + sLineBreak +
        '  - %d not found in the project / DCU search path.',
        [Stats.TypesAttempted, Stats.TypesResolved,
         Stats.TypesAttempted - Stats.TypesResolved]);

    if Stats.UnresolvedNote <> '' then
      Diag := Diag + sLineBreak + sLineBreak + 'Not added to the target''s ' +
        'uses clause (add them by hand): ' + Stats.UnresolvedNote + '.';
    if Length(Stats.TypesFromSourceUnit) > 0 then
      Diag := Diag + sLineBreak + sLineBreak + Format('WARNING: the interface ' +
        'uses %s, declared in %s itself. A uses entry back to that unit would ' +
        'be a circular reference, so it was NOT added - move those ' +
        'declaration(s) into the interface unit (or a third one) to make it ' +
        'compile.', [string.Join(', ', Stats.TypesFromSourceUnit),
                     ExtractFileName(Src)]);
    ShowThemedMessage('Interface ' +
      IfThen(AMode = eimExtractNew,
        IfThen(Stats.ExtendedExisting, 'added to the existing unit ',
          'extracted to ') + Result_.TargetFile,
                                     'extended in ' + Result_.ExistingFile)
      + '.' + Diag);
  except
    on E: Exception do
    begin
      Application.Title := OriginalTitle;
      Screen.Cursor := crDefault;
      ShowThemedMessage('Failed: ' + E.ClassName + ': ' + E.Message);
    end;
  end;
end;

procedure ExtractInterfaceFromClass;
begin
  RunWizard(eimExtractNew);
end;

procedure AddToExistingInterface;
begin
  RunWizard(eimAddToExisting);
end;

{ ---------- IInterface support flow ----------

  Adds IInterface compatibility directly to the class at the cursor:
  declares IInterface in the ancestor list, adds FRefCount, overrides
  NewInstance / AfterConstruction (to mirror TInterfacedObject's
  initial-refcount-1 trick so an interface cast during the constructor
  cannot cause premature self-Destroy), and implements QueryInterface /
  _AddRef / _Release. Once applied, the class can be held purely as an
  IInterface and the instance frees itself when the last reference is
  released.

  Two emission modes depending on the base class:
    * TObject / TPersistent / unknown:  fresh implementations (no
      `override` on the IInterface methods).
    * TComponent or descendant:         `override` (TComponent declares
      _AddRef / _Release / QueryInterface as virtual stdcall).
}

function InjectStmtBeforeMethodBodyEnd(var ALines: TArray<string>;
  const AClassName, AMethodName, AStmtToInject: string): Boolean;
// Locates the implementation of AClassName.AMethodName and splices
// AStmtToInject into its body just before the matching 'end;'. Tracks
// nested begin/try/case/record blocks. Returns False when the impl
// cannot be located, so the caller can warn the user instead of
// silently dropping the cleanup.
var
  I, J, K, BeginLine, EndLine, Depth: Integer;
  Trimmed, Upper, Indent, HeaderUpper: string;
  Buf: TStringList;
begin
  Result := False;
  HeaderUpper := UpperCase(AClassName) + '.' + UpperCase(AMethodName);

  for I := 0 to High(ALines) do
  begin
    Trimmed := Trim(StripLineComment(ALines[I]));
    Upper := UpperCase(Trimmed);
    if not (StartsText('PROCEDURE ', Upper) or
            StartsText('FUNCTION ', Upper) or
            StartsText('CLASS PROCEDURE ', Upper) or
            StartsText('CLASS FUNCTION ', Upper)) then Continue;
    // EXACTLY this method (audit #39, M38d): a substring match put the
    // statement into TFoo.AfterConstructionHelper when that was
    // implemented above TFoo.AfterConstruction. What may follow the name
    // is '(', ';' or ':' - nothing else.
    begin
      var HPos := Pos(HeaderUpper, Upper);
      if HPos = 0 then Continue;
      var After := Trim(Copy(Upper, HPos + Length(HeaderUpper), MaxInt));
      if not ((After = '') or After.StartsWith('(') or After.StartsWith(';')
              or After.StartsWith(':')) then Continue;
    end;

    // Find 'begin' that opens this routine.
    BeginLine := -1;
    for J := I + 1 to High(ALines) do
    begin
      Upper := UpperCase(Trim(StripLineComment(ALines[J])));
      if (Upper = 'BEGIN') or StartsText('BEGIN ', Upper) then
      begin
        BeginLine := J; Break;
      end;
    end;
    if BeginLine < 0 then Exit;

    // Track depth to the matching closing 'end;' - TOKEN BY TOKEN
    // (audit #39, M38d). The old line-based test only counted a block
    // word that STARTED the line, so "if FFlag then begin" did not raise
    // the depth while its "end;" lowered it: the statement landed inside
    // the if, i.e. it ran only when the condition was true.
    Depth := 1;
    EndLine := -1;
    for J := BeginLine + 1 to High(ALines) do
    begin
      Trimmed := StripLineComment(ALines[J]);
      Upper := UpperCase(Trimmed);
      var P := 1;
      while P <= Length(Upper) do
      begin
        if IsIdentStart(Upper[P]) then
        begin
          var Q := P;
          while (Q <= Length(Upper)) and IsIdentChar(Upper[Q]) do Inc(Q);
          var W := Copy(Upper, P, Q - P);
          P := Q;
          if (W = 'BEGIN') or (W = 'TRY') or (W = 'CASE') or (W = 'ASM') then
            Inc(Depth)
          else if W = 'END' then
          begin
            Dec(Depth);
            if Depth = 0 then
            begin
              EndLine := J;
              Break;
            end;
          end;
        end
        else
          Inc(P);
      end;
      if EndLine >= 0 then Break;
    end;
    if EndLine < 0 then Exit;

    // Pick indent from the closing 'end;' line.
    Indent := '';
    for K := 1 to Length(ALines[EndLine]) do
      if ALines[EndLine][K] = ' ' then Indent := Indent + ' '
      else Break;
    if Indent = '' then Indent := '  ';
    // Method bodies are typically '  ' indented; the body content is
    // one level deeper.
    Indent := Indent + '  ';

    Buf := TStringList.Create;
    try
      for K := 0 to EndLine - 1 do Buf.Add(ALines[K]);
      Buf.Add(Indent + AStmtToInject);
      for K := EndLine to High(ALines) do Buf.Add(ALines[K]);
      ALines := StringListToArray(Buf);
    finally
      Buf.Free;
    end;
    Result := True;
    Exit;
  end;
end;

procedure DelegateInterfaceImplementation;
var
  Src, Report, Error: string;
  CurLine: Integer;
begin
  Editor.SaveAllFiles;
  if not GetEditorCursorLine(Src, CurLine) then
  begin
    ShowThemedMessage('No editor file at cursor.'); Exit;
  end;
  if not DelegateIInterfaceHeadless(Src, CurLine, False, Report, Error) then
    ShowThemedMessage(Error)
  else
    ShowThemedMessage(Report);
end;

// The work itself - shared with the MCP tool (user request 2026-09-29), so
// the agent adds the SAME code the menu entry does.
function DelegateIInterfaceHeadless(const AFile: string; ALine1: Integer;
  APreview: Boolean; out AReport, AError: string): Boolean;
var
  Src, BaseClass: string;
  CurLine, InsertBefore, ClassEndAfter, I: Integer;
  Lines: TArray<string>;
  Info: TExtractInterfaceInfo;
  DeclBlock, ImplBlock: string;
  HasNewInst, HasAfterCtor: Boolean;
  BaseDesc, ExtraNote: string;
  InjectNewInstOK, InjectAfterCtorOK: Boolean;
begin
  Result := False;
  AReport := '';
  AError := '';
  Src := AFile;
  CurLine := ALine1;
  if not FileExists(Src) then
  begin
    AError := 'file not found: ' + Src;
    Exit;
  end;
  Lines := ReadSourceLines(Src);
  if not TExtractInterfaceEngine.ParseClassAtLine(Lines, Src, CurLine, Info) then
  begin
    AError := Format('no class declaration found around line %d', [CurLine]);
    Exit;
  end;

  // Who provides IInterface is ONE rule (issue #46), the same one the
  // extraction warns with - so the two can never disagree about it. It
  // also resolves a base class by its CHAIN instead of by a hand-kept
  // list of three RTL names, which is what made a vendor class derived
  // from TComponent look like a candidate here.
  FillIInterfaceVerdict(Lines, Info);
  BaseClass := Info.IInterface.BaseClass;
  if Info.IInterface.Ok then
  begin
    AError := Format('%s - nothing to do', [Info.IInterface.Reason]);
    Exit;
  end;
  // PART of IInterface by hand: generating all three would redeclare what
  // is already there (E2007). Note the difference to the ancestor LIST
  // naming IInterface while nothing implements it - that one is exactly
  // the case this feature is for, so it is no longer refused.
  if Length(Info.IInterface.Missing) < 3 then
  begin
    AError := Format('%s. %s', [Info.IInterface.Reason, Info.IInterface.Offer]);
    Exit;
  end;

  // Detect whether the class already declares NewInstance and/or
  // AfterConstruction. We must NOT re-declare them (would trip E2007),
  // and we must NOT re-emit fresh implementations - instead the
  // existing bodies get the relevant refcount statement spliced in.
  HasNewInst := TExtractInterfaceEngine.ClassHasMethodDecl(
    Lines, Info.ClassDeclLine, Info.ClassEndLine, 'NewInstance');
  HasAfterCtor := TExtractInterfaceEngine.ClassHasMethodDecl(
    Lines, Info.ClassDeclLine, Info.ClassEndLine, 'AfterConstruction');

  // The block brings its own `private` section and no `override` -
  // BuildIInterfaceDeclBlock says why, and a test pins both.
  DeclBlock := TExtractInterfaceEngine.BuildIInterfaceDeclBlock(
    HasNewInst, HasAfterCtor);

  Lines := ReadSourceLines(Src);

  if FindLastPrivateSectionInClass(Lines, Info.ClassDeclLine,
    Info.ClassEndLine, InsertBefore) then
  begin
    var Buf: TStringList := TStringList.Create;
    try
      for I := 0 to InsertBefore - 2 do Buf.Add(Lines[I]);
      for var BL in DeclBlock.Split([sLineBreak]) do Buf.Add(BL);
      for I := InsertBefore - 1 to High(Lines) do Buf.Add(Lines[I]);
      Lines := StringListToArray(Buf);
    finally
      Buf.Free;
    end;
  end
  else
  begin
    var Buf: TStringList := TStringList.Create;
    try
      for I := 0 to Info.ClassEndLine - 2 do Buf.Add(Lines[I]);
      for var BL in DeclBlock.Split([sLineBreak]) do Buf.Add(BL);
      for I := Info.ClassEndLine - 1 to High(Lines) do Buf.Add(Lines[I]);
      Lines := StringListToArray(Buf);
    finally
      Buf.Free;
    end;
  end;

  // Ancestor list: explicit IInterface. For TObject-like base this is
  // required (TObject does not implement IInterface). For TComponent-
  // like base it is redundant but harmless and makes intent explicit.
  AddAncestorToClassLines(Lines, Info.ClassDeclLine, 'IInterface');

  // 1. Splice into existing NewInstance / AfterConstruction bodies
  //    (if the user has them). Do this BEFORE appending our fresh
  //    impls so the find-by-name search in InjectStmtBeforeMethodBodyEnd
  //    sees only the user's pre-existing impl, not our about-to-be-
  //    appended one.
  InjectNewInstOK := True;
  InjectAfterCtorOK := True;
  if HasNewInst then
    InjectNewInstOK := InjectStmtBeforeMethodBodyEnd(Lines,
      Info.ClassName, 'NewInstance',
      Info.ClassName + '(Result).FRefCount := 1;');
  if HasAfterCtor then
    InjectAfterCtorOK := InjectStmtBeforeMethodBodyEnd(Lines,
      Info.ClassName, 'AfterConstruction', 'AtomicDecrement(FRefCount);');

  // 2. Build the impl block, omitting NewInstance / AfterConstruction
  //    when the user already has them.
  ImplBlock := '';
  if not HasNewInst then
    ImplBlock := ImplBlock + sLineBreak +
      'class function ' + Info.ClassName + '.NewInstance: TObject;' + sLineBreak +
      'begin' + sLineBreak +
      '  // Start at refcount 1 so an interface cast during the' + sLineBreak +
      '  // constructor cannot drop the count to 0 and self-Destroy.' + sLineBreak +
      '  // AfterConstruction below decrements it back to 0.' + sLineBreak +
      '  Result := inherited NewInstance;' + sLineBreak +
      '  ' + Info.ClassName + '(Result).FRefCount := 1;' + sLineBreak +
      'end;' + sLineBreak;
  if not HasAfterCtor then
    ImplBlock := ImplBlock + sLineBreak +
      'procedure ' + Info.ClassName + '.AfterConstruction;' + sLineBreak +
      'begin' + sLineBreak +
      '  inherited;' + sLineBreak +
      '  AtomicDecrement(FRefCount);' + sLineBreak +
      'end;' + sLineBreak;
  ImplBlock := ImplBlock + sLineBreak +
    'function ' + Info.ClassName + '.QueryInterface(const IID: TGUID; out Obj): HResult;' + sLineBreak +
    'begin' + sLineBreak +
    '  if GetInterface(IID, Obj) then' + sLineBreak +
    '    Result := S_OK' + sLineBreak +
    '  else' + sLineBreak +
    '    Result := E_NOINTERFACE;' + sLineBreak +
    'end;' + sLineBreak + sLineBreak +
    'function ' + Info.ClassName + '._AddRef: Integer;' + sLineBreak +
    'begin' + sLineBreak +
    '  Result := AtomicIncrement(FRefCount);' + sLineBreak +
    'end;' + sLineBreak + sLineBreak +
    'function ' + Info.ClassName + '._Release: Integer;' + sLineBreak +
    'begin' + sLineBreak +
    '  Result := AtomicDecrement(FRefCount);' + sLineBreak +
    '  if Result = 0 then' + sLineBreak +
    '    Destroy;' + sLineBreak +
    'end;';

  ClassEndAfter := -1;
  for I := High(Lines) downto 0 do
    if UpperCase(Trim(Lines[I])) = 'END.' then
    begin
      ClassEndAfter := I; Break;
    end;
  if ClassEndAfter >= 0 then
  begin
    var Buf: TStringList := TStringList.Create;
    try
      for I := 0 to ClassEndAfter - 1 do Buf.Add(Lines[I]);
      // Normalise spacing: strip any blank lines that already trail
      // the prior content so we never end up with three blank lines
      // before our first method (user's two + our leading newline).
      while (Buf.Count > 0) and (Trim(Buf[Buf.Count - 1]) = '') do
        Buf.Delete(Buf.Count - 1);
      // One blank line before our first inserted method.
      Buf.Add('');
      // Strip the leading newline ImplBlock starts with (it was there
      // so the old splice produced *some* gap; the new splice manages
      // the gap explicitly).
      var BlockText: string := ImplBlock;
      while StartsText(sLineBreak, BlockText) do
        BlockText := Copy(BlockText, Length(sLineBreak) + 1, MaxInt);
      for var BL in BlockText.Split([sLineBreak]) do Buf.Add(BL);
      // One blank line after the last inserted method, before 'end.'.
      Buf.Add('');
      for I := ClassEndAfter to High(Lines) do Buf.Add(Lines[I]);
      Lines := StringListToArray(Buf);
    finally
      Buf.Free;
    end;
  end;

  if not APreview then WriteSourceLines(Src, Lines);

  // No `override`: nothing in this chain declares an IInterface method,
  // or the command would have refused above.
  BaseDesc := IfThen(BaseClass = '', 'TObject', BaseClass) +
    ' provides no IInterface - a fresh implementation was added';

  ExtraNote := '';
  if HasNewInst then
    if InjectNewInstOK then
      ExtraNote := ExtraNote + sLineBreak +
        '- Spliced ' + Info.ClassName + '(Result).FRefCount := 1; into the existing NewInstance.'
    else
      ExtraNote := ExtraNote + sLineBreak +
        '- WARNING: could not locate the existing NewInstance body. ' +
        'Add  ' + Info.ClassName + '(Result).FRefCount := 1;  manually.';
  if HasAfterCtor then
    if InjectAfterCtorOK then
      ExtraNote := ExtraNote + sLineBreak +
        '- Spliced AtomicDecrement(FRefCount); into the existing AfterConstruction.'
    else
      ExtraNote := ExtraNote + sLineBreak +
        '- WARNING: could not locate the existing AfterConstruction body. ' +
        'Add  AtomicDecrement(FRefCount);  manually.';

  if APreview then
    AReport := Format(
      'Class %s would implement IInterface (%s).' + sLineBreak +
      'The instance then frees itself when the last interface reference is ' +
      'dropped.%s' + sLineBreak + sLineBreak +
      'Declaration:' + sLineBreak + '%s' + sLineBreak + sLineBreak +
      'Implementation:' + sLineBreak + '%s',
      [Info.ClassName, BaseDesc, ExtraNote, DeclBlock, ImplBlock])
  else
    AReport := Format(
      'Class %s now implements IInterface (%s).' + sLineBreak +
      'The instance frees itself when the last interface reference is dropped.%s',
      [Info.ClassName, BaseDesc, ExtraNote]);
  Result := True;
end;

end.

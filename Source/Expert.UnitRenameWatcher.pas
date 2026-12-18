(*
 * Copyright (c) 2026 Sebastian Jänicke (github.com/jaenicke)
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *)
unit Expert.UnitRenameWatcher;

{
  Watches for unit renames in the Delphi IDE and, when one is detected,
  triggers the normal rename dialog pre-filled with (OldUnitName ->
  NewUnitName). The user sees the usual preview list and confirms the
  rename; replacements in 'uses' clauses (and qualified references like
  'OldUnit.Something') are applied via the same editor API as an ordinary
  identifier rename, so Ctrl+Z undoes them.

  Mechanism:
  * TModuleRenameNotifier implements IOTAModuleNotifier and is attached
    to every open module. When the IDE renames the module (File > Save
    As..., or project manager rename), ModuleRenamed(NewName) fires and
    gives us the new file name. The previous file name is captured at
    notifier-create time.
  * TIdeFileNotifier implements IOTAIDENotifier and listens for
    ofnFileOpened so that newly opened modules also receive a notifier.
  * TUnitRenameWatcher owns both notifiers and forwards the rename event
    to TLspRenameWizard.ExecuteForUnit.
}

interface

uses
  System.Classes, System.Generics.Collections, Vcl.ExtCtrls, ToolsAPI;

type
  TUnitRenameWatcher = class;

  /// <summary>Per-module IOTAModuleNotifier. Captures the current file
  ///  name at creation time and, on ModuleRenamed, forwards (old, new)
  ///  to the owning watcher.</summary>
  TModuleRenameNotifier = class(TNotifierObject, IOTANotifier,
    IOTAModuleNotifier)
  private
    FOwner: TUnitRenameWatcher;
    FCurrentFileName: string;
    /// <summary>Did FCurrentFileName exist on disk when this notifier was
    ///  attached? A unit created with File > New lives in memory only, and
    ///  that is what tells it from a unit whose file is really being
    ///  renamed (issue #61).</summary>
    FFileExistedAtAttach: Boolean;
  public
    constructor Create(AOwner: TUnitRenameWatcher; const ACurrentFileName: string);
    // IOTANotifier - TNotifierObject's no-op is not enough here, see
    // TUnitRenameWatcher.ForgetNotifier (audit #38, M7)
    procedure Destroyed;
    // IOTAModuleNotifier
    function CheckOverwrite: Boolean;
    procedure ModuleRenamed(const NewName: string);
  end;

  /// <summary>IDE-global IOTAIDENotifier. Catches ofnFileOpened so that
  ///  newly opened modules also receive a per-module notifier.</summary>
  TIdeFileNotifier = class(TNotifierObject, IOTANotifier, IOTAIDENotifier)
  private
    FOwner: TUnitRenameWatcher;
  public
    constructor Create(AOwner: TUnitRenameWatcher);
    // IOTAIDENotifier
    procedure FileNotification(NotifyCode: TOTAFileNotification; const FileName: string; var Cancel: Boolean);
    procedure BeforeCompile(const Project: IOTAProject; var Cancel: Boolean);
    procedure AfterCompile(Succeeded: Boolean);
  end;

  TUnitRenameWatcher = class
  private
    type
      TAttachedEntry = record
        Module: IOTAModule;
        NotifierIndex: Integer;
        Notifier: IOTAModuleNotifier;   // to find the entry again on Destroyed
      end;
    var
      FIdeNotifier: IOTAIDENotifier;
      FIdeNotifierIndex: Integer;
      FAttached: TList<TAttachedEntry>;
      // Pending rename, handed to a plain WM_TIMER tick (see DoDeferTick).
      FPendingOld: string;
      FPendingNew: string;
      FDeferTimer: TTimer;
    procedure DoDeferTick(Sender: TObject);
    procedure AttachToAllOpenModules;
    function IsAttachedTo(const AFileName: string): Boolean;
    /// <summary>A module that closes destroys its notifiers. Nothing used
    ///  to remove the entry, so FAttached kept the entry AND its IOTAModule
    ///  reference for the whole IDE session - and when the unit was opened
    ///  again, IsAttachedTo found the stale entry by file name and no
    ///  notifier was attached to the NEW module, so its renames were never
    ///  reported (audit #38, M7).</summary>
    procedure ForgetNotifier(const ANotifier: IOTAModuleNotifier);
  public
    constructor Create;
    destructor Destroy; override;

    procedure Install;
    procedure Uninstall;

    /// <summary>Attach a per-module notifier to AModule. No-op if the
    ///  module is already tracked.</summary>
    procedure AttachToModule(AModule: IOTAModule);

    /// <summary>Called by TModuleRenameNotifier when the IDE renames a
    ///  module. Forwards the event to the rename wizard - unless the old
    ///  name was never a file (issue #61). AOLDFILEWASONDISK is what the
    ///  notifier saw when it attached.</summary>
    procedure HandleRename(const AOldFileName, ANewFileName: string;
      AOldFileWasOnDisk: Boolean);

    /// <summary>Called by TIdeFileNotifier when a file is opened in the
    ///  IDE. Attaches a per-module notifier if possible.</summary>
    procedure HandleFileOpened(const AFileName: string);
  end;

var
  UnitRenameWatcherInstance: TUnitRenameWatcher;

implementation

uses
  Expert.WorkerLatch,
  System.SysUtils, System.IOUtils,
  Expert.RenameWizard, Expert.UnitUsageProbe;

{ TModuleRenameNotifier }

constructor TModuleRenameNotifier.Create(AOwner: TUnitRenameWatcher; const ACurrentFileName: string);
begin
  inherited Create;
  FOwner := AOwner;
  FCurrentFileName := ACurrentFileName;
  FFileExistedAtAttach := (ACurrentFileName <> '') and
    TFile.Exists(ACurrentFileName);
end;

function TModuleRenameNotifier.CheckOverwrite: Boolean;
begin
  Result := True;
end;

procedure TModuleRenameNotifier.Destroyed;
begin
  if FOwner <> nil then
    try
      FOwner.ForgetNotifier(Self);
    except
      // the owner may be going away itself
    end;
end;

procedure TModuleRenameNotifier.ModuleRenamed(const NewName: string);
var
  OldName: string;
  Existed: Boolean;
begin
  OldName := FCurrentFileName;
  Existed := FFileExistedAtAttach;
  FCurrentFileName := NewName;
  // From here on the module HAS a file, so a second Save As is an
  // ordinary rename.
  FFileExistedAtAttach := True;
  if (FOwner <> nil) and (OldName <> '') and not SameText(OldName, NewName) then
    FOwner.HandleRename(OldName, NewName, Existed);
end;

{ TIdeFileNotifier }

constructor TIdeFileNotifier.Create(AOwner: TUnitRenameWatcher);
begin
  inherited Create;
  FOwner := AOwner;
end;

procedure TIdeFileNotifier.FileNotification(NotifyCode: TOTAFileNotification; const FileName: string; var Cancel: Boolean);
begin
  if (NotifyCode = ofnFileOpened) and (FOwner <> nil) then
    FOwner.HandleFileOpened(FileName);
end;

procedure TIdeFileNotifier.BeforeCompile(const Project: IOTAProject;
  var Cancel: Boolean);
begin
  // not needed
end;

procedure TIdeFileNotifier.AfterCompile(Succeeded: Boolean);
begin
  // not needed
end;

{ TUnitRenameWatcher }

constructor TUnitRenameWatcher.Create;
begin
  inherited Create;
  FAttached := TList<TAttachedEntry>.Create;
  FIdeNotifierIndex := -1;
  FDeferTimer := TTimer.Create(nil);
  FDeferTimer.Enabled := False;
  FDeferTimer.Interval := 400;
  FDeferTimer.OnTimer := DoDeferTick;
end;

destructor TUnitRenameWatcher.Destroy;
begin
  Uninstall;
  FDeferTimer.Free;
  FAttached.Free;
  inherited;
end;

procedure TUnitRenameWatcher.DoDeferTick(Sender: TObject);
var
  OldUnit, NewUnit: string;
begin
  // The timer fires from WHATEVER message loop is running - including a
  // rename dialog's own ShowModal and the ProcessMessages of its preview
  // scan. The wizard keeps ONE dialog/host/context, so opening a second
  // one there overwrote them and nilled them on the way out: the outer
  // dialog resumed with a nil host and raised (audit #40, M14). Keep the
  // pending pair and try again on the next tick.
  if (WizardInstance <> nil) and WizardInstance.DialogOpen then Exit;

  FDeferTimer.Enabled := False;
  OldUnit := FPendingOld;
  NewUnit := FPendingNew;
  FPendingOld := '';
  FPendingNew := '';
  if (OldUnit = '') or (NewUnit = '') then Exit;
  if WizardInstance <> nil then
    WizardInstance.ExecuteForUnit(OldUnit, NewUnit);
end;

procedure TUnitRenameWatcher.Install;
var
  Services: IOTAServices;
begin
  if Supports(BorlandIDEServices, IOTAServices, Services) then
  begin
    FIdeNotifier := TIdeFileNotifier.Create(Self);
    FIdeNotifierIndex := Services.AddNotifier(FIdeNotifier);
  end;
  AttachToAllOpenModules;
end;

procedure TUnitRenameWatcher.Uninstall;
var
  Services: IOTAServices;
  Entry: TAttachedEntry;
begin
  for Entry in FAttached do
  begin
    if (Entry.Module <> nil) and (Entry.NotifierIndex >= 0) then
    begin
      try
        Entry.Module.RemoveNotifier(Entry.NotifierIndex);
      except
        // ignore - module may be closing
      end;
    end;
  end;
  FAttached.Clear;

  if (FIdeNotifierIndex >= 0) and
     Supports(BorlandIDEServices, IOTAServices, Services) then
  begin
    try
      Services.RemoveNotifier(FIdeNotifierIndex);
    except
      // ignore
    end;
  end;
  FIdeNotifierIndex := -1;
  FIdeNotifier := nil;
end;

procedure TUnitRenameWatcher.AttachToAllOpenModules;
var
  ModuleServices: IOTAModuleServices;
  I: Integer;
begin
  if not Supports(BorlandIDEServices, IOTAModuleServices, ModuleServices) then
    Exit;
  for I := 0 to ModuleServices.ModuleCount - 1 do
    AttachToModule(ModuleServices.Modules[I]);
end;

procedure TUnitRenameWatcher.ForgetNotifier(const ANotifier: IOTAModuleNotifier);
begin
  if ANotifier = nil then Exit;
  for var I := FAttached.Count - 1 downto 0 do
    if FAttached[I].Notifier = ANotifier then
    begin
      // NO RemoveNotifier here: the module is destroying its notifiers, so
      // the index is already void. Dropping the entry releases our
      // IOTAModule reference and lets a reopened file attach again.
      FAttached.Delete(I);
      Break;
    end;
end;

function TUnitRenameWatcher.IsAttachedTo(const AFileName: string): Boolean;
var
  Entry: TAttachedEntry;
  EntryName: string;
begin
  for Entry in FAttached do
  begin
    if Entry.Module = nil then Continue;
    EntryName := '';
    try
      EntryName := Entry.Module.FileName;
    except
      // module may be partially constructed/destructed - skip
      Continue;
    end;
    if SameText(EntryName, AFileName) then
      Exit(True);
  end;
  Result := False;
end;

procedure TUnitRenameWatcher.AttachToModule(AModule: IOTAModule);
var
  Notifier: IOTAModuleNotifier;
  Entry: TAttachedEntry;
  ModuleFileName: string;
  Dummy: IOTAProject;
begin
  if AModule = nil then Exit;

  // Skip project modules entirely. TCustomCodeIProject's GetFileName has
  // been observed to access-violate when invoked during/just after
  // ofnFileOpened (vtable call through [ecx+$1c] on a half-constructed
  // project object inside coreide370.bpl). We only need to track .pas
  // units anyway - rename events for projects don't interest us.
  if Supports(AModule, IOTAProject, Dummy) then Exit;
  Dummy := nil;

  ModuleFileName := '';
  try
    ModuleFileName := AModule.FileName;
  except
    // module not fully constructed yet
    Exit;
  end;
  if ModuleFileName = '' then Exit;
  // Only Pascal source files need rename tracking - bypass forms,
  // resource modules, project groups, etc. before we touch them further.
  if not SameText(ExtractFileExt(ModuleFileName), '.pas') then Exit;
  if IsAttachedTo(ModuleFileName) then Exit;

  Notifier := TModuleRenameNotifier.Create(Self, ModuleFileName);
  Entry.Module := AModule;
  Entry.Notifier := Notifier;
  try
    Entry.NotifierIndex := AModule.AddNotifier(Notifier);
    FAttached.Add(Entry);
  except
    // attaching may fail for some module types; silently ignore
  end;
end;

procedure TUnitRenameWatcher.HandleFileOpened(const AFileName: string);
var
  FileNameCopy: string;
begin
  if AFileName = '' then Exit;
  // Cheap pre-filter: skip anything that isn't a Pascal source file
  // BEFORE we ever look up the module. ofnFileOpened fires for .dpr,
  // .dproj, .groupproj, .dfm, ..., and looking up a project module via
  // FindModule and then reading its FileName has been observed to
  // crash inside coreide370 when the project is still being built up.
  if not SameText(ExtractFileExt(AFileName), '.pas') then Exit;
  // The IDE fires ofnFileOpened from inside TBaseProject.AfterConstruction,
  // before the module is fully usable. Reading IOTAModule.FileName too early
  // crashes in TCustomCodeIProject.IBaseModule_GetFileName. Defer the attach
  // to the next message-loop tick so construction is finished.
  FileNameCopy := AFileName;
  ForceQueueSafe(
    procedure
    var
      ModuleServices: IOTAModuleServices;
      Module: IOTAModule;
    begin
      if not Supports(BorlandIDEServices, IOTAModuleServices, ModuleServices) then
        Exit;
      try
        Module := ModuleServices.FindModule(FileNameCopy);
      except
        Module := nil;
      end;
      if Module <> nil then
        AttachToModule(Module);
    end);
end;

procedure TUnitRenameWatcher.HandleRename(const AOldFileName, ANewFileName: string;
  AOldFileWasOnDisk: Boolean);
var
  OldUnit, NewUnit: string;
begin
  // Only consider Pascal source files
  if not SameText(ExtractFileExt(ANewFileName), '.pas') then Exit;

  OldUnit := ChangeFileExt(ExtractFileName(AOldFileName), '');
  NewUnit := ChangeFileExt(ExtractFileName(ANewFileName), '');

  // Same unit name (e.g. moved to a different folder) - nothing to do.
  if SameText(OldUnit, NewUnit) or (OldUnit = '') or (NewUnit = '') then
    Exit;

  // ISSUE #61: "File > New > Unit" + Ctrl-S is not a rename. The unit
  // existed in memory only, so no committed reference to its name can
  // exist and the dialog could only ever be cancelled - and the IDE
  // rewrites its own project entry itself.
  if RenamedUnitWasNeverSaved(AOldFileWasOnDisk,
    (AOldFileName <> '') and TFile.Exists(AOldFileName)) then
    Exit;

  // HARD RULE (learned the expensive way): a TThread.Queue/ForceQueue proc
  // runs inside CheckSynchronize, which the IDE also pumps DURING its own
  // rename transaction - opening a MODAL dialog from there lands in the
  // middle of that transaction. Observed result: the IDE renamed the file
  // and rewrote the .dpr text, but its PROJECT MODEL kept the old unit,
  // so the next save tried to write the vanished Unit544.pas and failed
  // with "Datei ... kann nicht erstellt werden".
  // A plain WM_TIMER tick runs when the IDE is back in its message loop
  // and the rename is completely finished.
  FPendingOld := OldUnit;
  FPendingNew := NewUnit;
  FDeferTimer.Enabled := False;
  FDeferTimer.Enabled := True;
end;

end.

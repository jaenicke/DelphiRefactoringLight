# Changelog

Every released version of Delphi Refactoring Light, newest first. Each entry
links to the full notes of that release. Versions before 1.7.0 were
development builds and were never released.

---

## 2.22.0 - 2026-12-18

**Three more of the reported issues.**

*A new unit is not a rename* (issue #61, MHumm): "File > New > Unit" plus
Ctrl-S opened the rename dialog for a unit that had never been saved, and
its preview could only be cancelled. Two facts now decide whether a module
rename is worth asking about at all - whether the old file existed when the
watcher attached, and whether it exists at the moment of the rename. Only
"never, and still not" is a unit that was never saved; a project-manager
rename, which really moves the file, still opens the dialog. And when the
dialog DOES open it says which of the two reasons brought it there: a real
reference, naming the file, or no answer within the probe's time budget.
That is what made the old behaviour read as "it happens sometimes".

*Extract interface can group the properties at the end* (issue #59, MHumm):
a box in the dialog, remembered like the rename dialog's own, and
`group_properties` on the MCP tool. The accessors a property needs stay with
the methods - they are methods. Off, which is the default, keeps the
declaration order of the class byte for byte.

*And it says when the new unit cannot compile* (issue #60, MHumm): a type
the extracted interface needs that the SOURCE unit itself declares cannot be
reached with a uses entry - both interface clauses would name each other,
which is F2047 - so it is deliberately not added. Until now that happened in
silence and the new unit simply did not compile. The types are named, in the
message after the extraction and in the tool's answer. Moving them along
automatically is still open.

---

## 2.21.1 - 2026-12-18

**Two reported defects, both of which produced code that does not
compile.**

*Extract Method gave a record back as a `const` parameter* (issue #64,
MHumm): a block that fills a record's fields from a query was extracted
with `const Rec`, and the result was "der linken Seite kann nichts
zugewiesen werden". The write-detection rule only ever recognised an
identifier with `:=` directly behind it, so `Rec.Id := X` reported
nothing at all - neither the record nor its field. A write reached
through a member, an index or a `^` now names the identifier it goes
through, which also covers `Arr[I] := X` and `P^.X := X`. A call, a
comparison or an argument stays a read.

*"Declare as constant" put the declaration behind the destructor*
(issue #57, MHumm): the end of an existing `const` section was looked for
at the next top-level keyword, and `constructor` / `destructor` were not
among them - so in a unit whose const section is followed by a
constructor the section ran to the end of the file. They are now, as is a
program's own `begin`, and the comment lines in front of such a keyword
belong to it rather than to the section above: a `{ TFoo }` banner no
longer pulls the new declaration in behind itself.

---

## 2.21.0 - 2026-11-22

**Wrap in try..finally: the acquisition may be selected.** The cleanup was
only ever read from the line above the selection, so marking
`Dummy := TBlub.Create;` itself left the `finally` empty. It is now
recognised where the user marked it and the acquisition stays ABOVE the
try, where it belongs - inside it, a raising `Create` would leave the
variable unassigned and the `finally` would free exactly that. A
selection holding nothing but the acquisition is refused with its reason.

---

## 2.20.2 - 2026-11-22

**Extract Method refused a whole-line selection.** Dragging over whole
lines - or Shift+Down - makes the IDE report the selection as ending in
column 1 of the NEXT line. Only the line was corrected for that, not the
column, so the boundary check read the whole last line as "code after the
selection" and refused a block that is perfectly clean. Selecting up to
the last character was the only way through.

---

## 2.20.1 - 2026-11-07

The first release since 2.11.1, so it carries everything from 2.12.0 on.
The notes below cover the whole span; the per-version entries are in
[CHANGELOG.md](https://github.com/jaenicke/DelphiRefactoringLight/blob/2.20.1/CHANGELOG.md).

Note: The binaries are for Delphi 13.2.

**What is new since 2.11.1**

- **A debug visualizer for interface references**: while debugging, it
  resolves a reference to the object behind it and shows the class
  hierarchy with the interfaces each level implements - the names read
  straight out of the RTTI bytes. Two surfaces, both switchable: a viewer
  window (on by default) and a one-line replacement in watches and
  tooltips (off by default). A double-click or the button jumps to the
  declaration.
- **A quick fix for W1058** ("implicit string cast with potential data
  loss"): it writes the conversion the compiler was doing silently into
  the code, which is what silences the warning. The caption says what it
  does NOT do - the possible data loss stays.
- **The compiler's own messages really arrive now.** The reader for the
  Messages window had never read a line since it shipped in September: it
  called an IDE getter with the wrong calling convention and wrote through
  an uninitialised pointer. And every file a build names is fed into the
  diagnostics, not only the one on top.
- **The identifier index covers every project of a project group**, and a
  unit name two projects share is resolved for the file that asks.
- **"Declare variable" is offered again** where the identifier also occurs
  inside a string somewhere above - and now as a normal local variable
  WITH its type, not only as an inferred inline one.
- **Rename can be confirmed with Enter** (issue #56, stepand76): Enter for
  the preview, Enter again to apply it.
- **New MCP tool `compile`**: the IDE's own build with the compiler's
  messages - the authority on whether an edit broke a unit. And a project
  check now says how much it LOOKED at, so "nothing found" can no longer
  be confused with "nothing examined".
- **"Find original symbol" on `inherited X`** resolves through the
  ancestor instead of asking the identifier index about the bare name.

### The debug visualizer for interface references

An interface reference tells the debugger almost nothing: it points at a
vtable, and which class is behind it is what one wants to know. The
visualizer finds the object (the reference minus the entry's offset,
proven by the class's own VMT), walks the hierarchy and lists the
interfaces each level declares, with their GUIDs and offsets and a mark on
the entry the reference really points at. A reference it cannot prove -
a delegating implementation, a COM object, a stale pointer - says so
instead of guessing.

Where the bytes cannot decide, the window says that too: one vtable can
satisfy an interface and a descendant of it, and then every name that slot
serves is listed rather than one of them picked.

### The compiler's own messages

A W1058 stood in the Messages window while the diagnostics for that very
file reported nothing. Two independent causes, both fixed: only the ACTIVE
buffer was ever fed from a build (so a message about any other file was in
no answer), and the reader that walks the IDE's message model had never
worked at all.

The second one was a defect from the day it shipped. The getter that hands
out one message buffer returns an INTERFACE through a hidden result
pointer; it was declared as returning a plain pointer, so every call
handed the IDE whatever happened to be in that register as the destination
of an interface assignment - four times per walk. The access violation
that followed was caught, which is why it looked like "reads nothing"; it
was recorded in September and treated by calling the walk less often.
Measured in the IDE's own binaries for both bitnesses this time, because
the hidden result does not sit in the same place on x86 and x64.

Result on a real session: 158 lines read where it read 0, with the tabs
named and counted.

### The quick fix for W1058

It needs no compile - the IDE's DelphiLSP reports the warning with a
position, so the fix appears like the other quick fixes while you type.
Measured over nine shapes: the position the compiler reports is the token
AFTER the enclosing expression, not the end of the converted value, so the
expression is delimited backwards from there and an argument that runs
over several lines is wrapped across them.

Where the cast would have to go around ONE OPERAND - a comparison, where
the message does not say which side was converted - the fix refuses and
says so rather than casting the whole expression.

### A project group

The identifier index was keyed on the ACTIVE project, so while project 1
of a group was active, a unit of project 2 got project 1's scope: find
unit, add-unit, "did you mean" and the uses cleanup only knew units that
project does not compile - and nothing said so. The index now covers every
project of the group, with a status row that names them; where two
projects hold a same-named unit, the file that ASKS decides which one is
meant, and only when exactly one candidate shares a project with it.

### Smaller things

- A type alias declares the name on its LEFT: the jump marks that one, not
  the type on the right-hand side.
- The quick-fix popup builds its rows from a rule instead of a list of fix
  kinds - the kind added last was shown as a hint and could not be picked.
- "Declare variable" plans into the enclosing anonymous method when the
  use is inside one, where the variable belongs.
- The parameter of a routine is renamed in BOTH headers, and a call from
  another unit is no longer taken for it.
- Several answers of the MCP tools say more precisely what happened: an
  apply that matched nothing says so first, a check reports what it
  examined, and an empty LSP answer names the cause it really has.

---

## 2.20.0 - 2026-11-07

**A quick fix for W1058: make the implicit string cast explicit.** Where
the compiler converts a string expression into a narrower type and may
lose characters, the fix puts the conversion the compiler was doing
silently into the code - which is what silences the warning. The caption
says what it does NOT do: a cast makes the conversion explicit, the
possible data loss stays.

It needs no compile: the IDE's own DelphiLSP reports W1058 with a
position, so the fix appears like the other quick fixes while you type.

Where the cast would have to go around ONE OPERAND - a comparison, where
the message does not say which side was converted - the fix refuses and
says so instead of casting the whole expression. The expression is
delimited backwards from the position the compiler reports, which is the
token AFTER the enclosing context and not the end of the converted value;
an argument that runs over several lines is wrapped across them.

---

## 2.19.3 - 2026-11-07

**The hidden result parameter is not in the same place on both
platforms.** 2.19.2 fixed the 32-bit ABI of the buffer getter after
measuring it; the 64-bit binary was not measured, and it answers
differently: x86 appends a managed result after the declared arguments,
x64 passes it in RDX - before them. So the indexed getters are declared
per bitness now, which also corrects a string getter that has had the
wrong order on the 64-bit IDE all along.

Measured in both shipped binaries rather than reasoned from one: a getter
WITHOUT declared arguments has the same shape on both, an indexed one does
not. A repository test keeps the two branches apart, because merging them
would pass an index where a result pointer belongs - on x86 a write
through a wild address, which is what cost this reader its first three
versions.

---

## 2.19.2 - 2026-11-07

**The Messages reader reads again - and it was writing through a wild
pointer.** 2.19.1 made the reader say what it saw, and on the first
measurement it said it: four message buffers found, four unreadable. The
instrumentation did its job, and what it pointed at is worse than a failed
read.

`TLineBufferList.GetItem` was called as if it returned a plain pointer in
EAX. Measured in the IDE's own binary, it returns a MANAGED value - an
interface - through a hidden result pointer in ECX, and its sibling clears
exactly such a local with `System.@IntfClear`. So every call handed the
callee whatever happened to be in ECX as the destination of an interface
assignment, four times per walk. The access violation that followed was the
lucky outcome; our `except` swallowed it, which is why this stayed
invisible.

The ABI is now the measured one, the object behind the interface is found
with the plugin's own interface resolver - which NAMES the class, so the
step proves itself instead of assuming - and the trace says which route
answered. Every other getter of the chain was measured too: `GetItem` was
the only wrong one.

---

## 2.19.1 - 2026-11-05

**The compiler's messages reach every file, and the reader says what it
saw.** A W1058 warning stood in the Messages window while `get_diagnostics`
for that very file reported nothing, and the status row said "0 line(s)
readable" without a word about why. Two independent causes.

The feed only ever looked at the ACTIVE buffer, so a message about any
other file was in no answer unless that file happened to be on top. Every
file a build names is now fed - errors first, so the bound on how many can
never drop an error while keeping a hint, and what it dropped is named.
The quick fixes follow for free: of the user's own three messages, H2077
already had a provider.

And the reader's walk through the IDE's message model had three silent
exits, so a count of 0 could not be told from "I could not read it". It
now records what it saw level by level - how many buffers, what they are
called, how many lines each holds - and cross-checks it against the
message groups the IDE itself reports through the documented ToolsAPI.
That trace is in the status window and in `get_status`. The cause of the
0 is NOT fixed by this: it is now measurable, which it was not.

---

## 2.19.0 - 2026-11-05

**Rename, confirmed by Enter** (issue #56, stepand76): type the new name,
press Enter for the preview, press Enter again to apply it. The second
half already worked - the Rename button was the dialog's default one -
what was missing is the first, and the Preview button is the default one
until there is something to apply, so the dialog shows which step Enter
is on.

What a single keystroke must NOT do is both: the scan takes seconds and
pumps messages, so a HELD Enter auto-repeats, and a repeat arriving after
the result was published would apply a preview nobody looked at. An Enter
that is still down when the result arrives is therefore ignored - the
second press the issue asks for is a fresh one. Enter on a focused button
still belongs to that button (Stop during a scan, for one), and an open
drop-down answers it itself.

The rule is one pure function (`EnterKeyAction`), so the dialog that
adopts it next does not get a second reading of "what does Enter mean
here".

---

## 2.18.0 - 2026-11-03

**A normal local variable, and a type in the inline one.** 2.17.2 made the
declare-variable fix appear again, but for `Card := GetCardInfo(CardNode);`
the only form was the inferred `var Card := ...` - and an inline variable
whose type nobody states has drawbacks the user did not want to be stuck
with.

Both forms need the same thing: the TYPE. `InferAssignedTypeIn` reads it
off the unit's own declarations - the result type of an unqualified call
("what does GetCardInfo return?"), as a method of the enclosing type or as
a routine of the unit. So the popup now offers

* `Declare local variable "Card: IKimCardInfo"` and
* `Declare inline variable "var Card: IKimCardInfo := ..."`

and the inline fix writes that type into the code. Nothing is guessed at:
a qualified call (`X.Y(...)`) and a bare identifier are left alone, because
a wrong type here is written into a declaration and does not compile.

And the normal local variable is declared where it belongs: INSIDE the
closure when the assignment is inside one. 2.17.2 withheld it there
because the plan would have put it in the enclosing routine's var section,
where the closure captures it - it is planned against the closure's own
declaration part now, and the resolver and the applier ask the same
`LocalDeclScopeLine` so a preview and the write cannot disagree.

---

## 2.17.2 - 2026-11-03

**An undeclared `Card` offered "Add unit for Card" instead of declaring
it.** The declare-variable fix of 1.12.0 was suppressed because the inline
form is offered only at the FIRST use of the identifier in the routine -
and that scan cut `//` comments but not STRINGS, so the earlier
`'..., filter by card type = '` counted as a use of "Card". It runs over
the masked text now, where a word inside a string is not a use.

Found with it, in the same shape: inside an ANONYMOUS METHOD the enclosing
routine is the outer one, so the scan looked across the whole outer
function - and a typed declaration would have been inserted before the
OUTER begin, where the closure captures it and every invocation shares one
variable. The new `EnclosingAnonymousBodyLine` (the line a closure's own
`begin` stands on) bounds the scan to that closure and withholds the typed
form there; the inline form is correct inside a closure and stays.

---

## 2.17.1 - 2026-11-03

**"Find original symbol" on `inherited Execute(...)` offered two unrelated
units.** Both rows pointed at line 1, because the window showed what the
identifier INDEX knows about the name "Execute" - and class members are not
in that index, so those two units declare something else entirely.

Two defects in one screenshot:
* the member resolution through the type graph ran only for a DOTTED
  qualifier, so an `inherited X` (and a bare `X(...)` inside a method)
  never reached it. It runs for those now, and `inherited` resolves
  against the nearest ANCESTOR - which is what tells it from an
  unqualified call: inside an override both name the same member and mean
  different declarations.
* and the ambiguous branch of the index fallback set the line to 0 without
  ever looking for the declaration, so every such row sent the user to the
  unit header. Each row now carries its real declaration line, and one
  whose declaration cannot be located says so instead of pointing at line
  1 in silence.

---

## 2.17.0 - 2026-11-03

**Two projects of a group may hold a same-named unit, and now the asking
file decides which one is meant.** 2.16.0 put every project of the group
into the identifier index - which makes "every project its own Config.pas"
a normal state. Measured what that answered: both files are indexed and
every hit carries its own path, but the three places that resolve a unit
NAME to a file took the first match, i.e. whatever order the scan
produced.

`IUnitSnapshot.TryGetUnitPathFor(name, askingFile)` resolves it the way the
compiler does: the candidate whose project the asking file belongs to -
the question `IOTAProjectGroup.FindProject` answers, precomputed from the
group's per-project file lists so it needs no IDE call on a worker thread.
EVIDENCE ONLY (`PreferUnitOfProject`): exactly one candidate must share a
project with the asking file, otherwise the old first-match answer stands -
picking on a guess is how a uses entry ends up naming the wrong file.

Routed through it: the availability gate in front of every add-unit write
(`EnsureUnitAvailable`, the quick fixes, the Find Unit dialog), the three
MCP equivalents (`add_unit`, `apply_quick_fix`, `apply_quick_fixes`,
`get_quick_fixes`), the uses closure of the project-wide scans and the
unused-units check.

---

## 2.16.0 - 2026-11-03

**The identifier index covers every project of the group.** Its project
scope was keyed on the ACTIVE project - its sources, its search path, its
`DCC_UnitSearchPath` - so while project 1 of a group was active, a unit of
project 2 (which one edits in parallel) was answered from the wrong scope:
find unit, "add unit", "did you mean", find original symbol and the uses
cleanup did not know the units its own project would have offered.

The scope is now the union of every project the IDE's project group holds
(`GetProjectGroupSources`), merged into the one project layer the index
already composes - the index is a cache for whatever file is looked at
next, so a union is what it needs. Its cache is keyed by the SET of
projects (`ProjectScopeKey`), which also means switching the active project
inside a group no longer re-keys and re-scans the whole project scope.

The status window says which projects the scope covers ("project scope:
N unit(s), M identifier(s) from K project(s)", the projects by name in the
detail) - the old behaviour was invisible and had to be inferred from what
the index did not know.

Unchanged on purpose: the project-wide SCANS (rename, find references, safe
delete, the checks) still work on the active project plus the caret's file,
and the availability gate still answers for the project that would compile
the unit.

---

## 2.15.1 - 2026-11-02

**A type alias declares the name on its LEFT.** The jump of 2.15.0 marked
`AppCore.IAppCoreLog` on the line `IAppCoreLog = AppCore.IAppCoreLog;` -
the type in the other unit - instead of the name the line declares.

The column came from `NameColumnOnLine`, which prefers the occurrence
after a '.' on purpose: it answers for a qualified header
(`procedure TFoo.Bar`), where the member IS what was asked about. A
declaration is the other way round, so it has its own rule now
(`DeclaredNameColumnOnLine`: the first occurrence that is not a member
access), and the two share one scan so they cannot drift apart. The seven
other callers really do ask the header question and are unchanged.

---

## 2.15.0 - 2026-11-02

**The interface visualizer jumps to a declaration.** Verified live, both
surfaces of 2.14.0 work - and the tree answered a question ("which class
is behind this reference, and what does each level implement?") without
offering the obvious next step.

- a DOUBLE-CLICK on a row opens the declaration of that class or
  interface. Expanding is what the +/- and the keyboard are for, and the
  tree opens expanded anyway; a row that names no declaration keeps the
  native toggle.
- a *Go to declaration* BUTTON beside *Copy report*, because a
  double-click announces itself to nobody.
- which unit is opened is decided rather than guessed: the identifier
  index names every unit that declares the name, and the unit the entry
  was found in wins among them. When neither rule decides, nothing is
  opened and the diagnosis pane says which units declare that name - a
  jump into an unrelated declaration of the same name is worse than none.
- and the pane stops calling our own text the debugger's: while the
  one-line replacement is active, the value the IDE hands both surfaces
  IS that replacement.

---

## 2.14.0 - 2026-10-31

**The interface visualizer, complete.** 2.13.x resolved an interface
reference from the RTTI bytes; this version puts it where it is used - in
the debugger, through both surfaces the IDE has, each one switchable.

- a WINDOW (on by default): the reference, the object behind it, and the
  class hierarchy with the interfaces each level declares - name, GUID,
  offset, and which entry the reference itself points at. The debugger
  offers it in its own list for an interface variable, so it is opt-in per
  use and it writes nothing.
- ONE LINE in every tooltip, watch, local view and inspector (off by
  default): the IDE allows only one such replacement per type, so this
  takes over the display of every interface variable - which is a decision
  rather than a default. When it cannot resolve a reference it hands the
  debugger back exactly what it had.
- both are switched IN THE WINDOW and in the options page, and the status
  window says which of them is registered - there is nowhere else to see
  it.
- the address of the reference comes from the evaluator (`Evaluate` reports
  the address OF the variable, so the reference is read from there) rather
  than from parsing its text; when an expression has no such address the
  text is the fallback, and the window says which route was taken.

---

## 2.13.1 - 2026-10-31

**What the first run of the resolver showed.** Stage 1 is pure, so the way
to try it is a program that resolves a reference in its OWN process and
prints what a viewer window would show - no debugger, no IDE, real RTTI.
That probe found one thing worth fixing.

- one vtable can serve an interface AND a descendant of it, at one offset -
  so the slot a reference points at can belong to two entries at once
  (`TVisBoth = class(TInterfacedObject, IOne, ITwo)`, and that is what
  System.Classes does with IInterfaceList / IInterfaceListEx). The resolver
  answered the FIRST of them as "the" interface, which is a guess dressed as
  a fact.
- it now names every interface the slot serves, says in its reason that the
  bytes carry no tie-breaker, and leaves the choice to what does have one:
  the debugger's static type name.

---

## 2.13.0 - 2026-10-31

**Resolving an interface reference, stage 1.** The request: a debug
visualizer that finds the object behind an interface reference and reads the
class hierarchy with the interfaces each level implements - resolved by name
straight from the RTTI bytes.

This version is the resolver only: pure, tested, not reachable from the IDE
yet. It takes a memory reader as a callback, so it is exactly what a
visualizer needs (a visualizer may read the inspected process, it may not
run code in it) - and exactly what a test can drive.

- the way back from a reference to its object is the RTL's own arithmetic,
  `Obj = Reference - IOffset`, and every candidate is PROVEN: the pointer
  there must be a class (its own self-pointer slot says so) and that class
  or an ancestor must declare an entry with this reference's VTable and
  offset. So the reference's interface is identified rather than guessed.
- the interfaces of each level come from that level's own interface table,
  and their NAMES from the array of type-info pointers that sits behind the
  entries - which is where the RTL itself reads them.
- the VMT offsets are not this plugin's own: they are tried for both
  bitnesses and the self-pointer slot decides, because a 64-bit target's
  offsets differ from a 32-bit one's by three pointers.
- and what the bytes do not prove is not reported: every refusal says why,
  and a name that does not read as an identifier is left empty.

---

## 2.12.1 - 2026-10-31

What the first live call of `compile` found - three defects, all of them in
what 2.12.0 had just added.

- **It did not wait.** `BuildProject` was called with `Wait = False`, so the
  Messages window was read before the compiler had written a single line:
  the answer came back instantly with "0 messages, the build produced no
  message at all" while the build was still running. It waits now, with a
  budget that covers a real build rather than the 15 s a main-thread call
  defaults to.
- **It could take the plugin down.** Compiling the project that builds
  Refactoring Light itself makes the IDE unload the package - while the
  call still sits in its main-thread trip. The stop deadline then expires,
  the module pins itself and the plugin is gone from the session, with the
  answer still reporting success. That one project is refused now, and the
  refusal says what to use instead.
- **"Writes no output file" was wrong.** `mode=check` does not LINK - no
  .bpl and no .exe - but it writes the DCUs of the active configuration
  (measured: all 112 of this package). The description, the answer's note
  and the test that had pinned the false claim all say the measured thing.

---

## 2.12.0 - 2026-10-29

Two answers an agent could not get before, both of them about what the IDE
itself knows.

### A check says how much it looked at

"0 found" and "0 examined" are different answers, and until now a check
could only give the first. The live call that produced 2.11.1's fix is the
case: `const_params` answered 0 proposals and 0 refusals, which reads like
"nothing to propose" and really meant "nothing was looked at". The counts
now come from the level where the scan DECIDES - routine headers with a
parameter list, parameter groups, and const-less string groups among them -
so the two states can no longer be confused. Visible in the dialog's
summary line and in the `scanned` object of the tool's answer.

### The new tool `compile`

The IDE compiles the active project and answers with the compiler's own
messages, read out of the Messages window. This is the authority on whether
an edit broke a unit: `get_diagnostics` reports an ANALYSIS (Error Insight,
the LSP), while this is dcc itself - E2037, E2169, E2291 and their kind are
named here and nowhere else, and every defect of the last rounds was
defined by it.

- the default `mode=check` verifies the sources WITHOUT writing any output
  file, so asking the question cannot disturb the DCUs or the BPL the next
  real build depends on; `make` and `build` do write;
- the compiler reads from DISK, so a buffer with unsaved changes is not
  what gets compiled. Such buffers are NAMED in the answer, and
  `save_modified=true` saves them first;
- errors are listed before warnings and hints, whatever the budget says;
- and an answer with no messages says WHY - a build that really had nothing
  to say is not the same as a Messages window that could not be read.

---

## 2.11.1 - 2026-10-29

The first release since 2.0.1, so it carries everything from 2.0.2 on. The
notes below cover 2.10.0 to 2.11.1; the per-version entries for 2.0.2 to
2.9.6 are in
[CHANGELOG.md](https://github.com/jaenicke/DelphiRefactoringLight/blob/2.11.1/CHANGELOG.md).

**What is new since 2.0.1**

- **Delphi 11 and 12** are supported (PR #55 by alexeydott), with one
  install script per version - `install_D11.cmd` / `install_D12.cmd` pass
  their version and nothing else, and which platforms are built is probed
  on the installation rather than derived from the version number.
- **A rename is ONE undo step** again, for every file it touches.
- **New project check "Missing const (string parameters)"**: string
  parameters passed by value although the routine only reads them. A list
  of proposals with a reason each, never a sweep.
- **New tools for the MCP bridge**: `guide` (what this server can do, in
  one call), `settings` (read and write the plugin's settings, permanently
  or for this IDE session only), `lsp_restart`, `project_open` /
  `project_close` / `project_files`, and `const_params`.
- **`debug_consistency` looks at the DCU output** the LSP configuration
  names: a directory that does not match the sources is what makes a
  cross-unit "go to definition" answer nothing.
- **"Move to unit" and "Move to new unit" are one entry** with one dialog.
- **Renaming a parameter** changes BOTH of its declarations (issues #49,
  #50 and #54 by stepand76 and Ian Branch) - before, the class declaration
  could stay behind, which does not compile.
- **Installing from inside the IDE** no longer demands a restart it does
  not need, no longer hangs the IDE, and the status window comes back where
  it was - docked, and as a tab beside its neighbour.
- Plus the Extract-Method and MCP-answer fixes of 2.0.3 to 2.6.10.

### The check found nothing at all

The first live call of "Missing const (string parameters)" answered 0
proposals AND 0 refusals for 113 project files - so nothing had been looked
at, rather than nothing being there.

A parameter group ends at a `;`, and in a WRAPPED parameter list that `;`
stands at the end of the PREVIOUS line. The group scan walked back only
within the name's own line, so the first parameter of every continuation
line was merged into the group above it: `AFile: string;` and the next
line's `ACache: TDictionary<...>` became one group, which is then no
candidate at all because ACache is no string - and a group that is not a
candidate is skipped before any reason is recorded, which is why there were
no refusals either.

Every fixture of the suite had its parameter list on one line, which is how
four green tests sat over a check that answered nothing. The new one carries
the real shape, in both directions: a `;` at the end of a line ends the
group, a `,` continues it.

## 2.11.0 - 2026-10-29

### Project check "Missing const (string parameters)"

TurboMagic's idea from the forum: find the string parameters a project
passes BY VALUE although the routine only reads them. Every one of those
copies the string on every call.

It is a LIST, not a sweep, and that is the design rather than caution. What
the check can prove is that the body does not write the parameter and that
both of its headers are known. What it cannot prove is that no CALLER
releases the variable it passes: a `const` string parameter aliases that
reference without raising its count, so such a case dies with
`EInvalidPointer` and no compiler warning - measured with dcc32 37.0 before
a line of this was written. So each row is a proposal with its reason, and
nothing is written until you tick it.

Refused and SAID, each with its own reason instead of a silent skip: a body
that writes or takes the address of the parameter, a `virtual` / `override`
family (a descendant's override must keep the signature), a method an
`interface` declares (`const` is part of it - E2291, measured), a
`published` method a `.dfm` may bind, a routine whose name is used as a
procedural VALUE (`procedure(S: string)` and `procedure(const S: string)`
are incompatible types - E2009, measured), and anything whose two headers
cannot both be read. A parameter GROUP (`A, B: string`) is the unit of work,
because one modifier serves all of it.

Reachable from *Refactoring Light -> Project checks -> Missing const (string
parameters)...* and as the MCP tool `const_params`, which lists by default
and writes only the ids you name.

## 2.10.1 - 2026-10-29

### Which platforms an install builds comes from the installation

The Delphi 12 install failed because it tried to build a Win64 package.
`install.cmd` decided that from the version number, on the claim that Delphi
12 was the first with a 64-bit IDE - which was wrong, so Delphi 11 got
`Win32` and everything newer got both.

A design-time package is built for the IDE it is loaded INTO, so Win64 is
only worth a round when that installation HAS a 64-bit IDE, and it is only
possible when it also ships the Win64 `designide.dcp` the package requires -
without it the Win64 round fails at the compiler. The new `platforms.cmd`
probes both and answers per installation, so a Delphi 12 that ships them is
served just as a Delphi 13 is, and one that does not is built for Win32
alone with the reason printed. `install_D11.cmd` and its siblings pass their
version and nothing else now; a second argument still pins the list by hand.

### Also

`install.cmd` carried a BACKSPACE character in a comment ("bin64<BS>ds.exe")
- a backslash eaten by a shell heredoc while the script was written. Nothing
shipped may carry such a byte, and a test now sweeps every script, source and
.md file for them.

## 2.10.0 - 2026-10-29

### One install script per Delphi version (PR #55, alexeydott)

`install.cmd` takes the version its registry branch is named after and
stays Delphi 13 without an argument, so `install_D11.cmd` and
`install_D12.cmd` do nothing but pass theirs - and there is one install to
keep working rather than three. The same for `uninstall` and `rebuild`, and
`Standalone\build.bat [config] [version] [directory]` follows the rule.
The PR's own scripts hard-coded Delphi 12 instead, which is what made them
unusable for a Delphi 13 install.

What a registration points at can no longer be derived from the version
either: `{$LIBSUFFIX AUTO}` appends the PRODUCT suffix, and only Delphi 13
has it equal to its registry number. It is read from the TARGET
installation now - the suffix of the `rtl*.bpl` that IDE ships - so it is
right whatever the two numbers are, and on Delphi 13 it is the 370 it
always was.

### Delphi 11 and 12: contributed compatibility code

The `{$IF CompilerVersion < 36.0}` branches of PR #55 are in: the older
line-editing API, no `INTAEditorLocalMenu`, a paint state without
`CharWidth`, the `PrivateUsge` typo of the older `Winapi.PsAPI`, and the
async code-insight manager behind `{$IF Declared(...)}`. None of it is
tested here - no Delphi 11 or 12 is installed - and none of it can affect a
Delphi 13 build: for the five units whose only change is such a branch, the
text the 37.0 compiler reads is byte-for-byte what it read before
(measured with a preprocessor that evaluates exactly those directives).

### One Undo step per file after a rename

A rename used to write one editor operation per occurrence, so taking a
30-occurrence rename back needed 30 times Ctrl+Z. The token edits of one
file go through a single undoable writer now, validated as a batch against
one snapshot of the buffer before anything is written - so a file is
renamed completely or not at all, and one Undo takes it back.

### Tests

Two fixtures built their own input through `TEncoding.ANSI`, which means
the fixture loses characters before the test runs on a Windows whose ANSI
code page is not the one that was assumed - the bytes are explicit now.
Two new cases for `DecodeVcsOutput` (a last line without a newline, and
that the byte COUNT rather than the buffer capacity decides) pass as they
are. And the two script sweeps of the hygiene tests DISCOVER the scripts
instead of walking a list of five, which had left `Standalone\build.bat`
out of both rules and would have left this round's new scripts out as well.

### Not taken from the PR

Its project-file changes: the package's `DCC_UnitSearchPath`, the dropped
Win64x configuration group, the flipped `IMPLICITBUILDING` options and the
standalone's own `.dproj`. The build needs none of them (every unit is
referenced with its path), and a project file is the one place where a
change nobody needs can quietly cost a platform.

---

## 2.9.6 - 2026-10-29

### A parameter cannot be used in another unit (issue #54, Ian Branch)

The scope rule of 2.9.4 told a call of a routine from the parameter of the
same name - but only inside the routine's own unit: outside it the rule had
no opinion, while the rename's targets are line-keyed, so a call from
ANOTHER unit resolved to a header line and was renamed with the parameter.
Measured live on 2.9.5 with his two-unit fixture: `Title('x')` in unit B
became `ATitle('x')`, which is E2003. A parameter cannot be used outside its
routine, so once the body is delimited and holds no `{$I}`nclude, no other
unit can hold a use of it either - and with an include in the body nothing
outside the plan's own file is decided at all.

### A unit that only a package can bring in

Adding `DesignIntf` reported that the unit is not on the path and offered to
add its file to the project or its folder to the search path. Neither is a
way in: the units of `source\ToolsAPI` are shipped compiled inside
designide.dcp and no `.dcu` for them exists, so what makes the compiler see
them is the package - a package project's `requires` clause, and nothing
else is shipped to do it with. The check now reads that clause: a project
that already requires the package is not warned at all, and one that does
not is told which clause to add instead of being sent to a path. Measured
with dcc32 37.0, which is also what bounds the rule: all 42 units of
`source\ToolsAPI` resolve with `-LUdesignide` alone, while the 67 of
`SOURCE\PROPERTY EDITORS` are in no `.dcp` at all - for those the search
path really is the way, and it keeps being offered.

---

## 2.9.5 - 2026-10-28

### Two things the live install of 2.9.4 showed

- **The reload report said the tab was lost while the window WAS a tab.** The
  box after an install reported "back in its dock site, but no longer as a TAB
  beside the Messages view" - and the status window said, at the same moment,
  that it is a tab beside it. The outcome was INFERRED from the dock site the
  window was handed back into; the editor window's own dock panel makes two
  clients a tab group by itself, so that inference was wrong. It is a
  measurement now, and it is taken again when the box is actually due, because
  the IDE settles part of a dock through a posted message.
  Found with it: the sibling lookup that rebuilds a tab group required the
  neighbour to be a `TDockableForm` and therefore rejected the IDE's own
  Messages view. What a splice really needs is the neighbour's dock SITE, which
  is what it asks for now.
- **The MCP bridge handed its pipes over only once per Claude Code session.**
  Since 1.33.0 a bridge whose exe an install replaced hands stdin/stdout to the
  new one - but the successor was started with `--no-relaunch`, which is
  permanent, so the SECOND install in one session left the old bridge serving
  while the status row promised otherwise. The successor now carries a hop
  count instead, with a backstop; measured end to end with two installs in a
  row. The mismatch row also says what a new session cannot fix: the exe on
  disk is only as new as the last `install.cmd`, because the IDE's own
  "Install" renews the BPL alone.

---

## 2.9.4 - 2026-10-28

### Renaming a parameter: eight shapes (issue #54)

**Ian Branch** audited the parameter pairing of 2.6.1 / 2.6.8 a second time
and found eight shapes. Four of them wrote code that does not compile, which
dcc32 37.0 confirms for each: a parameter whose two headers disagree is E2037
plus an undeclared identifier for every use in the body.

- **A method declared after a nested type** - an interface, a record or a
  class inside the class - was attributed to THAT type. For a nested
  interface the answer was even "this routine has one header", so the
  declaration was renamed and the implementation header was not. The owner is
  now the NESTING: one walk counts all five kinds of type body, so their
  `end;` no longer closes the type around them, and it answers the whole path
  a nested type's implementation header carries.
- **A parameter spelled like its own routine** (`procedure Title(const
  Title: string)`): a CALL to the routine resolves to a header line, the
  rename's targets are line-keyed, and the call was renamed with the
  parameter. The parameter's scope is its routine's body, and that is what
  tells the two apart now.
- **A body written after the `;` on the header's own line** made the body's
  use of the parameter look like part of the header, and it was silently
  dropped. A header span carries COLUMNS now.
- **Two headers on one line** (Delphi allows it): the first one was read, so
  the wrong parameter was renamed - in both of its headers, which compiles.
  The caret's column picks the header, and without a column such a line is
  refused with the count instead of guessed.
- **A `class operator`**, a method after a nested record, a method of a
  nested class and an **implementation header without a parameter list**
  (legal Delphi, it fits any declaration of that name) were refused; all four
  pair now.
- Found on the way: safe delete, edit methods and change signature would have
  offered an operator for deletion, for a move and for a signature change -
  an operator is reached through its SYMBOL, so a name scan is no evidence
  that it is unused, and not one in the shipped RTL carries `overload`.

---

## 2.9.3 - 2026-10-28

### Nothing follows a failed build - and no post event verifies a file the install did not write

Issue #52, reported and fixed by **Ian Branch** (PR #53): 2.6.9 gated only the
artefact copy on the build, so after a FAILED build the entry still registered
its packages and experts - the previous BPL, as if it were new - and its post
events still ran, verifying the file that was already there. `AfterBuildSteps`
is now the one policy the installer asks once, and every step it withholds
logs what did not happen.

- **The other half of that question**, found while reviewing the PR: the build
  can succeed while its artefact does not reach the target (a missing source
  file, a target nobody may write). The post event then answers for the file
  the target already had and the install reports it as verified - which is how
  a nine-day-old MCP bridge once survived. A failed copy now withholds the
  post events, and nothing else: a package is registered where the BUILD
  writes its BPL, not where a file copy puts it.
- The gate reads an explicit outcome instead of the copy's `out` parameter,
  which is never written for an entry that has no files at all.
- A hygiene test reads the rule off the step BLOCKS rather than off the number
  of gates: issue #52 was one ungated block, and counting gates stays green
  when a fifth one is appended.

---

## 2.9.2 - 2026-10-28

### The reload report is readable after the box is gone

The marker that carries what a reload could not restore is consumed by the
load that reads it, so once the warning box was dismissed its content existed
nowhere. Every report that is shown is now appended to
`%TEMP%\DelphiRefactoringLight.reload.log` with a timestamp.

---

## 2.9.1 - 2026-10-28

### The first install of 2.9.0 still landed beside the neighbour

Two reports on 2.9.0, and the second one ("beim zweiten Versuch ging es")
named the cause: the first install after it reads the marker the PREVIOUS
version wrote, which carries no tab siblings - and the code then treated a
dock into the panel as a full restore, which skipped the saved desktop, the
one source that knows the tab group without that marker. So the window landed
beside its neighbour and the report said nothing. It now decides from WHERE
the window landed and keeps looking until the tab is back; whether it can
NAME the neighbour only decides what the report says.

- **The window no longer waits five seconds.** Those five seconds were
  measured for the warning box, which must not open while the IDE is still
  installing - and the window had been put on the same timer. It comes back as
  soon as the IDE is usable again; the box keeps its distance.

---

## 2.9.0 - 2026-10-28

### The status window comes back as a TAB, not just in the right place

Report on 2.8.2: the window was docked again after installing the package,
"allerdings nicht in der korrekten Schachtelung. Eigentlich war es ein Tab
neben Meldungen, jetzt ist es rechts daneben angedockt." Being a tab is a
RELATION to another window, and the restore only ever carried a PLACE.

- **The tab group is restored, not just the dock site.** The host that holds a
  tab group dissolves when its last-but-one client leaves, so after a reload
  there is nothing left to re-enter - the restore used the panel that host sat
  in, and docking into a panel puts a window BESIDE its old neighbour, never
  into a tab with it (measured: the IDE's dock tree turns "client" into
  "right" in a non-empty tree, and has no tab concept at all). So the other
  clients of the host are now remembered when the package unloads, and the
  tab group is rebuilt with the one that is still there - the same way the IDE
  itself builds one when you drag a window onto another.
- **The saved desktop can do it too**, which is what makes this work on the
  FIRST install rather than the second: its own "TabDockClients" line names
  the tab group, so a marker written by an older version does not have to.
- **And a restore that lost the tab says so.** The old check asked whether the
  window is inside the right dock site, which was true for the reported state -
  so it reported a success and the box stayed silent, leaving the user to
  notice. It now distinguishes "back the way it was" from "back in its dock
  site but no longer a tab beside <window>", and only the second one is worth
  a sentence.
- **The status window row names the relation**: "open and docked in
  TabDockHostForm (DockPanel) in Main Window (DockBottomCenterPanel), as a tab
  beside MessageView". That row is what diagnosed each of the last two rounds
  in a single look.

---

## 2.8.2 - 2026-10-28

### The docked window came back in the middle of the screen

Report on 2.8.1: closing the status window and reopening it from the menu
works, but after installing the package again it reappeared free-standing in
the middle of the screen - "and that is what the status window says too".
It did: the row read **"open and docked, host unknown"** while the IDE's own
object tree showed the window sitting in a dock host. That is the defect, and
the row named it.

- **A dock host is identified by its NAME now, not by its DeskSection.** The
  section is what the desktop file uses, and a host the IDE creates when you
  DRAG a window to dock it has none - it is called "TabDockHostForm", beside
  the "DockSite0..4" the saved desktop created. So everything that keyed on
  the section called that host unknown, and a reload had nothing to put the
  window back into. A form's component name is there in both cases.
- **The whole dock CHAIN is carried over, not just the host.** Whether the host
  is still there when the next instance looks depends on how it was made.
  Measured in the IDE's own binaries: a tab dock host posts itself a message as
  soon as one client is left, hands that client its own dock place and then
  releases itself - but one flag exempts a host the saved desktop created, so
  those stay and a host you made by dragging dissolves. The restore therefore
  takes the deepest link of the chain that still exists: the host while it is
  there, and otherwise the site that host was docked in - which is where the
  remaining client goes too, so the window comes back in the same place either
  way.
- **A docked window has a screen rectangle again, as the last resort.** 2.8.1
  recorded no bounds for a docked window, because the raw rectangle of one is
  its dock site's client coordinates - which is what had put the window in the
  top left corner. Converted through the parent it is true in both states, so
  when no dock site of the chain is left the window comes back over the place
  it occupied instead of in the middle of the screen. That is a position and
  not a layout, so the box still says the dock site could not be restored.
- **A dock host's name is only an identity while that host lives.** Found by
  reviewing this very change set: "TabDockHostForm" is the design-time name
  that EVERY tab dock host carries - the "DockSite0..4" of a saved desktop are
  the ones the IDE renamed - and the RTL hands a freed name straight back to
  the next form it streams. So a host that dissolves when the status window
  leaves it gives its name away, and anything matching on that name could have
  docked the window into a stranger's tab group and called it a restore. The
  unload now records whether the host will survive at all (its client count
  decides it), and the name of one that will not is not looked up again - the
  restore takes the next link instead, which is where that host's own
  remaining client goes too.
- **A window you floated yourself stays where you put it.** The remembered dock
  place is never cleared, so pressing the menu entry for a window that is open
  and free-standing used to dock it again - undoing the user's own drag. The
  fallback now applies only to a window that was not already on screen, which
  is the case it was written for: one the IDE has just handed back.
- **And the restore no longer uses the IDE wrapper's "replace" form.** Read in
  the shipped VCL source: for a client that is not docked anywhere - which is
  every window after a package reload - that path floats the control it is
  replacing out of its dock site first. Against a tab host that also held the
  Messages window, a restore would have moved something else out of the user's
  layout and then reported success. A tab host is docked into through its own
  form now, with the wrapper's non-replacing form - that is where the IDE
  keeps its tab bookkeeping - and every other host through its site control.

The status row reads "open and docked in TabDockHostForm (DockPanel) in Main
Window (DockBottomCenterPanel)" from now on - the host, and the place the
window falls back to, both named before either of them happens.

---

## 2.8.1 - 2026-10-27

### The docked window came back at the top left corner

Report on 2.8.0: closing the status window and reopening it from the menu
works, but after "Installieren" it reappeared free-standing in the top left
corner of the screen. Two defects, and the status window named the first one
in a single call - it said the window was docked in "Main Window" while the
IDE's own object tree showed it sitting in DockSite5.

- **The dock host was read one level too high.** `GetParentForm` defaults to
  the OUTERMOST form, and a tab dock host is itself docked into the IDE's main
  window - so every docked window of ours reported "Main Window", which is no
  tab host, and the restore gave up before it started. It reads the form that
  really owns the dock site now, and it also remembers the site CONTROL inside
  it ("DockPanel", "DockBottomCenterPanel"): a window docked straight into one
  of the main window's panels has the main form as its host, and there the
  panel is the only thing that says where.
- **A docked window has no screen bounds.** Its `BoundsRect` is in its dock
  site's client coordinates, so Left and Top are near zero - and using that as
  a free-standing position is exactly the top left corner. Those bounds are no
  longer recorded for a docked window, and the docked restore no longer has a
  bounds argument at all: a window at the IDE's own default place is the
  better failure, and the box still says what did not work.

The saved project desktop is now also asked when the live hand-over names a
host the IDE does not offer, not only when the hand-over carries no host. That
is what makes the FIRST install after this change work: it reads the marker
that the previous version wrote, with the wrong host in it.

The status row reads "open and docked in DockSite5 (DockPanel)" from now on,
so a failure says which half of the pair did not work.

---

## 2.8.0 - 2026-10-27

### The status window really comes back docked

Two reports, one wrong claim of mine behind both. 2.7.0 said a docked status
window "cannot be put back - its place belongs to the project desktop, which
only the IDE can restore". The user pointed at MMX Code Explorer: close its
window with the X, call its menu entry, and it reappears exactly where it was
docked - saved desktop or not. So the claim was wrong, and measuring MMX said
why.

What the project desktop records is the membership of the DOCK SITE, not of
our window: `[DockSite5] TabDockClients=MessageView,RefactoringLightStatus`.
That site is a window of the IDE's own - so it is still on screen after our
package was unloaded and loaded again, and it can be found at runtime by the
same section name the file uses. Two things follow, and both are fixed:

- **Closing the window and reopening it from the menu** now puts it back in
  its dock site. It used to call `Show` on a form that was merely hidden,
  which leaves a docked form hidden where it is; the IDE's own entry point for
  showing a dockable window is what every other package uses here.
- **After "Installieren"** the window is handed back to the dock host that
  held it. The unload reads that host from the live form and passes its name
  to the next instance; if that is missing - an older marker - the saved
  desktop file is read as a fallback.

The box therefore mentions the window only when it could NOT be put back, and
the new status row "this window" says what it is doing ("open and docked in
DockSite5"), so the next report has a number rather than an impression.

### A double free on every unload with the window open

Found while measuring the above, and older than it: `UnregisterDockableForm`
frees the form itself - that is what its body does - and the plugin freed it
one line earlier. So every unload with the status window open freed it twice,
which corrupts the heap instead of raising, and the `try/except` around it
could never have shown it. The IDE frees the window now.

## 2.7.0 - 2026-10-27

### Installing no longer asks for a restart it does not need

The box that appeared after every "Installieren" demanded a restart for a
reason nobody had ever measured: "the IDE still holds references to the
previous package version". Reading the registrations says otherwise -
fourteen of the fifteen things `Register` sets up are taken back by the
finalization, and the fifteenth is the package wizard, which the IDE owns
and no API hands back.

What a reload really loses is INITIALISATION: state that is built from IDE
notifications which cannot fire again for a project that is already open.
So the plugin catches that up by itself now and the box appears only for
what is left:

- **the project.** A project that was already open sends no "project
  opened" notification, so the identifier index had no project scope and
  DelphiLSP was never prewarmed - while the status window said "ready",
  because the global scope was there. That is the gap that reads as "it
  finds nothing any more since I installed".
- **the headless buffers of the MCP bridge.** The modules belong to the IDE
  and survive; only the plugin's list of them went with the old image - and
  without that list `buffer_close` refused them as the user's own, so a
  modified module nobody can see was unreachable for the rest of the
  session.
- **the status window.** A free-standing one is put back exactly where it
  was. A docked one cannot be: its place belongs to the project desktop,
  which only the IDE can restore - so that one is said, instead of coming
  back as a floating window in the middle of the screen.

What the previous unload could not finish is passed to the new instance and
reported - a worker that did not end in time, or a foreign add-on that
chained its editor context menu onto ours. Those are the cases that really
do want a restart, and they are rare.

### The gutter, and two workers that were never joined

- **Live blame gave every buffer it had widened back**, not only the one on
  top. What was not handed back read as the buffer's own width after the
  reload, and the column was then added on top of it.
- **The live quick-fix checker and the blame reader are joined**, not just
  counted. A counter drops in the worker's own `finally`, i.e. before the
  code that releases what the worker captured has run - and that code
  belongs to the package that is about to be unmapped.

## 2.6.11 - 2026-10-27

### The restart hint hung the IDE

Reported with a stack trace: after installing the package into a running
IDE the restart warning appeared, and confirming it left RAD Studio hanging
with "unexpected wait event 4" over and over - the box coming back each
time.

`ShowRestartHint` opened its message box from a `TThread.ForceQueue`
closure. Those run inside `CheckSynchronize`, which the IDE pumps from
inside its OWN transactions - and `TRestartHint.Check` is the last
statement of the package's `Register`, i.e. it runs inside exactly such a
transaction (`InstallPackage` -> `ClearCaches` -> `SetCompState` ->
`TParseThread.Add`). A modal window there does not return until the user
answers, so the install never finishes.

The project's own remedy, used twice before for the same reason (the
Structure notifier and the unit-rename dialog): the hint parks a flag and a
plain `TTimer` tick opens the box. Measured in the RTL, that is the channel
a transaction cannot reach - `CheckSynchronize` runs the synchronization
queue and dispatches no window messages, so it cannot deliver a `WM_TIMER`.

### ...and the same wedge on the way back

Chasing the defect class found a second route into it, in the RTL rather
than in our code: when a **queued** closure raises, `CheckSynchronize`
itself calls `ApplicationHandleException` - in the VCL a modal
`TApplication.MessageBox`, inside whatever transaction pumped the queue, and
one that does not even raise `Application.ModalLevel`. So "state only" was
never the whole rule for such a closure: it must also not raise. Three of
the ten queued callbacks called into real work unguarded, two of them on the
project-open path, which is a transaction.

The rule now lives in one place - `QueueSafe` / `ForceQueueSafe` in
`Expert.WorkerLatch` - and what it swallows is counted and named in the
status window, because swallowing without a channel is how a defect goes
quiet. Two repository checks hold both halves: nothing may call
`TThread.Queue` directly any more, and no such callback may open a modal
window.

---

## 2.6.10 - 2026-10-26

### Extract Method refused two things the compiler accepts

Issue #51 by Ian Branch, both of them in the parameter-type check 2.6.3
added, and both measured with dcc32 37.0 before anything was changed.

A parameter the block uses but that comes from the **enclosing routine's
own header** was refused when its type is written out in place - the
reported case is `const A: array of Integer`. That parameter already *is*
an open array, and forwarding its declaration verbatim compiles and means
the same thing. What 2.6.3 was built for stays refused: a **local**
dynamic array promoted to a parameter really does lose `SetLength`
(E2008), which the same probe confirms.

And a type name is a name by the language's rule, not by an ASCII set:
`TKündigung`, `Verträge.TÄnderung` and the escaped `&Type` are legal type
names, compile as parameter types, and were read as "written out in place".

Both refused rather than wrote wrong code, so they cost an extraction, not
a unit.

---

## 2.6.9 - 2026-10-26

### A build that failed does not get its artefacts installed

Found while reviewing the installer helper before porting it upstream, by
three of four review dimensions independently.

Since 1.30.1 the installer copies a file the build it just ran PRODUCED -
that is how the MCP bridge reaches its install folder. The build's result
was discarded, though, so a compile error left the previous build's exe
being copied over the target and logged as "Build artefacts installed: 1",
with the entry's post event then verifying the old binary. That is exactly
the stale-binary class of bug the staged copy was added to prevent, and it
had a nine-day and a four-version precedent in this plugin's own history.

The copy now happens only when the build succeeded, and when it did not,
the log says how many artefacts were NOT installed and that the target
keeps the file it had. A copy pass in which every file failed no longer
writes a green success line either.

### The name an install moves a running file aside under

It promised to be unique and was not: it came from `Random` without
`Randomize`, so every process started at the same first value and every
install walked the same collisions - and after twenty tries the loop left
with a name that exists, where the rename then failed with a message about
a destination nobody had asked for. It is a timestamp now, and a name that
is still taken is refused with its reason.

The shape has a consumer: since 1.30.1 the installer writes the bridge's
aside copy, and `CanonicalBridgeExePath` reads it back to tell "the install
replaced the exe under this running session" from "the install never
finished" - two situations that need opposite advice. A test now holds
those two ends together.

---

## 2.6.8 - 2026-10-26

### A parameter is declared at two POSITIONS, and only one pair of them

Issue #50, an audit of the parameter pairing 2.6.1 had just shipped. Five
points, and the first four are the same mistake seen from four sides: a
parameter was looked for by NAME and on LINES, where it really stands at two
positions in two headers that have to be the same routine.

What that produced, each case measured against the compiler:

- two overloads sharing a parameter name paired crosswise, so renaming
  `Init(const Title: string)` renamed the `Title` of `Init(const Title:
  string; X: Integer)` as well - and from a declaration the FIRST
  implementation of that name was taken, whichever it was;
- a nested routine paired with an interface declaration of the same name,
  i.e. with a routine in another type entirely;
- where the pairing could not be established the rename went ahead with one
  header, which does not compile (E2037, plus an undeclared identifier for
  every use in the body). Six shapes reached that: a class declared in the
  implementation section, a nested type, a `{ }` comment inside the
  parameter list, a header longer than twelve lines, a `const [ref]`
  parameter, and a `class operator`;
- and the targets were whole LINES, so a parameter named like its own
  routine renamed the routine name too, a type or a default value spelled
  like the parameter counted as the parameter, and the owner-type scan -
  which exists to reach a method's overrides - ran with the parameter's name
  and could rename a same-named parameter of a descendant.

A parameter rename is therefore planned as a whole now: both headers are
read with their real parameter lists, they pair only when those lists agree
in names, modifiers and types, exactly one candidate has to fit, and every
renamed place is a position inside a parameter list - never a line. A
routine that is declared once by design (an interface or dispinterface
member, `abstract`, `external`, a nested routine) is recognised as such
instead of being paired with something; anything else that cannot be
established REFUSES the rename and says why.

### An empty answer lost the one thing it exists to say

The fifth point, and it is older: 2.1.1 let a tool phrase the empty answer
in its own words, and four tools then passed their DESCRIPTION there. So
`lsp_implementation`, `lsp_document_symbols`, `lsp_signature_help` and
`lsp_completion` never said that nothing came back, and the paragraph about
an unresolved symbol followed a sentence about ranges.

The two are separate now - what an empty answer MEANS for this tool, and
what the answer is - and the symbol diagnosis only goes to the tools that
resolve a position. `lsp_implementation` no longer points at
`find_original_symbol` either: having no implementation is its normal
answer.

---

## 2.6.7 - 2026-10-26

### "Remove unused private" grew the unit by a blank line

Found by running the fix of 2.6.4 on a real unit: the member and both its
documentation blocks went, the two neighbours kept exactly one blank line
between them - and the unit had one line more than before, at its very end.

The removal joined its lines through a `TStringList`, which appends a line
break of its own; the empty element that stands for the file's own final
break then became a new blank line. Every removal added one. The same join
also used the system line break, so the whole-file path would have rewritten
an LF-only unit as CRLF - exactly what the line-ending check exists to
prevent.

That rule already existed twice in this plugin (the method move has it, and
a copy sat forty lines below the defect in the same unit). It has one home
now, next to the split it inverts, and the two copies use it.

---

## 2.6.6 - 2026-10-26

### Extract Method: a member is not something the block needs

Two reports from the same method: the extracted routine was given a
parameter for `AWorkSheet.Cell` and none for the `LineStr` it really uses,
and it declared a local `AsFloat: string` that nothing reads - `AsFloat`
being a `Double` property of a cell.

Both start in the same place: the block's identifiers were collected with
every name the text holds, the MEMBER after a dot included. For
`AWorkSheet.Cell['A' + LineStr].AsString` that is `Cell` and `AsString` as
well - names that belong to a type and that the new routine can never be
given. Each one costs a DelphiLSP round trip, and wherever the answer does
not place it safely, such a name ends up as a parameter or as a local of
the new routine. A member is skipped now, as the scan that looks for uses
OUTSIDE the block has always done. A range (`cA..cZ`) is not a member
access, and a name that is a member here and a variable three characters
on is still found - at the right place.

### ...and the selection's columns are the ones in the file

`IOTAEditBlock` reports DISPLAY columns - a tab counts as its width on
screen - while everything that works with a selection uses them as
positions in the text. On a tab-indented file that shifts every position
of the selection's FIRST line, so Extract Method asked DelphiLSP about
whatever stood there instead. The conversion the completion popup already
uses is applied to a selection now; on a line without a tab nothing changes at
all.

---

## 2.6.5 - 2026-10-21

### The install on a machine where Delphi belongs to another account

Where Delphi was installed by a different user, its installer writes that
user's Documents folder into `rsvars.bat` and the registry as the common
directory - and msbuild then dies with `MSB3191` on folders the build never
writes to. 1.25.3 moved the outputs (BPL, DCP, `.hpp`) away from there,
which was not enough: `CodeGear.Delphi.Targets` also builds its
"create these directories" list from `$(DelphiHPPOutputPath)` and a `Dcp`
path of its own, which no `DCC_*` override reaches. Measured on both
projects: two `MSB3191` survived.

The ROOT moves with the outputs now - as an msbuild property, so the
environment keeps Delphi's own value and the `bds.exe` fallback still finds
the IDE's packages. For the helper that is built first this is
unconditional (it produces an exe and writes none of those folders); for
the entries of the install it happens only where this account really cannot
write the common directory, i.e. exactly where the output root moved too.
The artefacts still land where the explicit outputs say - measured.

---

## 2.6.4 - 2026-10-21

### "Remove unused private ..." takes the XMLDOC with it

Suggested in the forum: the quick fix removed the declaration and the
implementation of an unused private member and left the `///` comments
above them behind, documenting nothing. A `///` block describes what
follows it, so it goes with it - above the declaration and above the body.
Safe delete has always done this; it is one rule in one place now, and
both ask it.

---

## 2.6.3 - 2026-10-21

### Extract Method keeps a type that is written out in place

Reported in the forum: a local `Handles: array[0..0] of THandle` arrived in
the extracted method as `Handles: array;`, which compiles nowhere. The type
was read as the first identifier after the colon, so everything from the
`[` or the ` of ` on was dropped - the same for `set of Byte`,
`string[20]`, `^Integer` and `procedure(X: Integer) of object`. Both paths
that determine a type had it: the DelphiLSP hover and the fallback that
reads the declaration line when there is no hover.

A local that MOVES into the new method keeps its type verbatim now. A
variable the block SHARES with the code around it would become a
parameter - and there such a type is not allowed at all (measured with
dcc32: E2029). That case is refused with the reason and the way out
(give the type a name) instead of generating something that does not
compile. `array of T` is refused too: it is accepted in a parameter list,
but as an OPEN array, which is no longer the dynamic array it came from -
`SetLength` on it does not compile.

---

## 2.6.2 - 2026-10-21

### A rename on a parameter stops waiting for an answer that cannot come

Starting a rename on a parameter in a declaration works since 2.6.1 - after
82 seconds of nothing. Before the scan, the rename asks BOTH DelphiLSP
sessions for the symbol's declaration, to find out which of the two can
answer at all; a freshly started agent session answers everything with null
and nothing else can tell them apart. For a parameter neither one ever
answers, because a parameter is declared at that very position and the
server says nothing at a declaration - measured on a warm session that
resolves a use of the same parameter two lines further down. So that probe
could only ever end in its own timeout, and the scan then continues exactly
as it does when the probe is skipped. It is skipped now.

Only for a parameter: a caret on a method declaration IS answered when that
method overrides one, and that answer - the ancestor - is what makes the
rename reach the whole family.

---

## 2.6.1 - 2026-10-20

### Renaming a parameter changes both of its declarations (issue #49)

Reported by stepand76: put the cursor on a parameter in the method body,
rename it, and the implementation header and the body followed - the
declaration in the class did not. Measured with dcc32 37.0 before anything
was written: Delphi requires a routine's parameter names to be **identical**
in its declaration and in its implementation header, for a class method and
for a free routine alike. So the result does not compile - E2037
"Declaration of 'X' differs from previous declaration", plus an undeclared
identifier for every use in the body.

Why it happened: a parameter is declared twice, and DelphiLSP answers
nothing at either of the two. The rename verifies every occurrence against
the positions it knows the symbol by, so the second declaration answered
"no idea" and was listed as unverified and left alone - the safe direction
for an unknown occurrence, and exactly wrong for this one.

The pairing now comes from the sources, where it is decidable: the same
parameter, at the same place in the list, in the routine's other header -
a wrapped parameter list included, and for an overloaded routine only the
declaration that really carries that parameter at that place. Both halves
of the rename reach it, so it no longer matters whether the cursor is in
the body, on the implementation header or on the declaration.

And starting the rename ON the parameter in the class declaration works at
all now: DelphiLSP answers nothing there, the caret line was not recognised
as declaring anything, and the rename refused after waiting for an answer
that cannot come.

---

## 2.6.0 - 2026-10-20

### One menu entry for a move, and a dialog that settles the target

"Move to unit..." and "Move to new unit..." were two editor-menu entries
for the same refactoring, and the second one had no dialog at all: it asked
for a name in a text box and then either moved or came back with a message
box. They are one entry now, and its dialog carries the decision:

- **into an existing unit** - the project's other units, filterable, with
  the preview of the planned edits it always had;
- **into a new unit** - its name, suggested from the symbol
  (`TCustomerList` becomes `CustomerList`) and checked while it is typed: a
  name that cannot be a unit name, or one whose file is already there, says
  so instead of enabling **Move**.

What the new unit's own refusal needs - deciding whether the moved
declaration can live without the unit it came from, which would otherwise
be a circular unit reference - asks DelphiLSP, so it runs when **Move** is
pressed rather than on every keystroke, and a refusal keeps the dialog open
with its reason instead of closing it and showing a message box.

The shortcut (`Ctrl+Shift+M` by default) opens the same dialog, so both
targets are reachable from the keyboard. Nothing changed for the MCP tools:
`move_to_unit` and `move_to_new_unit` each name their target explicitly and
both stay.

### `lsp_restart` starts a session again - and says so only when it did

`lsp_restart` ends the DelphiLSP session and starts a new one, because the
`lsp_*` tools never cold-start one by themselves. The starting half went
through the path the IDE's own project-open notifier uses - and that one
debounces re-opens of the **same** project and honours the "prewarm on
project open" setting. So for the project that is already open it did
nothing at all, while the answer still reported `restarted: true`, because
the call had not raised. What was left was a plugin without a session:
every `lsp_*` tool and `find_references` refused until the IDE itself was
restarted.

The restart has its own path now: no debounce, no prewarm setting, and
`restarted` is true only when a start really began. A start that was
already running is not raced - the request is parked and runs when that one
has finished, and the answer says `queued`. Where nothing started at all,
`reason` names it: `start_again=false`, no project, no `.delphilsp.json`,
no source files, or the plugin is shutting down.

---

## 2.5.2 - 2026-10-20

### The answer stops offering a fix it does not have

With the DCU output complete the check reports no "LSP reads a DCU"
finding at all - and its answer still ended with "a finding can be fixed
from here: apply=true with its id moves the .dcu aside". That sentence was
a constant, and since 2.5.0 it is wrong in the other direction as well:
only a `.dcu` that is older than its source **and** whose source the
compiler could use instead has that cure; for every other finding of that
kind the cure is a build, which is what the rows say and what `apply`
answers when they are named.

The tail is derived from the findings now - it says how many carry that
cure, which finding has it, and that the others name their own; and with
none of them it says nothing about a fix.

---

## 2.5.1 - 2026-10-20

### What the first live run of the new DCU check reported

The 2.5.0 rules held on the project that was in the reported state - 108
"move this .dcu aside" findings became 6, and after the build the finding
asks for, 1. That last one was a defect: the check counted the project's
own `.dpk` as a unit that should have a `.dcu`, so it reported the output
directory as incomplete by exactly one, for a file that can never satisfy
it - while the status row, which counts the configuration's own unit list,
said the directory matches.

Measured over three projects of this repository (a package and two
programs, four output directories): **no `.dcu` is ever named after the
`.dpk` or the `.dpr`** - that file produces the `.bpl` or the `.exe`. Only
a `.pas` can be missing one now, which is also what the check's own source
map has always done. And the missing unit is named as its source spells it,
not as the lower-cased lookup key the answer printed.

---

## 2.5.0 - 2026-10-20

### What really decides a cross-unit "go to definition"

Eight states on a live session, one variable changed per step, the same
probe every time - go to definition on a symbol declared in another unit of
the same project:

| the project's DCU output | the declaring unit came from | answer |
|---|---|---|
| complete | that directory | the source position |
| complete, built WITHOUT debug information | that directory | the source position |
| that one `.dcu` moved to a search-path directory | there | the source position |
| ...replaced by the Release build's `.dcu` | a Release artefact | the source position |
| ...only the installed package's `.dcp` left | the `.dcp` | the source position |
| one four-day-old `.dcu` among fresh ones | that directory | the source position |
| **one unit's `.dcu` missing from it** | another build | **nothing** |
| ...and no other provider at all | nowhere | **nothing** |

So a unit the LSP loads from a `.dcu` *does* come back with its source
position - which makes two things from 2.4.x wrong, and this release
corrects them:

- **The claim.** "A unit it loads from a `.dcu` has no source position" was
  the sentence in the status window, in the check's hint and in the
  empty-answer note of every `lsp_*` tool. Six of the eight states above
  refute it. What fails is a DCU output directory that does not **match**
  the sources: the units that are there come from one build, the missing one
  has to come from another, and then the compiler resolves it without a
  position (`Kibitz definition found in file:///(-1:0)` in the session log).
  Putting the single file back made the same query answer again.
- **The cure.** The check offered to move every one of those `.dcu` files
  aside - 108 rows on its own repository - and that is how you *create* the
  broken state. It now reports only what does not match: an **incomplete**
  directory (one row, with the first missing units named and a build as the
  cure) and a `.dcu` that is **older than its own source** (one row each).
  Moving a file aside survives only where the compiler could use the source
  instead, which is the one documented case it was built for: a project
  whose units are on its search path, where a stale `.dcu` really does
  shadow them.

### Smaller things

- The status row says `N .dcu for M unit(s)` in green when the directory
  matches the project and `INCOMPLETE - N .dcu for M unit(s)` in red when it
  does not. The unit count comes from the configuration's own `projectFiles`.
- `debug_consistency` with `apply` refuses a finding whose cure is a build
  instead of trying to move a directory aside, and says which cure it has.
- A `.dcu` is reported under the spelling of its source (`Unit1.dcu`, not
  `unit1.dcu`), and two compiler hints are gone from the build.

---

## 2.4.2 - 2026-10-20

### What the DCU finding may and may not claim

Measured against this repository with the session log on: with 108 `.dcu`
in the LSP's DCU output a definition ANSWERED, and after moving all 108
aside - directory empty, no `.dcu` on any search path, the project's own
source directory even added to it - the same query answered `null`, with
the agent log saying `Kibitz definition found in file:///(-1:0)`. That line
therefore means "the compiler had no source position"; a `.dcu` is one
cause of it, not proof. One case IS documented for real (another session's
log: 60 units loaded as DCU, and removing them fixed it), so the finding
stays - as a **warning about a risk**, with what it depends on and what
proves it per case, instead of a problem that names a cause.

## 2.4.1 - 2026-10-20

### What the first live call of the new tools found

- **`lsp_restart` now restarts.** It ended the session and promised that the
  next request would start a fresh one - which is false for the `lsp_*`
  tools: they deliberately never cold-start, so they answered "the session
  is not running yet" instead. A new session is started right away now
  (`start_again=false` keeps the old behaviour, and then the answer says
  what that means).
- **The status row "DCU output of that configuration" said "none named"**
  while `debug_consistency` found 108 `.dcu` through the same config file.
  The row computed its value on every tenth tick only - which is right for
  the window, whose tick runs every second, and wrong for the snapshot
  `get_status` uses: that one ticks once per CALL, so nine answers out of
  ten came from nothing. It is looked up on the first call as well now,
  like the `.delphilsp.json` row above it.

## 2.4.0 - 2026-10-20

### When DelphiLSP reads a .dcu instead of your source

A session log finally named the cause of answers that had looked like a
plugin defect for weeks: the `.delphilsp.json` tells the compiler where to
put DCUs (`-NU`), and a `.dcu` of a project unit lying there is **read
instead of the source**. For every symbol of such a unit DelphiLSP then
reports a definition without a file - the log says `definition found in
file:///(-1:0)` - so go to definition, find references and rename come back
empty while hover still works. Measured: 103 DCUs made 60 project units
load that way, and they were OLDER than the sources and were used anyway,
so keeping them current is no answer. Only an empty directory is.

It is visible now and it can be fixed:

- The **status window** says it under DelphiLSP: the DCU output that
  configuration names, and whether it is empty ("good") or holds N `.dcu`
  the session may read instead of the sources (red). One directory listing
  every tenth tick.
- **Project checks > Debug consistency** - and the `debug_consistency`
  tool - report one finding per shadowing `.dcu`, with the source it hides
  and whether it is even older than that source. Those findings, and only
  those, can be fixed from there: `apply=true` with their ids **moves** the
  files into a dated subdirectory of their own folder (never deletes them),
  after which `lsp_restart` gets a session that reads the sources again.

Measured against this repository while writing it: 108 `.dcu` in exactly
the directory its own `-NU` names, all 108 shadowing a project source.

## 2.3.0 - 2026-10-20

### The project itself: open it, close it, add and remove files

`project_open` opens a project or a project group, `project_close` closes
the group and every open file (the IDE has no "close only the project"),
and `project_files` lists what the project carries and adds or removes
entries.

The guards are the point, not the calls. Both open and close REFUSE while
anything is unsaved and name the files, because the IDE would ask about
them - and a question nobody can answer blocks the call instead of
reaching a human; `save_modified=true` decides it up front. `project_files`
takes `apply` like every other writing tool: the project file is not an
editor buffer, so a change to it is not undoable with Ctrl+Z. Adding a
file does not create or open it, removing one does not delete it from
disk, and the `.dproj` is written unless `save=false`.

## 2.2.0 - 2026-10-20

### The settings, by name - permanently or for this IDE only

The plugin's options were reachable only through its page in Tools >
Options, which a Claude Code session cannot click. The new `settings` tool
lists all fifteen with their current value, their default, their range or
choices and what they do - and sets one by name. `scope` decides how long
it holds: `permanent` writes the registry (this IDE and every one started
later), `session` changes it for the RUNNING IDE only. There is no default
scope on purpose: a change that may outlive the IDE is not one to guess at.

"Session only" means it: the registry keeps the value it had, and a `Save`
triggered anywhere else - the rename dialog storing its scope, the uses
cleanup its keep list - writes that old value rather than the temporary
one. `Save` is driven by the same descriptor the tool lists, so a setting
can no longer be in one place and missing from the other (two hand-kept
lists are what made the legacy migration drop five values).

### `lsp_restart`

Closing and reopening a project does not restart the plugin's DelphiLSP
session, so a session that has gone wrong - typically because it loaded
`.dcu` files instead of sources - could only be fixed by restarting the
IDE. `lsp_restart` ends it (the verification session with it); the next
request that needs DelphiLSP starts a fresh one.

### An empty LSP answer, corrected

2.1.1 said that a unit the session HAS analysed cannot be a `.dcu`
problem. A session log then showed otherwise: hover answered at the very
position, and the symbol's DECLARING unit had been loaded from a stale
`.dcu`, so the compiler reported its definition without a file. Both
causes are named now, with the log line that tells them apart
(`definition found in file:///(-1:0)`).

## 2.1.1 - 2026-10-19

### An empty LSP answer names the right cause

When an `lsp_*` tool answered nothing, the note always blamed a precompiled
`.dcu` as the "usual cause" - and in the case a reviewing session actually
hit, `lsp_hover` ANSWERED at that very position and only the definition was
unresolved, so the hint pointed at the wrong place and never mentioned
`find_original_symbol`, which does answer there. The note is derived now:
when the session has analysed the unit, it says that this is about the
POSITION (the private/public overload pair of Delphi 13.1 RSS-5463 is the
known case) and names `find_original_symbol`; only for a unit it has
analysed nothing of does the `.dcu` paragraph and the log recipe appear.
Fixed with it, a regression of 2.0.6: the tool's own sentence and the
generic text both opened with "DelphiLSP returned nothing", so the note read
"DelphiLSP returned nothing for this position. DelphiLSP returned nothing.
If ...". The text is one pure rule with a test now.

## 2.1.0 - 2026-10-19

### A "guide" tool: what this server can do, in one call

A fresh Claude Code session sees the tool NAMES and the always-loaded
instructions - 946 characters, deliberately no catalogue, because every
session pays for them whether it calls a tool or not. What it could not get
anywhere was the overview: which tool for which job, and the three rules
that cost a round when you do not know them (the IDE buffer is the truth,
`apply=false` first, an id or token belongs to ONE answer).

`guide` answers exactly that as plain text, grouped by job and covering
every tool. It takes no arguments, changes nothing, and - unlike every other
tool here - it needs **no running IDE**: the bridge answers it itself, so a
session that starts before the IDE is up can read it. It costs nothing until
it is called, which is why it may be as long as it is useful (~2 500 tokens)
while the instructions stay short.

The guide cannot go stale unnoticed: a test holds it against the shipped
tool definitions in all three directions - every tool in exactly one
section, no section naming a tool that does not exist, and every name
really present in the prose that section shows. It found its first defect
immediately: the `lsp_*` section described the tools without naming them.

## 2.0.6 - 2026-10-19

### An answer carries no key twice

An empty `lsp_hover` answer had the key `"note"` TWICE: one place added the
freshness diagnosis, the next line added its own sentence. That is valid
JSON of which a parser keeps one pair - its choice - so one of the two
sentences was lost at random. The two sentences are ONE note now, and in the
`lsp_*` tools every note goes through a helper that REPLACES, so a second
one cannot become a second key. A sweep over the whole unit was the evidence
that `lsp_hover` was the only such place; the four tools whose note is
purely informational were converted with it, and they now add the reason
when their answer is empty - the hint `lsp_definition` and `lsp_hover`
already gave.

### Which unit need not be open

`find_original_symbol` named "a unit that is not open" as a case the `lsp_*`
tools cannot answer, while those tools say the unit need not be open - a
contradiction in wording, not in substance: the tools send the unit you ASK
ABOUT, and what can stay invisible to them is the unit a symbol is DECLARED
in. Both sentences name their unit now.

## 2.0.5 - 2026-10-19

### An apply says what it really did

`interface_guids` and `dfm_events` had a fixed note for `apply=true`, so an
apply whose ids matched nothing at all still answered "The declarations you
named carry a fresh GUID now" - measured live, with `unknownIds` naming the
id right next to it. Both tools derive the sentence from the outcomes now,
in one shared place: how many were done, how many failed, how many ids
matched no finding - and "NOTHING was changed" when that is the truth. They
also report `fixed` / `notFixed` as numbers, like the two project checks that
had it right.

## 2.0.4 - 2026-10-19

### A unit with no source is a finding, not a gap

Measured on the project of the report that produced the check's
`no_source_found` kind: the row said "the project lists a unit that is not
there", while the notes above it counted the same unit among those that
"could not be read" - one answer contradicting itself, and the half-answer
the kind was introduced to avoid. The two cases have their own sentence now:
a file that is there and unreadable was not checked, a unit with no file at
all is reported below as a finding (with the one place the check cannot look
named: a path only the compiler knows).

## 2.0.3 - 2026-10-19

A reviewing model was given the MCP server with nothing but the tool list and
asked whether it could use the tools from the descriptions alone. It could,
for almost everything - and the two gaps it named are fixed here. Nothing in
the IDE changes; this is about what an agent can know before it calls.

### The rules file of `semantic_replace` is described in the tool itself

The format of `<project root>\semantic-replace.json` was nowhere in the MCP
surface, so an agent could run existing rules but never write one. The tool
now carries the shape (`find`, `replace`, `uses` as an array, `declaredIn`,
the optional `localVar` block), what the match does and does not do (dotted
identifier paths, not regular expressions; case-insensitive; never inside a
comment or a string; a rule without `find` is dropped), and that the file is
plain JSON rather than a Delphi source.

### Every writing tool says what protects its `apply`

The shared `apply` text ended with "plus a token" - and only 9 of the 23
writing tools hand one out, so for the rest it was impossible to tell from
the outside whether an apply is protected against a file that moved on. Each
of them now names its own guard:

- **a token** (9 tools): the preview pins the files *and* the arguments.
- **it looks again** (8): `apply` re-runs the tool's own analysis on the
  current buffers, so a plan made for a state that is gone cannot be carried
  out.
- **the ids of a scan** (4): `apply` re-scans and acts on the `fix_ids` you
  name; an id names the PLACE, so an old one finds nothing rather than
  something else.
- **it compares** (2): `apply` reads the files again and refuses when they
  differ from what was analysed.

A contract test walks the shipped list and fails on a tool that promises a
token it has no parameter for, or that says "no token" without naming what it
does instead. That sweep found five more writing tools the report could not
see, because their `apply` text was written per tool instead of shared -
among them `convert_properties`, whose `apply` had no description at all.

### Every parameter says what it is

Six parameters were named in the review as undocumented; the sweep that
checks it found **46** of 219 - among them the `apply` of
`convert_properties`, which had no description at all. All of them carry one
now, written from the handler with the default it really uses: `find_unit`
`partial`/`max`, `rename_preview` `scope` (project, unit or method - there
is no "selected"), `include_open_units`/`include_used_units`,
`convert_properties` `direction`/`getter`/`setter`/`to_line`, `uses_cycles`
`unit`/`max`, `blame` `start_line`/`end_line`, `commit_info` `diff_file`,
`lsp_references` `include_declaration`, `lsp_completion` `prefix`/`max`,
`lsp_request` `method`/`params`/`timeout_ms`, and the rest.

### Three answers the descriptions did not give

- **How a column counts**: "1-based" does not say what happens to a tab or
  to a character outside ASCII. Every `column` and `end_column` says it now:
  characters of the line as stored, a tab counts as ONE, not as its width on
  screen.
- **Whether `lsp_*` needs an open unit**: it does not. Each of the eight
  tools says that it reads the file (editor buffer first, else disk), sends
  that text to the session and waits for its analysis - and that it cannot
  make DelphiLSP resolve a unit its own compile does not reach, where
  `find_original_symbol` is the fallback that asks the identifier index.
- **What `edit_method` moves**: the routines a class declares. A field or a
  property is never listed and never moves, so a method that uses one leaves
  it behind - which the answer already named, without the description ever
  saying so. (The record comment in the source claimed "property / field"
  too; it was wrong and is corrected.)

### An id that matches nothing is said out loud

`interface_guids` and `dfm_events` ignored a `fix_ids` entry that matched no
finding, while their note said the places you named are done - the same
defect the line-ending check had in 1.25.1, in the one answer a caller cannot
check. Both report `unknownIds` now.

### Downloads

The same three files as 2.0.1: the package for the 32-bit and the 64-bit IDE,
and the MCP bridge.

---

## 2.0.1 — 2026-10-17

Everything since 1.23.2 (versions 1.23.3 … 2.0.1, 37 commits). The major
number changes because of one behaviour change, at the end of this entry.

### Downloads

The compiled package is attached to this release, so a team can roll it out
without building anything (issue #48):

| file | for |
| --- | --- |
| `DelphiRefactoringLight370-Win32.bpl` | the 32-bit IDE (`bin\bds.exe`) |
| `DelphiRefactoringLight370-Win64.bpl` | the 64-bit IDE (`bin64\bds.exe`) |
| `RefactoringLightMcp.exe` | the MCP bridge for Claude Code (optional) |

Both packages are built Release for RAD Studio 13 (37.0). Load one through
*Component > Install Packages*, or replace the file your team already loads.
Installing from the sources with `install.cmd` stays the normal way: it also
registers the package, builds and registers the bridge, and works on machines
without a command-line compiler. The detailed `.map` files are not attached by
default — ask for them when an address from a crash log has to be resolved,
because that needs the map of exactly this build.

### New

**Declare as constant** — editor menu, `Ctrl+Alt+Shift+C`, MCP tool
`declare_constant`. Select a number or a string and declare it as a `const` or
a `resourcestring`: local, in the class, or at unit level, optionally replacing
every other occurrence in the routine or the unit. The dialog checks live — the
preview line either shows the declaration that would be written or says in red
why it cannot be, so there is no second code path that could disagree with the
apply. It also opens with nothing selected, to define a constant from scratch.
A value that names an identifier is refused: that name need not be in scope
where the declaration goes.

**Project check "Line endings"** — and a warning the moment the IDE *opens* a
file with LF-only or mixed line endings, with "correct now", "this session" or
"always". Delphi copes badly with mixed endings, and the open is the right
moment: nothing has been typed yet, so the file can simply be rewritten and
re-read. Form files, binaries and anything inside the RAD Studio installation
are never touched. Measured on a real project: 25 findings in 2000 files, one
of them genuinely mixed (1035 CRLF + 55 LF).

**Project check "File encoding"** — the default pair is the one that fixes a
real defect: a source that is valid UTF-8 but carries **no BOM** is read by the
compiler as ANSI, so every non-ASCII character silently becomes two (measured
with dcc32 37.0). Pure ASCII is never a finding — its bytes are the same in
every encoding — and form files are left alone, because the IDE writes a
non-ASCII character as `#nnnn` anyway (measured: 1368 of 1381 form files of a
real project are pure ASCII).

**Project check "Unused project units"** (issue #47) — units the project file
lists although nothing in the project names them any more. A unit counts as
used when any other unit uses it (units on the search path included) or when
the project body names one of its identifiers, which is how a form reached only
through `Application.CreateForm` is used. Two kinds: *unused*, and *unused, has
initialization* — the latter a hint, because such a unit is often in the project
exactly to register itself. Read-only: it never edits the project file. Measured
on a real project: 86 findings in 1822 units.

Four new MCP tools, 56 → **60**: `declare_constant`, `line_endings`,
`file_encoding`, `unused_units`.

### Extract interface

Four reports, all of them from real classes:

- a **wrapped parameter list** was cut at the `;` inside it, and the
  continuation line came back as a "field"; an **`&`-escaped name**
  (`property &String`) parsed as empty (#44);
- an **array property** lost its index list, and whether its accessor is a field
  or a method was decided by the name starting with `Get`/`Set` instead of by
  the class's own member list (#46);
- the interface unit no longer copies the source unit's **whole uses clause** —
  it takes only what the generated interface really needs, which is the point of
  extracting an interface in the first place;
- an **existing target unit** is extended now (the interface is added at the end
  of its type block, its uses clause topped up) instead of asking whether to
  overwrite the file.

And the command now says whether the class **can implement an interface at
all** — a `TObject` descendant provides no `IInterface`, so the extracted
interface would not compile — and offers to fix it right there: derive from
`TInterfacedObject`, or add the `IInterface` implementation to the class itself.
Neither is preselected: both change how the instance is freed.

### The MCP bridge replaces itself

Windows cannot overwrite a running program, so an install while Claude Code was
running used to leave that session on the old bridge for good. A bridge of
1.33.0 or newer notices **between two requests** that an install has moved it
aside, starts the installed exe on its own stdin/stdout and waits for it: the
session keeps talking to the same process it started, while the new code
answers. Aside copies of earlier installs are removed at the next start.

### Installing

A run of reports from machines with no command-line compiler, or where Delphi
was installed by a different account:

- the install set an environment variable named `CONFIG`, and **MSBuild reads
  every environment variable as a property**, so `$(Config)` became the path of
  the config file and the build died trying to create a directory from it;
- a `bds.exe` build that printed a **fatal error reported success**, because
  bds.exe exits 0 either way. The error file has the last word now, decided by
  the compiler code rather than the localized severity word;
- the **MCP bridge is built by the installer itself**, as one row in the same
  summary — including through the IDE on machines where msbuild is not
  available, where the bridge was simply never built before;
- the package registration is **suspended during a bds build**, so the IDE
  started for the build neither reports a missing BPL nor locks the file the
  linker is about to write;
- msbuild is pinned to toolset 4.0 (a machine whose default was 2.0 failed with
  MSB4036);
- when the common directory belongs to another account, the build output goes to
  `%LOCALAPPDATA%` instead of failing with MSB3191;
- the install window could not be closed: a dialog watcher outlived the install
  and kept the console alive. It ends by itself now, and only ever watches the
  IDE it started.

### Behaviour change (this is what makes it 2.0)

A write to an editor buffer **from a worker thread now raises** a named
exception instead of only being counted. ToolsAPI and the editor buffers are
main-thread only; breaking that rule does not fail, it corrupts a buffer now and
then — the worst way for a defect to behave. The flip had a condition written
down when the counter was introduced: one live round over the write paths in
which the counter stays at zero. That round ran before the flip.

### Fixes

- **Nested routines declared before a method's `begin` hid the method itself**
  from the enclosing-routine walk — which feeds declare-as-constant, extract
  variable, the rename scope "in current method" and the source resolution of
  find references and rename. A sweep over 344 files: 21,201 lines newly
  attributed to their routine, not one range changed.
- No check ever rewrites a file of the **RAD Studio installation** (an Indy
  source open in the editor was offered for conversion).
- The editor menu's refactorings are **two alphabetical blocks** now — "introduce
  something new" and "change what is there"; Remove with and Expand include
  files moved to the project-wide group they share a scope dialog with.
- **"Go to"** selects the identifier instead of marking from the start of the
  line (interface GUID check, DFM event check), and in Unused project units it
  points at the entry in the `.dpr` for a unit that has no file at all.
- A message about a write **says where the write went** — the editor buffer
  (undoable) or the disk. For a project-wide check most files are not open.
- Result windows: **Close really closes**, and the shared progress window paints
  its text before the scan starts instead of standing there empty.
- An MCP handler stuck in an LSP wait no longer makes the package unload leak
  and pin itself (**PR #45**).
- The option chooser measures its text instead of assuming a height — a long
  prompt was drawn behind the first radio button.

### Upgrading

Run `install.cmd` and restart RAD Studio, or load the attached `.bpl`. A running
Claude Code session picks up the new bridge by itself from 1.33.0 on; an older
one needs a new session.

Thanks to **nLeonardt95** for issues #44, #46, #47 and #48, and to
**Ian Branch** for PR #45.

---

## 1.23.2 — 2026-10-05

[Full notes](https://github.com/jaenicke/DelphiRefactoringLight/releases/tag/1.23.2)
— covers 1.11.3 … 1.23.2: 64 versions in 98 commits, and the DUnitX suite grew
from 176 to 351 tests on Win32 and Win64.

- **New feature "Edit methods"**: edit what a class declares — move members to
  another class (also in another unit), change the signature, set modifiers, for
  several members at once. The occurrences are verified with DelphiLSP *before*
  the edit, and afterwards a window lists what still needs hand work.
- **Every refactoring is reachable through the MCP bridge**, and every writing
  tool shows the change before it writes it.
- **An external code audit by Ian Branch** — 12 pull requests plus 7 area issues
  with 123 findings — implemented in full, including several findings where code
  could be lost or silently changed.
- **Find references and rename** work on a cold DelphiLSP session and on large
  projects without dropping occurrences.
- **The plugin reports its own failures**: the status window explains the LSP
  state in plain language and in colour, the main-thread rule is counted, and a
  tool answer that cannot be right is flagged as a defect.
- The interface GUID check fixes what it finds; a result row follows its line
  through your own edits; uses cleanup asks the form designer what it cannot see
  in the source.

---

## 1.11.2 — 2026-09-22

[Full notes](https://github.com/jaenicke/DelphiRefactoringLight/releases/tag/1.11.2)
— a small release with one important fix: **if you use the 64-bit IDE, please
update.**

- The 64-bit IDE could **freeze for about a minute and use 14 GB of memory**
  (#16, thanks @ijbranch). The identifier index cache was written with 8-byte
  numbers by the 64-bit build while the reader expects 4, so four bytes of a unit
  name were read as a count — and on Win64 that multi-gigabyte allocation
  *succeeds*, so the safety net never ran. Both IDEs now write identical cache
  files, every length is checked before memory is reserved, and loading is much
  faster (60 ms instead of 4 s for the complete RTL/VCL).
- **MCP bridge**: less context in every Claude Code session, the bridge carries
  the plugin's version, and the README explains `--scope user` vs `--scope local`.

---

## 1.11.0 — 2026-09-21

[Full notes](https://github.com/jaenicke/DelphiRefactoringLight/releases/tag/1.11.0)
— mostly about **find references and rename being right the first time**.

- **An aborted request no longer deletes a result** (#13, thanks @nLeonardt95):
  while a big project loads, DelphiLSP cancels requests after 10 s, and those
  cancellations were treated as "not a reference".
- Occurrences DelphiLSP does not answer for are **resolved from the sources**
  (qualifier → declared type → member), which also covers the private/public
  overload pair DelphiLSP stays silent about since Delphi 13.1 (RSS-5463).
- **Overloads are told apart** by argument count and, where the text shows them,
  argument types.
- A second, lightweight DelphiLSP session in "agent" mode does the verification
  (14.3 s → 6.5 s for 21 candidates, identical answers).
- **Closing the result window stops the search.**
- **No stack overflow on deep uses graphs** (#15, thanks @ijbranch).
- The 64-bit IDE's **MCP named pipe** works (Windows error 998, a misaligned
  buffer), and a broken registry value can no longer stop the plugin from loading.

---

## 1.7.0 — 2026-09-19 — first official release

[Full notes](https://github.com/jaenicke/DelphiRefactoringLight/releases/tag/1.7.0)
— a refactoring and navigation plugin for the Delphi IDE (RAD Studio 13, 32-bit
and 64-bit), built on DelphiLSP: wherever it matters, every occurrence is
verified by the language server instead of being matched as text.

- **Refactorings**: rename (project, unit, method or selected units, form files
  included), change signature across the whole method family, safe delete,
  extract method, extract variable, wrap in try..finally, convert properties,
  remove with, move to (new) unit, extract/extend interface, add IInterface
  support, align method signature, semantic replace, expand include files.
- **Navigation**: find references with the kind of each occurrence, find
  implementations, find unit references, find original symbol, find the unit for
  an identifier.
- **Code assistance**: live quick fixes (missing unit, "did you mean", broken
  uses entry, missing variable, interface methods, empty implementations, unused
  variables and private members, missing semicolon), code completion with
  generated event handlers and anonymous methods, and uses cleanup.

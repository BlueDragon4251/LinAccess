# Native DAO execution subset

The C++ runtime now carries object references and dispatches members to a
SQLite-backed Database/Recordset/Field implementation. This is actual execution
against the open LinAccess project, not procedure recognition. No original MDB
is written and no additional per-statement confirmation is introduced.

Supported and tested:

- Positional Sub/Function calls with and without `Call`, value-returning functions
  inside expressions, ByVal and ByRef parameters (including aliased arguments).
- `Set db = CurrentDb()` and `CurrentDb.OpenRecordset(...)`, database references,
  `Nothing`, `Is`, multiple Dim declarations and DAO-qualified variable types.
- Table dynasets (`dbOpenDynaset`) and read-only SELECT/snapshot sources
  (`dbOpenSnapshot`). Results are materialized, limited to 100,000 rows.
- `EOF`, `BOF`, `RecordCount`, `MoveFirst/Last/Next/Previous`, `Requery`, `Close`.
- `rs!Field`, `rs.Field`, `rs.Fields(name/index).Value`, Field.Name, NULL values.
- `Edit`, `AddNew`, `Update`, `CancelUpdate` and `Delete`, using bound SQL values.
  Table updates identify the actual SQLite rowid; insert buffers contain only
  explicitly assigned fields, so available SQLite defaults remain effective.
- `Do While ... Loop` and `For Each ... Next` over native enumerable objects,
  including nested numeric/enumeration loops and `Exit For`. Empty enumerations
  retain the prior control-variable value. Error-handler Resume restores loop state.
- DAO `Fields`, `Fields.Count`, `Fields.Item(name/index)` and enumeration of actual
  Field objects. Field.Value remains bound to the recordset edit buffer.
- Object method arguments without parentheses, including `Err.Raise 11`.
- `DoCmd.Quit` validates native Access documents and honors Unload cancellation
  before Qt application termination (DOCUMENT_LIFETIME_RUNTIME.md).
- Variant Empty versus Null, Null-aware Boolean logic, numeric bitwise And/Or/Not,
  comparison-before-Not precedence, CLng tie-to-even rounding and Long overflow,
  Null propagation for Len and explicit invalid-Null errors for CStr.
- Procedure-local `On Error Resume Next`, `On Error GoTo label/0`, `Resume`,
  `Resume Next`, `Resume label`, `Err.Number`,
  `Err.Description`, `Err.Source`, `Err.HelpFile`, `Err.HelpContext`, `Err.Clear`
  and `Err.Raise(Number, Source, Description, HelpFile, HelpContext)` with named
  and omitted optional arguments. Writable Err fields use native Long/String
  coercion; signed Long custom codes and the Long vbObjectError constant are
  preserved through nested native calls and event-function failures. Explicit
  Resume and Clear reset these fields. Omitted optional Raise fields retain
  their current Err values; omitted/empty descriptions use a generic diagnostic
  when no stored description exists. Help metadata does not launch Windows Help.
  Full Access project-name/default localized message catalogs, HRESULT mapping,
  handler-state equivalence and debugger behavior remain open under F051.
  Division-by-zero, Long overflow, invalid Null and unset object errors carry
  their explicit codes; other host errors currently use generic error 5.

## Real Kassa regression

`real_kassa_dao_event` uses the original `Tagesende oder Ende` form and original
`Form_Tagesende oder Ende` module from the hash-verified 192-object Bridge corpus.
A real Qt click on the control `SF Ende Kassa` invokes the complete unchanged
`SF_Ende_Kassa_Click` handler, opens its actual table in a separate SQLite copy,
adds/updates a record, closes the recordset and requests application exit. The
test verifies the new row and its assigned operator/time fields. Inputs are
synthetic test inputs; original source/fixture bytes remain unchanged.

Hidden controls are instantiated for VBA lookup but remain invisible. Spaces in
button control names map to underscores in VBA event procedure names, as required
by this original form. This is evidence for one actual handler, not for all 187
procedures or for complete operation of the Kassa application.

## Remaining limits

No complete VBA grammar, class system, scope/type enforcement, arrays,
module lifetimes, Optional/ParamArray arguments or full Variant coercion is provided.
Typed Dim defaults are initialized, but assignment does not yet enforce the
declared type. Date/Currency/Decimal and 64-bit integer fidelity need dedicated
representations. Numbers currently pass through doubles.

Top-level error labels, Resume/retry and nested error-number propagation are tested.
Jump targets inside structured blocks, complete error codes and debugger support
remain unsupported. SQL is still SQLite SQL; no
Jet/ACE compatibility is inferred from opening a recordset. Persistent QueryDef creation, general query parameters/dependencies (see QUERY_ADAPTER.md),
Multiple-database/custom Workspace transactions (see DAO_TRANSACTIONS_RUNTIME.md),
unrestricted join updates and general bookmark/clone semantics,
Filter/Sort, pessimistic locking, concurrency, ADO and default Field-value coercion
without `.Value` remain unsupported. Delete currently refreshes the recordset;
full DAO deleted-record/navigation semantics remain to be implemented.

Forms/Reports collections, full form event ordering, embedded subforms and report
execution are still incomplete. Windows COM/ActiveX/WinAPI are not implemented by
this adapter. Unsupported members throw rather than report success.

## Additional original keypad regression

Eleven original register-form buttons now invoke the unchanged KeyCapt(C) helper
with their original arguments and update the actual Gegeben Qt control. The form
parser recognizes typed binary-property headers (`UnknownProp = {…} Begin`), which
previously closed the Form stack early. All 47 forms now yield 879 controls and
86 command buttons (81 declared visible after the NotDefault correction), rather than the earlier 685 controls/43 buttons.

The syntax inventory checks every artifact hash and classifies all 187 procedures
from 32 VBA modules. Its JSON explicitly marks each entry executed=false and omits
raw diagnostics/literals. Syntax acceptance is never an execution or compatibility
claim. The inventory stays in the ignored build directory and is not packaged.

The For Each regression also executes a counting function against every one of
the 29 original Kassa tables and compares the result with imported schema columns.
This test uses synthetic VBA against real fixture structures, not an original
application procedure. Original For Each procedures still require their specific
Access collections and other unsupported syntax. Native enumeration materializes
an object-reference snapshot; COM enumerator mutation/lifetime behavior is not
claimed. Default members and a VBA Collection class remain open.

## QueryDef parameter collections

`QueryDef.Parameters` returns an actual native collection. Count, zero-based
Item (name or ordinal), bang lookup and For Each use the declared parameter
order. Legacy `Parameters(name)` and collection lookups share cached Parameter
objects; Name/Value access and binding execute against the actual QueryDef.
Missing entries report 3265 and Null indices report 94.

The collection reflects replacement SQL. Parameter handles from an earlier SQL
generation become invalid (3420), including when the new declaration reuses the
same name. Closing the QueryDef invalidates parameter Name/Value operations and
collection access. Tests verify identity, native VBA iteration, real SELECT
results, SQL replacement, stale references, empty collections and close errors.
The six original parameter declarations exercise collection count/order/identity;
five also execute positive filtered recordsets (QUERY_ORIGINS.md).

Complete Parameter Type/Attributes metadata, implicit parameter inference, full Access Refresh,
ADO collections and every default-member/coercion combination remain incomplete.

Cursor/clone/bookmark operations and the original generated form-search path
are implemented in a bounded native subset. Exact scope, typed tokens, validation,
original successes and the missing original control reference are recorded in
[DAO_CURSOR_RUNTIME.md](DAO_CURSOR_RUNTIME.md).

Project-scoped DBEngine/Workspace transactions, typed Workspace locals, native
SQL savepoints and rollback/cursor-generation evidence are documented in
DAO_TRANSACTIONS_RUNTIME.md. CurrentDb.Execute now uses the Database adapter
including positional dbFailOnError; unsupported transaction combinations fail
before pretending to provide complete Jet semantics.

## Native matrix batches

Recordset.GetRows with explicit positive NumRows now returns actual zero-based
field/record Variant matrices, checked typed values and Byte-array BLOB cells.
Normal VBA multidimensional indexing/bounds/ReDim and array-copy semantics apply.
The optional default, nonpositive counts and concurrent/deleted-row partial
batches remain explicit boundaries. Scope and execution evidence:
[DAO_GETROWS_RUNTIME.md](DAO_GETROWS_RUNTIME.md).


Native `Error expression` validates one expression before procedure effects and
uses the same actual Err propagation path and source line as Raise. Its native
instruction does not depend on a local variable named Err. Err exposes
its native ErrObject identity. Existing core cases cover handled signed custom
codes, a parenthesized number and refusal of a comma-list Error statement.
Unary plus/minus resolve supported scalar defaults and propagate Null instead
of converting it into numeric zero; exact wider numeric promotion remains open.
These changes refine existing F051/F041, without adding catalog points.


Native module Enum members now bind as immutable Long constants, with zero-based
automatic numbering, explicit supported integral constant expressions, aliases,
negative values and checked 32-bit overflow. Private/Public visibility is stored
in the actual native module state (omitted visibility currently uses Public).
The same ordered declarations feed compile-time defaults/bounds and runtime
module bindings; malformed/unclosed declarations and duplicate member names
are refused before procedure effects. Existing scalar Const behavior remains.

Unqualified and Enum-qualified constants resolve without a runtime Enum object;
existing local/instance roots retain lookup precedence. Qualified writes are
refused before body effects when they name a constant. Under F042, variables/
arrays/parameters declared As an Enum type, imported type libraries, complete
standard/class-module scope rules and Access validation remain open. Enum types
are not fabricated as runtime objects. No new catalog ID or CTest target.


Native GoSub/Return uses procedure-local identifier labels and a bounded LIFO
return stack (48 frames). It shares actual procedure locals; caller conditional,
For/For Each and With scopes stay alive. Return discards callee scopes and
continues immediately after the latest GoSub. GoTo inside a subroutine discards
only scopes above that caller's floor, retaining actual collection leases and
array-source guards. Return without GoSub raises 3; exhausted return stack
raises 28. Native calls do not enter or leave other procedures through GoSub.

Under F040/F051, label handlers snapshot the return stack with the real scopes.
A handler can make its own GoSub calls; Resume/Resume 0 and Resume Next restore
fault context, and Resume label abandons it. Obsolete snapshots are released.
Direct Return from a handler into the suspended fault GoSub is explicitly refused
with 3251 pending reference semantics; use Resume. On Error Resume Next remains
available. Scoped GoTo and numeric labels use the checked paths described below. Existing core execution covers nested GoSub in a live Collection
loop, inline If, numeric loops, GoTo/Return, retry through a label handler's own
GoSub, held mutation guards and actual lease release afterward.
Reference: https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/gosubreturn-statement


Native scoped GoTo retains active destination scopes and unwinds only exited
If/Select, For/For Each and With state. Labels may be defined inside blocks;
a destination must be in the same block or a lexical ancestor. Entering an
inactive/sibling block is refused before body effects. Subroutine caller floors
remain protected. GoSub/error/Resume targets remain top-level. Inline-wrapper labels are rebuilt from the merged plan, so
partners, duplicate detection and source mapping refer to the real procedure.
The transient scope-parent table uses one integer per instruction; cached plans
retain only existing source-only integer unwind fields and actual label strings.

Existing core execution verifies Continue-style For/For Each jumps, leaving
With/If, inline label binding, leaving enumeration and real mutation afterward.
The existing jump-into-uninitialized-nested-For rejection remains mandatory.
This refines existing F040; no new checklist or CTest entry.


Numeric line labels (0–65529), with or without a colon before a following
statement, use canonical numeric keys and the same scope checks as named labels.
GoTo, GoSub, label handlers and Resume targets accept them; leading zeroes do
not create different labels. On Error GoTo 0 still disables the handler and
Resume 0 still retries the failed instruction. Physical source diagnostics stay
separate from numeric labels; Erl/debugger equivalence is not claimed. The range
is documented in archived Microsoft KB Q111869 (Line Numbers Greater Than 65529
Not Supported): https://www.betaarchive.com/wiki/index.php/Microsoft_KB_Archive/111869

The existing real SQL clone/error-resume case also leaves With through GoTo:
the live clone blocks transactions during With and is released by the checked
branch unwind before the next transaction. Original data is not used.


## Computed native On branches (2026-11-04)

Under existing F040/F045, On expression GoTo and On expression GoSub now execute
through native jump/return machinery. Selectors evaluate once and Let-coerce to
Integer before range checks (banker rounding, Null/type/Integer-overflow errors).
Zero or a selector beyond the destination list falls through; a coerced value
outside 0-255 raises 5. All named/numeric destinations bind before execution,
including unselected entries. Missing/invalid destinations cannot run prior body
effects. Numeric labels retain canonical leading-zero handling.

Computed GoTo carries per-destination lexical unwind counts; selected ancestor
jumps release only exited condition/With/For scopes and real enumeration leases.
Computed GoSub shares the bounded native return stack, caller scope floor,
Return and handled Resume snapshots. Inline wrappers bind targets only after
merging into the final procedure. Existing inactive/sibling inbound-jump and
nested GoSub/error/Resume destination restrictions remain explicit. The source-
only LRU plan cost now includes destination vectors and label storage.

Existing core combines counted/fractional selectors, inline nested GoSubs,
resume/retry after selector conversion, fall-through, 5/6/94 errors, numeric
labels and real Collection lease release. Core/DAO 2/2 (1.94 s) passed before
changing the existing DAO clone escape to a computed GoTo; that change and full
validation follow. No new CTest target or fixed-catalog ID. Full parser/classes/
control flow/Access oracle parity remains open.

References: [On...GoSub/GoTo](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ongosub-ongoto-statements)
and Microsoft [MS-VBAL](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/),
computed branch runtime semantics (Integer Let coercion and range error 5).

Completion: desktop 48/48 (81.46 s), freshly rebuilt GUI-free core 1/1
(1.65 s), Debian payload/permissions/Build-ID/pinned SQLite and all four
original fixture hashes pass. The existing real DAO With/clone case now exits
through a computed GoTo and successfully starts its real transaction afterward.
This full run also covers the preceding native button mouse follow-up. Fixed
456 work entries and 48 CTest targets remain unchanged.


## Native Recordset.Type and local platform validation (2026-11-06)

Recordset.Type exposes the selected native dbOpenDynaset2/dbOpenSnapshot4 kind
as a readonly Integer. SQL-result readonly policy is separate from opening kind;
Database/QueryDef factories now carry the actual mode instead of reinterpreting
readonly as Snapshot. Clones retain that mode. Frozen form cursor adapters lack
proven DAO type and continue to refuse3251. Invalid arguments450, writes383,
closed handles3420; a real field named Type remains available through rs!Type.
Existing DAO execution1/1 (1.02 s), rebuilt current app/all-target relink, current
Debian payload/Build-ID/SQLite3.54.1 and four original hashes pass. GUI-free runtime
is unchanged from1/1 (1.77 s). Full table-type/default/locking/ADO/Access-oracle
semantics remain open under F054/F055. Original32-module inventory has zero dot-
Type spellings; no additional original business execution is claimed.
Reference: Microsoft Recordset.Type (DAO), readonly Integer, and
QueryDef.OpenRecordset (DAO) query/dynaset default; current documentation is not
an Access2003 execution oracle.

Independent immutable e2d64c9 source copies now pass full local Debian12/Qt6.4
48/48 (101.29 s) and Ubuntu24.04/Qt6.4 48/48 (93.65 s), including native preview/
VBA print and actual recipe PDF proof. Both .deb packages pass payload/Build-ID/
SQLite3.54.1 checks, actual installation/backend smoke and four original hashes.
These are local container results, not GitHub CI successes; account payment/
spending-limit rejection remains. The newer Recordset.Type increment has targeted
host evidence, not yet a new full platform-matrix claim.456/384/72 unchanged.


## Checked OpenRecordset mode arguments and latest verification (2026-11-06)

Database/QueryDef/TableDef.OpenRecordset now share checked native Long mode
conversion: round-to-even before selection, native omitted/Missing mode2,
explicit Empty0 refused, Null94, invalid text13 and unsupported modes3251.
Database/QueryDef arity errors are450. This removes Database's truncating cast,
QueryDef's inconsistent exact-Double comparison and TableDef's narrower Integer
conversion. Existing native supported modes remain2/4; table-type1, full Access
workspace defaults, options/locking/ADO and complete error priority remain open.
Existing DAO target1/1 (0.97 s), current app/DAO build, current .deb payload/
Build-ID/pinned SQLite3.54.1 and four original hashes pass. All three supplied
upload hashes also remain unchanged. No new target/checkbox/ID; F055/F122 open.

The preceding418719d runtime passed a fresh Debian13 full48/48 (94.15 s).
Debian12 and Ubuntu24.04 immutable418719d follow-ups rebuilt the actual app/DAO,
passed DAO1/1 (1.55 s /1.06 s), regenerated and installed their matching packages,
verified SQLite3.54.1 and all four original hashes. Their preceding e2d64c9 full
suites remain48/48 each; the final bounded mode-conversion increment above has
host-targeted evidence rather than an invented repeat of those full suites.
GitHub account CI remains blocked; local container results are distinguished.


## QueryDef.Fields without executing query bodies (2026-11-06)

Supported prepared SELECT definitions now expose native DAO.Fields/Field metadata:
Count, zero-based/name Item, enumeration, Name and OrdinalPosition, plus Type/Size
only where the existing native type proof establishes them. Repeated references
preserve identity while held. Preparation does not step rows or invoke native VBA
function bodies; the existing DAO regression checks the actual function-call
counter and unchanged input rows. Action/make-table definitions and ambiguous
field names are refused3251. Query field DefaultValue remains explicitly
unproven3251; unknown types/sizes and other metadata are not guessed.

Collections/fields hold their QueryDef owner but retain no live cursor. SQL
replacement, closure, main-schema changes and workspace rollback invalidate
held metadata3420. Fresh preparation also compares result names/types, rather
than caching UDF declarations forever. Unsupported dependency/context preparation
is still an explicit boundary; full Jet metadata/error precedence and a Windows
Access2003 oracle remain open under F055/F121/F122. No catalog ID or checkbox
changes:456 total,384 scoped confirmations,72 open full requirements.

Nachweis dieser QueryDef.Fields-Etappe: bestehendes DAO-Ziel1/1 (0,96 s), anschließend vollständige Debian13-Desktop-Suite48/48 (98,29 s). Aktuelles Debian-Paket/Build-ID/SQLite3.54.1 und vier Originalfixture-Hashes bestanden. Keine neue Distributionsmatrix/GitHub-CI behauptet.


## Native metadata binding and TableDefs.Refresh (2026-11-06)

QueryDef.Fields and Database.TableDefs now expose the checked optional Index
signature; TableDefs.Item exposes its required Index signature. Actual typed VBA
reads query fields using named arguments, enumerates DAO.Field objects and checks
Currency Type/Size without opening a rowset. TableDefs.Refresh reads the real
current catalog and prunes dead/invalid cached items while preserving held valid
item identity. It neither creates tables nor revives invalid TableDefs. Extra
Refresh arguments are450. The collection now retains/checks the original native
workspace before member access and enumeration; cross-thread access is refused
3251 before querying Qt SQL. Existing close/replacement guards apply. This does
not solve unobserved drop/recreate identity or full Access ordering/refresh.
Existing DAO target only; F055/F121 remain open,456/384/72 unchanged.

Metadatenanbindung: vorhandenes DAO-Ziel1/1 (0,99 s) einschließlich tatsächlichem typisiertem VBA, benannten Zugriffen, Refresh und fremdem Thread bestanden; aktuelles Paket/Build-ID/SQLite3.54.1 und vier Originalhashes bestanden. Die Vollsuite48/48 (98,29 s) gehört zum vorherigen a00eb29; kein neuer Vollsuite-/Matrixlauf für dieses kleine Inkrement behauptet.


## Parameter collection refresh and named lookup (2026-11-06)

QueryDef.Parameters accepts the checked optional Index signature and explicit
Missing returns the actual collection. Parameters.Item supports named Index.
Refresh validates the live QueryDef and its currently compiled declaration
collection; unchanged source preserves cached Parameter identity and assigned
values. A replaced owned SQL source still uses the existing refresh/generation
path, so prior Parameter handles remain invalid rather than being revived.
Closed QueryDef refresh is3420 and extra Refresh arguments450. No rows or
parameter expressions execute during Refresh. This bounded implementation does
not discover undeclared Access context parameters or claim full COM/Jet metadata
refresh behavior. Existing DAO regression executes named VBA lookups, assigns
values, refreshes, checks identity/value preservation, executes actual SQL and
checks replaced/closed definitions. F055/F121/F122 remain open;456/384/72 unchanged.

Parameterfortsetzung: bestehendes DAO-Ziel1/1 (1,09 s), aktuelle App und Debian-Paket/Build-ID/SQLite3.54.1/vier Originalhashes bestanden. Named Index/Refresh und Werterhalt durch echtes VBA geprüft; letzter Vollsuite-Lauf bleibt a00eb29 mit48/48 (98,29 s). Kein neuer Katalogpunkt, keine vollständige Parameter-/Jet-Parität.


## Physical TableDef.RecordCount (2026-11-06)

A live local TableDef now returns checked readonly Long RecordCount from an
actual bounded SELECT COUNT(*) over main.<quoted table>. No rows are loaded into
a Recordset and a same-named TEMP table cannot redirect the count. Empty local
tables return0; current transaction writes/rollback are observed on the actual
connection. Extra arguments raise450 and assignment383; workspace/thread/
closed-table guards apply before SQL. Overflow is6. Linked-table count -1 is not
implemented because this native catalog exposes local physical tables, not a
linked-table adapter. Unobserved drop/recreate identity remains open under F121.

Existing DAO cases cover typed VBA/Long identity, empty/populated counts,
readonly/arity, same-connection insert/rollback and TEMP shadow separation.
The original Kassa DAO case compares TableDef counts for all29 imported physical
tables with independent SQL counts and real snapshot RecordCount. Original
business code and fixture bytes are unchanged. Reference (API contract, not an
Access2003 execution oracle):
https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/tabledef-recordcount-property-dao
No new test target, catalog ID or checkbox;456/384/72 unchanged.

TableDef.RecordCount: DAO/originales Kassa-Ziel2/2 (53,71 s) bestanden, einschließlich unabhängiger Zählung aller29 Originaltabellen. Aktuelle App/Paket/Build-ID/SQLite3.54.1 und vier Originalfixture-Hashes bestanden. Bestehende unveränderte Syntaxinventur separat187/187 akzeptiert (1,12 s), keine Ausführungsaussage. Kein neuer Vollsuite-/Matrixlauf dieses Inkrements.456/384/72 unverändert.


## Bounded stored binary GetChunk (2026-11-06)

Recordset Field.GetChunk(Offset, Bytes), including named arguments, copies the
requested range of actual non-NULL native BLOB storage into an independent Byte()
Variant. Both arguments use checked Long conversion. Offset0 starts at the first
byte; a positive requested count exceeding the remaining bytes returns the actual
remaining bytes. Embedded0/255 bytes are retained; changing the returned array
does not change the stored field. The returned range is limited to16MiB. Existing
recordset/thread/transaction/current-record guards apply, and closure remains3420.

This deliberately supports stored browse-mode observations with an offset inside
nonempty data and a positive byte count. NULL/empty fields, offsets outside the
value, nonpositive counts, Edit/AddNew observations, Memo/encoding and unsupported
source types refuse3251 pending reference validation; their full Access result/
error precedence is not guessed. Wrong BLOB storage is13, arity450, Null numeric
arguments94 through existing checked conversion. This is copying from the native
loaded rowset, not streaming original MDB/OLE containers. AppendChunk, original
OLE/attachment extraction/roundtrip and full DAO binary semantics remain open.

Existing DAO binary cases verify named middle-byte extraction, first/tail ranges,
over-request truncation, isolated copied bytes, boundary/Null/arity/closed errors
and unchanged independent persisted SQL bytes. No new CTest target or catalog ID;
F016/F055/F121/F122 remain open and456/384/72 unchanged.
Reference: https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/field-getchunk-method-dao
This current public contract is not an Access2003 execution oracle.

Binär-GetChunk: bestehendes DAO-Ziel1/1 (1,23 s), aktuelle App/Paket/Build-ID/SQLite3.54.1 und vier Originalfixture-Hashes bestanden. Nur gespeicherte positive native Binärbereiche; AppendChunk/OLE/Memo/Null/Randsemantik bleiben offen. Letzte Vollsuite a00eb29:48/48 (98,29 s), nicht diesem Inkrement zuschreiben.456/384/72 unverändert.

Native binäre Field.AppendChunk-Fortsetzung implementiert: Byte()-Chunks im Edit/AddNew-Puffer, erster Chunk ersetzt, folgende hängen an; je Feld getrennt, 16MiB, Update/CancelUpdate/Session-Reset und geschützte Mischverwendung. Genauer begrenzter Umfang in docs/DAO_BINARY_FIELDS.md. F016/F055/F121/F122 bleiben offen,456/384/72 unverändert.

Binär-AppendChunk-Nachweis: finales bestehendes DAO-Ziel1/1 (1,38 s), danach vollständiger aktueller Debian13-Desktop48/48 (98,95 s), aktuelles Paket/Build-ID/SQLite3.54.1 und vier Originalhashes bestanden. Byte-Value-Zuweisung bleibt separat geprüft; Mischverwendungsfehler bewahren den Puffer. Kein neuer Test/Katalogpunkt.
Unveränderlicher629b3c9-Folgecheck: Debian12 DAO1/1 (1,49 s), Ubuntu24.04 DAO1/1 (1,27 s), jeweils aktuelle App/DAO neu gebaut, passende Pakete erzeugt/tatsächlich installiert, SQLite3.54.1 und vier Originalhashes bestanden. Diese629-Nachweise enthalten noch nicht die anschließenden TableDef.RecordCount-/Binärchunk-Inkremente; keine neue Vollmatrix/GitHub-CI behaupten. Letzte früheren vollständigen lokalen Distributionssuiten bleiben e2d64c9 mit48/48 je Plattform.456/384/72 unverändert; kein Gesamtabschluss.

Recordset.Field.Name prüft jetzt wie die übrigen Feldmetadaten die tatsächliche Besitzer-/Verbindungs-/Rollback-Lebensdauer. Der Name bleibt ohne aktuellen Datensatz am EOF lesbar, nach Close aber3420. Vorhandenes DAO-Ziel1/1 (1,05 s), aktuelles Paket/Build-ID/SQLite3.54.1 und vier Originalhashes bestanden. Letzte Vollsuite41b193c:48/48 (98,95 s), kein neuer Gesamtlauf für diese Lebensdauerkorrektur.456/384/72 unverändert.


## Checked Recordset.Fields lookup and native identity (2026-11-06)

Recordset.Fields and Fields.Item support checked named Index arguments. Omitted/
Missing optional Recordset.Fields returns the actual held collection; required
Item index omission remains450. Field lookup uses canonical actual result labels,
case-insensitive string names and checked Long indices (including Empty0 and
round-to-even). Null is94 and absent names/out-of-range indices3265. Duplicate
case-insensitive labels refuse3251 rather than selecting a first matching value.

Weak caches preserve collection/Field identity while held, including enumeration
and named/ordinal lookup, without a strong owner cycle. Each clone retains its
own wrapper identities. The collection still reflects the native owner's current
schema/data and uses the existing closed/rollback/thread guards; complete Jet
schema generation/metadata lifetime/error precedence remains open. Existing DAO
VBA/SQL cases check named invocation, canonical case, repeated identity, numeric
coercion/Null/missing names and refusal of a real duplicate-label SELECT.
F055/F121/F122 open;456/384/72 unchanged. No new CTest target.

Recordset.Fields-Fortsetzung: benannte/geprüfte Indizes, kanonische Ergebnisnamen, gehaltene Collection-/Field-Identität auch bei Enumeration, Null94/fehlend3265/Arity450 und explizite Doppelspalten-Verweigerung3251. Bestehendes DAO-Ziel1/1 (1,01 s), aktuelles Paket/Build-ID/SQLite3.54.1/vier Originalhashes bestanden; Details docs/DAO_RUNTIME.md. Kein neuer Vollsuite-Lauf dieses Inkrements.
Unveränderliche41b193c-Folgeläufe bestanden Debian12 DAO1/1 (1,61 s) und Ubuntu24.04 DAO1/1 (1,21 s), jeweils aktuelle App/Paket/Installation/SQLite3.54.1/vier Originalhashes. Diese Belege enthalten TableDef.RecordCount/GetChunk/AppendChunk, nicht die danach folgenden Field.Name-/Recordset.Fields-Inkremente. Letzte komplette Host-Suite41b193c:48/48 (98,95 s).456/384/72 unverändert; GitHub-CI weiter gesperrt.


## Generations across observed native DAO table DDL (2026-11-06)

Successful supported Database/QueryDef.Execute DDL and make-table operations now
compare actual main user-table catalogs before/after the statement. Appearance/
disappearance advances a monotonic native workspace table generation. The checked
compiler dbQDDL96 classification covers whitespace/comments without inferring
statement kind from a single literal space. DDL affected counts remain0.

TableDefs and direct-main-table Recordsets capture that generation; clones retain
it. Dropping/recreating the same name invalidates old TableDef/Field/Recordset
access3420 even when SQLite reuses identical SQL, root page and row IDs. Old staged
Update and Requery cannot write/rebind to the replacement table. Close remains
available for cleanup. Fresh lookups return new wrappers. Ordinary ALTER ADD
COLUMN and CREATE IF NOT EXISTS retain the table identity; failed CREATE does
not advance it. Rollback deliberately does not revive a wrapper whose observed
physical identity was removed; reacquire rather than resurrect it.

This is a native safety contract for observed own DAO actions, not Jet table
locking or exact Access error/lifetime equivalence. Unobserved external/raw SQL,
TEMP-only sources, full cross-connection/schema identity, linked tables and all
full F055/F121 contracts remain open. Query/frozen read-only results do not receive
a fabricated physical-table generation.

The existing DAO regression uses real SQLite DDL/data: identical recreated SQL/
root page/rowid, a staged old write, clone, fields and fresh lookup; independent
SQL proves the new value stays99 rather than the old pending777. It checks no-op/
failed DDL, supported ALTER and a QueryDef DROP rolled back through Workspace.
No new CTest target or catalog point. Current full desktop48/48 (89.70 s), matching
app/package/Build-ID/SQLite3.54.1 and four original hashes pass. This full suite also
covers the preceding copies and selected-record printing increments, including
original recipe PDF output. GUI-free source is unchanged from the e837 core1/1
(2.20 s); latest earlier e837 local Debian12/Ubuntu24.04 follow-ups remain2/2 each,
not a new platform claim for this DDL increment.456/384/72 unchanged.

DAO-Katalog-Count liefert nun für Parameters/QueryDefs/TableDefs/Workspaces/Databases nach öffentlicher statisch geprüfter PIA-Int16-Signatur200006 einen kontrollierten VBA Integer, keine generischen Double/Long. Echtes VBA VarType/NativeSubtype geprüft; Ziel1/1 (1,06 s), aktuelle App/Paket/Build-ID/SQLite/vier Originalhashes bestanden. Details/PIA-Hashes docs/DAO_COUNTS_RUNTIME.md; keine COM-Ausführung/Access2003-Oraclebehauptung. Letzte Vollsuite6cd40d1:48/48 (91,47 s).456/384/72 unverändert.

DAO.Relations: lesender tatsächlicher Importkatalog mit Name/Table/ForeignTable/Attributes und geordneten Fields.Name/ForeignName; Integer Count, benannte Indexargumente, echte VBA-Typen/TypeOf/Enumeration, gehaltene Identität und kontrollierte Invalidierung. Erzwungene Beziehungen werden mit allen tatsächlichen Main-Fremdschlüsseln und CASCADE-Aktionen abgeglichen; unbekannte Schlüssel/uneindeutige Metadaten verweigern3251 statt Teilkatalog. Bestehende Ziele2/2 (11,87 s), zusätzlich neue Kassa-Uploadkopie mit acht Originaldefinitionen/acht Feldpaaren bestanden. Details docs/DAO_RELATIONS_RUNTIME.md; Append/Delete/Indexes/Linked und vollständige Jet-/Windows-Parität bleiben offen.456/384/72 unverändert, kein neuer Testkatalogpunkt.

DAO-Single-Werte: bestätigte physische Felder mit DAO-Typ6 liefern nun bei Value/Bang/Clone und im Edit/AddNew-Puffer echte Single-Werte; Schreiben verengt vor Puffermutation und persistiert binary32-Wert, Null/Empty und explizite Konvertierungsfehler bleiben geprüft. Echte technische Jet4-Float-Referenz mit unabhängig zurückgelesenen Werten, tatsächlicher Import/Metadaten/Update/Requery/Quellhash und VBA VarType/CSng im bestehenden Ziel2/2 (1,94 s) bestanden. Keine automatische Query-/Formularlineage und keine verlustfreie allgemeine Single-Importbehauptung: MDBTools1.0.0 %.8g kann einzelne Bitmuster verändern, belegtes Gegenbeispiel in docs/DAO_SINGLE_FIELDS.md. F014/F041/F055/F105/F122 bleiben offen,456/384/72 unverändert. Letzte Vollsuite4548ce7:48/48 (89,51 s), nicht diesem Typinkrement zuschreiben.

DAO.Indexes: lesender originaler Indexkatalog mit nativen Typen/TypeOf, Integer Count/Item/named Index/Refresh/Enumeration, echten Namen und Boolean Primary/Unique/Required/IgnoreNulls sowie geordneten Fields.Name/Long Attributes (dbDescending). Jeder Zugriff vergleicht den vollständigen tatsächlichen Main-Indexkatalog, Primärschlüssel/Rowid-Alias, Unique, Felder/Richtungen und BINARY-Collation. Fehlende Quellen, logische kind2/IgnoreNulls/unbekannte oder zusätzliche native Indizes verweigern3251 ohne Teilkatalog. Gehaltene Definitionen/Fields invalidieren kontrolliert nach Schema/Metadaten/Rollback, TEMP bleibt wirkungslos. Bestehende Ziele3/3 (11,69 s), zusätzlich neue Kassa-Kopie mit20 Primär-/48 anderen DAO-Indexidentitäten, aktuelle App/Paket/Build-IDs/Helfer/SQLite3.54.1/vier Originalfixture-/drei Uploadhashes bestanden. Details docs/DAO_INDEXES_RUNTIME.md. Keine Mutation/Foreign/Clustered/DistinctCount/Windows-Parität;456/384/72 unverändert. Letzte Vollsuite bleibt74d75c7:48/48 (85,91 s).

Unveränderliche74d75c7-Folgeprüfung abgeschlossen: Debian12/GCC12/Qt6.4 und Ubuntu24.04/GCC13/Qt6.4 jeweils5/5 gezielte Ziele (30,64 s /27,39 s), neues mdbtools-dev/pkg-config, Paketinstallation, Backend3.54.1, Originalhashes und tatsächlich installierter Helfer mit originalen Jet-Namen/Richtungen unter MDBTools1.0.0 bestanden. Diese Snapshots enthalten die Metadaten-Grundlage, noch nicht die folgende DAO.Indexes-Anbindung; keine GitHub-CI- oder Vollsuitebehauptung für die Matrix.

Exakter Single-Import: realer MDB_FLOAT-Rohwertzugriff im vorhandenen lesenden Helfer (--single-values), IEEE754-Bitmuster statt verlustbehafteter %.8g-Speicherung. Source-SHA256 vor/nach Scan und atomarem Import, echte SINGLE-Spalten/REAL-Affinität, CSV-Zeilen/NULL/8g-Abgleich,1M-Zellen/16MiB-Grenze. Rohwerte bleiben außerhalb des angezeigten SQL-Schemas. Gegenfallbits509022793, minimale Subnormale, maximaler endlicher Single, Brüche/+0/NULL nach unabhängiger Jackcess-Jet-Erzeugung im tatsächlichen Gesamt-/Teilimport und DAO bitgenau nachgewiesen. NaN/Infinity/negatives Null oder inkonsistente CSV-Daten verweigern atomar. Bestehende relevante Ziele5/5 (27,76 s), finaler Affinitätsguard im Importziel1/1 (1,05 s); aktuelle App/Paket/Build-IDs/SQLite3.54.1/vier Originalfixture-/drei Uploadhashes und tatsächlich entpackter Helfer mit bekannten Originalbits/Quellhash bestanden. Details docs/SOURCE_SINGLE_PRECISION.md. Legacy-CSV, Double/Decimal/Currency, generische SQL-/Default-/Query-Semantik und Windows bleiben offen;456/384/72 unverändert. Letzte Vollsuite74d75c7:48/48 (85,91 s), neue Matrix noch nicht behaupten.

Appended Index.Fields now exposes the named Field.Properties Name and
Attributes (the preserved ascending/descending bit); Relation.Fields
exposes Name and ForeignName. These read-only properties retain the
existing index/relation catalog generation checks and cannot assign or
delete stored metadata. Unsupported property names, ordinals and full
collection enumeration remain explicit refusals. DAO does not support a
Field.OrdinalPosition property on either an Index or Relation: their
Fields collection still supports numbered item access and enumeration,
but this separate scalar property is no longer synthesized for them.

References: [DAO Field.Attributes](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/field-attributes-property-dao),
[Field.ForeignName](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/field-foreignname-property-dao),
[Field.OrdinalPosition](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/field-ordinalposition-property-dao).
The pinned Access 11 handoff regression independently compares the raw
original MDB schema and relationships with named metadata for all 68
original index fields and all eight original relationship field pairs.

Detached Index and Relation builders and their CreateField objects use
the same proven named Property facade. Name/flags or relation endpoints
and field names/attributes/foreign names are assignable through
Property.Value or indexed Properties assignment according to the
existing builder rules. A held Property reference follows its owner's
transition to a checked attached native catalog; the existing attached
write restrictions and owner lifetime errors still apply. The actual
VBA schema and relation creation regressions exercise physical catalog
creation and read back previously held named properties after append.

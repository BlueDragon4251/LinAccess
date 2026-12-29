# Native SQL calls into public VBA standard-module functions

Actual SQLite SELECT and UPDATE expressions can now call public functions from
archived VBA standard modules. The callback executes the same native C++ VBA
interpreter used by form handlers; it does not substitute predetermined values.
For example, a supported public `NativeScale(value As Long) As Long` body can be
used as `SELECT NativeScale(value) FROM inputs` or in an actual UPDATE assignment.
Current original-query coverage remains78/100; this extension is not claimed to
resolve the22 original dependency/context/column/join boundaries or supply an
Access result oracle.

## Binding and state

The checked main source archive supplies the latest entry per module name.
Private/Friend procedures and class modules are excluded from SQL registration.
Unqualified ASCII public function names up to128 characters are supported; ambiguous
names are refused rather than choosing a module. Public Sub procedures can be
resolved by native calls inside supported functions but are not registered as SQL
functions. Reserved native/sqlite names and existing SQLite functions are not
replaced. Module-qualified SQL names remain open. Static analysis only inventories
names; the native compiler/interpreter must actually accept and execute the body.

Callbacks use the existing per-connection standard-module state, preserving actual
module variables and scalar Static values across rows and query executions. A
fresh temporary host is created for each call; no Qt form host or persistent
QSqlDatabase is stored in callback registration. Weak driver/registry references,
SQLite-owned lifetime tokens, current native-handle equality and connection-thread
checks reject expired/reopened connections. Close/reopen resets the registered
module generation and shared state. Local arguments are copied SQL values; ByRef
changes to these temporaries do not become writes to the originating SQL field.

## Explicit first-stage scope

Arguments transport SQL NULL, finite numeric values and valid UTF-8 text including
embedded NULs. Integer values beyond exact Double transport are refused3251. The
native procedure binder applies supported declared types/defaults. Results support
Null, Boolean with True=-1, finite Number and valid String. Proven declared Currency
and Date results additionally use the bounded typed transport below. Empty, BLOB,
array/object/error results and Currency/Date carried by unproven Variant returns
remain refused3251. Complete Jet projection/argument-Variant metadata is not added.
This is not complete SQL/VBA type equivalence.

There is no GUI or DAO execution context inside the SQL host. Direct UI/database
host operations are refused. Existing non-null object and general array values in
the module/static/public-global state are also refused before body execution, so
an earlier form/DAO reference cannot silently enter this restricted call context.
Nothing slots and scalar state remain valid. Local native interpreter operations
retain their existing bounded behavior; these functions are not advertised as
pure. Registration has neither deterministic nor innocuous flags. Full reentrant
DAO, form context, COM/ActiveX, object/array state and class-instance calls remain
open. SQL binding and error precedence have no Windows Access2003 execution oracle.

## Source coherence and privacy

The registry checks source revisions and a per-connection SQL statement generation.
The native application owns the SQLite statement trace hook for this generation;
its callback ignores SQL text and statement contents and records no logs. Internal
source/state metadata reads do not advance the external statement generation.
Prepared queries therefore bind updated module bodies, including restoration after
ROLLBACK TO SAVEPOINT, without rescanning module bodies for every unchanged row.
Main/data/TEMP-schema revisions are checked; archive shadows are refused. Removed,
private or newly ambiguous definitions cannot keep executing a cached old body.
Other users of the same native SQLite trace hook, concurrent active source editing,
full transactional VBA-state semantics and large-project performance remain open.

Registration limits are256 latest modules,4096 public procedures,16 MiB encoded/
decoded source and60 SQL arguments. Failures emit generic native SQL error numbers,
not VBA source, arguments or private exception descriptions. Known native error
codes are propagated through the existing SQL error adapter, including3420;
complete custom Err.Raise mapping remains open. Sources stay in the private project
and runtime memory; packages contain neither modules nor fixture data.

## Verification

The existing DAO/QCoreApplication target executes actual SELECTs, a real UPDATE,
private-helper and cross-module calls, module counters, per-row Static progression,
Null/NUL text, Boolean and protected builtin abs behavior. It checks private/class
exclusion, GUI/Currency refusal, pre-existing DAO object-state refusal without body
effects, TEMP archive shadow detection, prepared source replacement, savepoint
rollback, ambiguity, removed definitions and fresh state after connection reopen.
No new CTest target or fixed-catalog item was added.

Production code full48/48 (87.35 s); additional actual UPDATE case in existing DAO
1/1 (0.74 s) passed afterward. Final targeted DAO/original-query2/2 (8.12 s), current
Debian/build-ID/SQLite3.54.1 and all four original fixture hashes pass. GUI-free core
runtime remains the unchanged fresh1/1 (1.66 s) from the string-mutation segment;
the SQL bridge itself is exercised by the Qt Core/SQL DAO target without Widgets.
F040/F068/F121 stay open; fixed catalog456/384/72 remains unchanged.


## Proven declared Currency and Date results

The registry now obtains source-only result declarations from the actual native
procedure compiler. Metadata inspection does not execute a function or acquire a
form host. Contextual query compilation uses supported declarations for its proven
projection types. Currency uses the existing checked CURRENCY_REAL carrier/range;
Date uses the existing canonical DATETIME adapter. Native Long projections retain
Long value/type proof. Boolean values normalize True=-1; complete DAO metadata for
all other scalar types, Single and arbitrary Variant results remains open.

Generated result guards compare each compiled return declaration against the live
module declaration. A retained prepared query whose function changes from Currency
to Double fails3251 rather than silently retaining obsolete Currency metadata;
restoring the declaration makes the prepared path usable again. Unknown Currency/
Date Variant returns are not guessed from observed values. SQL argument provenance,
all nested/compound/view/HAVING type propagation and complete Jet coercion semantics
remain open; proof applies to the adapter's supported projection/action shapes.

Existing typed INSERT/UPDATE expression paths receive the same function declaration
map and storage guards. Simple typed make-table sources now prepare output metadata
without executing their bodies, create real CURRENCY_REAL/DATETIME columns and copy
actual source rows inside the existing savepoint. Failure rolls back the new table.
Unproven output types stay untyped rather than being guessed from observed values.
Duplicate/empty typed output names and complex typed UNION/TOP/ranked/RIGHT JOIN
shapes are refused3251. Full Jet make-table metadata remain open. The
[archived Access 2003 SELECT INTO reference](https://documentation.help/MS-Office-Access-2003/dasqlselectinto.htm)
distinguishes inherited data type and field size from other field/table
properties. Do not copy source indexes, defaults, required flags or validation
rules to a make-table result merely because the source defines them. The
[Access 2003 make-table walkthrough](https://documentation.help/MS-Office-Access-2003/achowCreateNewTableResultsQueryMaketableQueryS.htm)
also excludes the original primary key. [DAO 3.60 Size](https://documentation.help/DAO360/daprosize.htm)
measures Text capacity in characters, fixed scalar storage in bytes, and
reports zero for Memo and Long Binary independently of their actual payload.
[FieldSize](https://documentation.help/DAO360/daprofieldsize.htm) is separate.

For a direct, unshadowed physical source field, a lexical projection witness
(including qualified names, aliases and a single wildcard) must agree with the
prepared SQLite column origin. Supported source field metadata then supplies
Short Text capacity, Memo, Byte, Integer, Long, Single, Double, Yes/No or
Long Binary types, with a matching storage type. The newly created table
has its own intrinsic type/capacity CHECKs and DAO_SELECT_INTO field metadata;
no source data values are used to infer type or length. The reader checks the
destination declaration and exact CHECK before accepting this metadata. A
new, empty index catalog records the destination’s independent index identity.
A flat two-table INNER or LEFT JOIN may also preserve independently proven
direct fields. Each original qualifier must resolve to one unshadowed physical
source (or an unqualified name must occur in only one source), and both the
prepared origin table and field must match. The same prepared SELECT is used
for insertion. This preserves separately named
capacities even when both tables have an identical source field name. Unmatched
LEFT JOIN cells are nullable, and derived expressions receive no field capacity
from their inputs. An owned or uniquely identified imported ordinary saved QueryDef over a single physical
table also supports explicit projections and aliases, or a single inner or
outer wildcard with an exactly verified physical expansion. The current catalog
SQL, installed TEMP view, original inner and outer field mappings, and prepared
physical origins must agree. The proof refuses stale or substituted view SQL;
Database.Execute and detached QueryDef.Execute refresh bounded named sources
before preparation (owned QueryDef.Execute already refreshes). Unrelated
physical make-tables do not rebuild saved views. An owned saved query may
itself project a flat two-physical-table INNER/LEFT JOIN or another verified
saved query (up to eight distinct catalog identities; imported ordinary
single-table QueryDefs can be leaves). Every link's live SQL and actual
physical field origins must match, even if a more distant source changes.
Derived fields, foreign views, ambiguous imported query artifacts, mixed or
unproved wildcard expansions, subqueries, compound sources and wildcard joins
do not acquire this field provenance.
For exact Decimal output, a joined or owned saved-source query additionally requires every output
column to be a proven direct field. Each Decimal source must have its own
checked precision/scale and exact physical constraint. Missing or computed
shape evidence refuses atomically, even for an empty result.
Proven owned native Currency REAL and canonical Date fields also preserve their
intrinsic storage checks and are included in complete native schema ownership.
Imported signed Currency ticks are never converted through REAL to grant
native schema ownership; unproven Date storage retains the existing fallback.
Other properties are not copied. After every result field's physical metadata and intrinsic
constraint is proved, a fully typed result with valid native identifiers is
registered as a new owned table with fresh nullable fields, empty default and
validation expressions, and empty-string-capable Text/Memo. Ordinary native
field design, index creation and typed data import can then operate on the
independent table. Mixed or unproved field outputs remain conservative rather
than acquiring invented field ownership. The source's field and index metadata
are never inherited. Expression-derived type/size, generated AutoNumber semantics,
complex sources, general native field design on these results and exact
Access 2003 comparison remain open.
Unaliased supported function projections use their original expression as the native
column label, keeping internal result-guard names out of the displayed field name.
This is not a claim of Windows Access's generated Expr1000 naming rules.

Actual DAO/query cases verify Currency units1000 and exact Currency addition3000,
Date value2024-02-29 12:34:56 with field type8, Currency field type5, Long field type4,
Boolean identity, metadata inspection without counter effects, typed INSERT,
stale-signature refusal/restoration, actual typed make-table rows and rollback on
a source-function failure.
Full48/48 (85.94 s), fresh GUI-free core1/1 (2.36 s); final label change afterward
passed targeted DAO/query/original-corpus3/3 (8.36 s). Updated Debian/build-ID/
SQLite3.54.1 and all four original hashes pass. Original corpus stays78/100;
no Windows result oracle, new target or catalog ID.456/384/72 unchanged.

Typed make-table milestone (2026-11-05): full current desktop48/48 passed
(87.98 s); Debian payload/build-ID/pinned SQLite3.54.1 and all four original
fixture hashes passed. GUI-free core runtime unchanged from fresh1/1 (2.36 s).
Original-query coverage remains78/100 without Access result oracle. No new
CTest target or catalog ID; fixed456/384/72. Native SQL scope: NATIVE_VBA_SQL.md.

## Native Jet alias collision guard

SQL adapter source aliases are now reserved alongside actual SQLite function
names. A standard module's public FV declaration, for example, cannot supply
Currency result proof to a source FV call rewritten to the native financial
adapter. The native SQL builtin keeps its execution and no unrelated module
declaration is used as metadata. Internal adapter suffix names are conservatively
reserved as well. This does not establish complete Access module/library name
priority; native calls inside a VBA module still use their existing resolver.

Actual SQL FV(0,2,-10) returns20 even when archived VBA declares FV As Currency;
the output is not falsely classified as Currency. Existing DAO/query/original
3/3 (7.79 s), updated Debian/build-ID/SQLite3.54.1/four hashes pass. GUI-free
runtime unchanged FileCopy1/1 (1.69 s), last broader full48/48 (87.98 s).
F040/F068 remain open; no added target or catalog ID,456/384/72 unchanged.


Native separately stored standard-module sources now enter the same guarded
registry and revision checks. The current source/editor/prepared-query evidence
and limits are documented in [NATIVE_STANDARD_MODULES_RUNTIME.md](NATIVE_STANDARD_MODULES_RUNTIME.md).
This adds native source storage, not a broader SQL execution host or Access oracle.

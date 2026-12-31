# Native DAO QueryDef.Type

Anonymous/native owned QueryDefs now expose read-only Type as an Integer. The
Access compiler records the source kind before backend rewriting: SELECT0,
DELETE32, UPDATE48, INSERT/append64, SELECT INTO/make-table80, CREATE/ALTER/DROP96,
and outer UNION128. Top-level token inspection excludes strings/quoted identifiers
and nested set operations. Declared PARAMETERS are consumed first. Joined UPDATE
explicitly keeps48 even though its backend uses a materialized SELECT/CTE; TOP
and make-table rewriting likewise retain the source kind. Current plan copies and
owned SQL refreshes carry this metadata with the actual compiled query.

This is native statement-kind metadata, not a complete syntax-validation engine
or original Jet QueryDef metadata reconstruction. Non-owned named/imported sources
are explicitly3251 because missing Connect/passthrough/crosstab/procedure metadata
must not be guessed from SELECT text. Empty/unclassified native sources3251;
Type assignment383. Existing QueryDef workspace/connection/thread/closed and
named-generation guards still apply. Native short DAO QueryDefTypeEnum constants
are defined, including unsupported kinds; exposing constants does not implement
passthrough, crosstab, ODBCDirect, compound or procedure execution.

The existing DAO case verifies PARAMETERS/literal/nested-UNION/outer-UNION/TOP and
joined-UPDATE classification, then actually creates, inserts, updates, selects,
makes a table, deletes, alters and drops temporary native tables through one
changing QueryDef. Result9 is independently read through a real Recordset. An
owned VBA call checks dbQSelect/Integer identity; imported metadata refusal and
read-only assignment are checked. No extra CTest target/catalog point.

Targeted core/DAO/query3/3 (2.25 s), fresh GUI-free1/1 (2.75 s), current Debian
package/build-ID/SQLite3.54.1 and four original fixture hashes passed. Last full
baseline48/48 (85.02 s), not rerun after this bounded extension. F068/F121 remain
open; fixed456/384/72 unchanged. No Windows Access2003 execution oracle.

References: [QueryDef.Type](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/querydef-type-property-dao),
[QueryDefTypeEnum](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/querydeftypeenum-enumeration-dao).

## Proven original Access 11 query metadata (30 December 2026)

The optional bridge DAO metadata sidecar now supplies Type for an imported
named QueryDef when the provenance is demonstrably intact. The query must
be a unique original source-only access-query-sql artifact, with its exact
canonical UTF-8 SQL bytes and a valid source database SHA-256. A unique
metadata-only access-dao-field-metadata sidecar must carry that same source
database hash, the expected format and records_executed=false. Its unique
matching query entry must have the exact canonical name, recognized DAO
integer type and SHA-256 of those same UTF-8 SQL bytes. The classification
is read from the recorded DAO metadata, not inferred from the backend SQL.
Duplicate entries, a missing/failed sidecar, differing database or SQL
hashes, invalid codes and metadata indicating query execution are refused.
An imported QueryDef whose temporary SQL changes cannot retain the
original Type.

A metadata-proven imported definition may expose Name, SQL and Type even if
its SQL cannot be compiled by LinAccess. The original compilation error is
retained and rethrown for execution or plan-dependent operations. This is
metadata inspection only; it does not add passthrough, crosstab or other
unsupported SQL execution. Native owned/anonymous classifications and
previous imported-without-provenance refusal remain unchanged.

Synthetic DAO tests check exact Integer SELECT and UPDATE metadata, genuine
SELECT execution, a metadata-proven crosstab refusal on OpenRecordset,
source-hash and SQL-hash mismatch, duplicate entry/sidecar, invalid type,
records_executed flag, read-only Type and temporary modified SQL refusal.
The original pinned Access 11 two-database handoff has 117 matched query
definitions in total: Keksrezepte 19 SELECT, Kassa 96 SELECT and 2 UPDATE.
The exact-handoff verifier checks both MDB/manifest and artifact hashes,
then reads every recorded Type in an independent disposable artifact-only
database. No source table is imported for this check and no original query
or VBA is executed; only safe counts are printed. Existing actual original
cash/article and report checks remain separate.

These 117 proven original metadata entries are not 117 successful query
executions. General original field/parameter metadata, source replacement
generation and complete Jet grammar remain open.

## Proven original QueryDef.Fields

The same exact database/SQL provenance now authorizes a nonempty complete
`metadata_only` Fields snapshot. Original order, names, DAO type, size and
SourceTable/SourceField come from the original DAO values, including explicit
zero sizes and empty origins for computed fields. Duplicate names, malformed
entries and partial/empty snapshots do not replace the existing supported
native field inference. A complete snapshot can expose Fields even when the
original SQL is not executable by the backend. It cannot authorize execution.
Changing/removing the evidence or changing SQL invalidates prior field
objects when the metadata contract changes; read-only field properties and
schema/rollback generation checks remain enforced.

The exact-source metadata test compares each field, independently of physical
source tables, recordsets or query execution: 553 fields from 63 Kassa queries
and four fields from one Keks query. The remaining empty snapshots are not
claimed as complete or substituted for the existing query inference. General
Parameter metadata, property collections, updateability, and complete SQL
execution remain separate requirements.

## Proven original QueryDef.Parameters

A complete nonempty original DAO parameter snapshot uses the same source
database and SQL hash checks. It exposes the original parameter names, order,
and read-only Integer Type even when the original SQL is not executable or
contains implicit form/control or unresolved external-field references.
Original metadata does not create an execution binding. A parameter's Value
can be used only when a compiled binding already exists with the same name
and DAO type (or the explicit existing generic Jet VALUE binding, whose
conversion is unchanged). Every compiled binding must be reconciled before the original
list takes precedence; missing or conflicting evidence retains the existing
compiled list and conversion behavior. Unbound Value reads and writes fail
explicitly with error 3251. Metadata changes invalidate incompatible held
Parameter objects; native SQL generation and closed-object checks remain.

The synthetic regression checks metadata-only inspection of unsupported SQL,
named/indexed enumeration, unbound Value refusal, an actual declared and
reconciled Text parameter executing a SELECT, a type mismatch retaining the
compiled binding and its value, duplicate metadata rejection, and stale
Parameter handles. The pinned original Access 11 handoff has 12 recorded
parameters from 11 Kassa query definitions, all Text, and no recorded Keks
parameters. The metadata-only test compares original ordered names/types and
checks that 11 actual implicit parameters remain unbound and the one explicit
VALUE parameter permits a synthetic assignment/read without executing its
original query.
The absence of a parameter snapshot is not evidence that a query has no
parameters. Full implicit binding and original SQL execution remain separate.

## Explicit direct original form-reference parameters

An imported SELECT with a single provenance-verified Text parameter and a
literal direct `Forms!form!control` (or `Formulare!…`) value reference can now
accept an explicit Parameter.Value for DAO OpenRecordset. The original SQL
and bridge artifacts are preserved. The compiler constructs an internal
parameterized SELECT from token-matched occurrences only, including repeated
explicitly named projections. It refuses property/nested references, SQL
literals masquerading as references, nested SELECT, date literals, action or
mixed declarations, generated-binding collisions and unnamed projections.
The ordinary unassigned query retains its existing live form resolver;
assigned values use a real Text binding, not SQL interpolation or resolver
mutation. Reopening with another value is independent of an earlier cursor;
recordset requery retains its own executed bound plan. Loss of provenance
refuses further execution with the stored override. Inherited query-chain
references and unresolved field parameters remain unbound.

The synthetic test exercises actual rows, resolver use before the assignment,
resolver isolation afterward, repeated use in an aliased projection, a second
nonmatching value, retained cursor requery, literal-only refusal and lost
metadata refusal. The exact Kassa diagnostic compares the original article
query with explicit EAN/GebEAN search values against independently bound
physical-row SQL, including GebOpt, without modifying original SQL or rows.
The exact handoff metadata now verifies six bindable parameters (five direct
form references and the previously proven explicit VALUE parameter) and six
still unbound. Actual EAN and GebEAN result sets, GebOpt and the article-row
digest passed the independent native comparison. Full implicit parameter
resolution and unsupported query chains remain open.

## Explicit form parameters inherited through a saved projection

A proven original QueryDef with one Text form-reference parameter may now
inherit an explicit bind through one saved SELECT dependency. The outer
syntax is limited to a qualified, duplicate-free list of fields from exactly
one named original SELECT (no WHERE, aliases, grouping, joins, wildcards or
nested dependency chain in the outer query). Both saved SQL artifacts must
have unique identities from the same source MDB and independent metadata
for the same parameter, outer field order and inner field names/types. Owned
or physical-table shadows, a self-reference, unknown/mismatching provenance
and unsupported inner direct-reference plans are refused. The assigned
parameter's identity also includes the dependency SQL hash; later evidence
changes cannot silently retarget an assignment.

At execution the existing direct Text bind is carried through a checked
internal SELECT wrapper over the inner plan. The actual prepared inner
columns and types must match the requested unique fields. The wrapper
preserves those proven types and explicit column order and does not change
either saved SQL source, install a temporary view, interpolate a value or
replace the normal unassigned resolver. Arbitrary query chains, other
parameter types, grouped outer queries and inherited unproven field
references remain open.

The synthetic test verifies actual projected rows, direct resolver isolation,
provenance removal and same-name physical-table shadow refusal. The exact
original article subquery compares both original EAN/GebEAN result sets
and four projected fields against the already independently verified parent
query, with both SQL sources and row digest intact. The original metadata
check includes the two additional one-layer inherited parameter identities;
it does not claim full execution of every inherited original query.

## Grouped inherited form-reference projections

The checked one-layer projection now also accepts a GROUP BY list only when
it repeats every projected qualified field, once and in the identical
order. The generated bound wrapper preserves that grouping; additional
predicates, missing/extra group fields, expressions or HAVING in the outer
query still refuse the explicit inherited binding. The same source/database,
parameter, field/type and dependency-identity checks remain in force.

The synthetic test has two equal underlying projected values and verifies
that the grouped original produces one record while the ordinary projection
produces two; a grouped subset is refused. The exact Kassa diagnostic also
checks the original cash-flow button parent and its grouped child, using
actual selected button numbers and a separately bound physical-table join
and group query. The original open-item EAN parent and its simple two-field
child are checked with actual open-item values, independent joined identifier
sets and preserved result multiplicity, rather than assuming a metadata-only
binding proves those queries execute. Nine of the twelve recorded original Kassa parameter identities now bind;
three unresolved field/compound dependencies still refuse Value. Two actual
button group sets and two actual open-item EAN sets passed the native
comparisons. Neither source SQL is rewritten on disk.

## Explicit unresolved qualified projection parameter

A single original Text parameter that names a genuinely missing qualified
column may now be explicitly assigned on a simple ungrouped SELECT from
one physical imported table. The original Access 11 DAO field and
parameter snapshot must match the saved SQL; every other field must agree
with the actual imported source's identity, field name, type and size.
The missing projected field must have no reported physical origin. The
internal SELECT substitutes only the assigned parameter, with the original
output label, in the same column order. It opens a read-only native cursor
and never renames or fabricates a physical column. No default parameter,
arbitrary unknown identifier, grouped query, query chain or writable
projection is enabled. Changed schema or missing evidence refuses a
previously assigned override.

The exact Kassa handoff supplies `qryArtikel` and the Text parameter
`tblArtikel.EANOP`, whereas the physical table has `OPEAN`, not `EANOP`.
The native regression compared all 5,786 source records and ten physical
columns, tested a synthetic Text (including Unicode and an apostrophe)
and a Null bind, independent cursor results, and rejected stale
parameter evidence when a physical EANOP column was added to the
disposable copy and then rolled back. The original pre-execution
QueryDef.Field Type 9, Size 115 and empty origins remain unchanged.
There is no Access 11 execution receipt proving the executed field's
type or updateability; this is a bounded native binding, not that claim.
The metadata-only test without a physical table still binds nine of the
twelve original parameters. The exact physical-table test demonstrates
one further explicitly bindable parameter separately.

## Explicit missing field through one original saved query

The previous missing-qualified-Text projection also supports one
nonparameterized original saved SELECT over a checked single physical
table. Both SQL sources must have the same imported database identity.
The inner DAO snapshot must explicitly record no parameters and exactly
the prepared physical column labels, types, sizes and origins. The
existing direct-projection/predicate parser validates the inner table;
this is solely a source-shape check and does not confer writeability.
Only one missing outer field is accepted, with the original bracketed
qualified Text parameter name and empty field origins. The generated
read-only wrapper uses the actual compiled inner SQL and preserves its
predicate and output types, not a mutable same-name temporary view.
A physical relation with the inner query's name invalidates the proof.

The exact original logout query `~sq_fufrm_qry_AbmeldeJournal` projects
`AnmeldeID`, absent from `qry_tblAbmeldeJournal`. Its exported parameter
`[qry_tblAbmeldeJournal].[AnmeldeID]` is Text. All 65 actual matching rows
were compared independently with the original physical logout predicate,
including the DateTime field and the five other original columns. The
synthetic Text and Null values remain independent of other open cursors,
original SQL and pre-execution Type 9/empty origin metadata are retained,
and a same-name physical shadow invalidates a held assignment. This does
not resolve the separate compound query with two parameters, infer a
physical AnmeldeID, or prove Access 11 executed result types.
The metadata-only tests still verify nine of twelve bindable parameter
identities; the two additional exact native projection cases require
their physical source and are tested separately.

## Compound original missing-field equality filter

The exact Access 2003 logout subform query with a declared VALUE parameter,
a single `DISTINCTROW *` derived direct saved projection, and a single
equality to its missing field now accepts both original parameters
independently. The raw Jet tokens must match this narrow shape, and the
same source/field/physical proof used by the one-layer missing projection
must succeed. The generated bound inner SELECT is filtered by the
original declared VALUE parameter, using an independent SQL binding.
No implicit parameter is filled from the declared one; both must be
explicitly assigned. The compiled single-source filter is read-only and
does not synthesize a physical AnmeldeID or edit either saved query.

The actual `~sq_cfrm_Arbeitszeiterfassung~sq_cufrm_qry_AbmeldeJournal`
test compared all 65 physical logout records, including dates, when
explicit synthetic Text parameters match. Supplying only either parameter
refuses execution, different Text and Null combinations produce no
matching rows, a previously opened cursor stays independent, and a
same-name physical shadow invalidates the missing binding without
changing the declared parameter. The original Access 11 pre-execution
field remains Type 9, Size 101 and empty origin. Nonmatching compound
token shapes are refused. This verifies the bounded native result,
not an Access 11 execution receipt, automatic linked-form parameter
resolution, every VALUE coercion or arbitrary DISTINCTROW semantics.
The Kassa metadata-only test remains nine of twelve bindable parameter
identities; all three formerly missing qualified parameter instances
are now explicitly bindable when the specific verified physical source
is present, with their actual native output comparisons separately tested.

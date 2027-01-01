# Native document filters

Table and saved-query datasheets have a real Filter dialog with Apply, Show all
records and Cancel. The applied predicate is scoped to the open document. The
same controller handles DoCmd.ApplyFilter and ShowAllRecords from native VBA and
macros. It does not save a runtime filter into the original MDB or imported
artifact.

ApplyFilter accepts optional FilterName and WhereCondition slots, including named
WhereCondition and omitted first slots. Direct physical table datasheets and
direct forms also accept checked same-table saved query names (see below).
Null arguments refuse94 and a missing
condition refuses5. VBA predicates are limited to32768 UTF-16 units; native macro
WhereCondition arguments use the documented256-character bound. Additional
clauses, subqueries, NUL and malformed Unicode are refused. The existing Jet
adapter compiles literals, LIKE and supported functions.

Editable/readonly table views filter their actual SQL table models. Editable
saved queries retain their proven original WHERE condition when a user filter is
applied or cleared. Active editors finish into the existing cache; unsaved drafts
refuse2501 before selecting a new result. There is no implicit SQL save or cache
discard. Failed SQL filtering restores the previous filter and current cell.

Readonly saved-query documents retain their actual source and supplied parameter
values. Filtering constructs a replacement native query model through the shared
query-plan filter compiler, then swaps it only after success and owner/project/
page checks. Failure retains the original result and selection. Clearing the
filter restores the source query result. Requery retains the applied predicate;
its existing parameter prompting behavior is unchanged. Filtering can reevaluate
source expressions; it is not an in-memory snapshot predicate.

Forms use their existing atomic Filter/FilterOn controller and record validation.
Reports accept ApplyFilter only in their actual bound Open event, before loading
records. ShowAllRecords remains a table/query/form operation. Event context is
scoped and restored after nested bindings. Project/query/output reentry, modal
contexts and closed/changed owners are checked, with no fabricated active form.

Named filters on broader query datasheets, navigation-form ControlName, sorting through saved filters,
persistence through object saving, all server filter rules, complete Access UI/
event/locale semantics and a Windows Access result oracle remain open. Existing
F080/F056/F052/F088/F087 requirements and the fixed456-point total are unchanged.

Existing GUI1/1 (8.62s) and layout1/1 (11.77s) pass. The GUI check exercises
actual table/cache/SQL values, LIKE/date predicates, dirty refusal, failed-filter
restoration, real dialog apply/clear/cancel, editable base filters, readonly
replacement and parameter reuse, both macro hosts, normal form validation and
named WhereCondition during an actual report Open binding. No new CTest target.

## Access 2003 named filters in direct table datasheets

ApplyFilter FilterName now uses the same verified same-table saved SELECT
predicate as the direct form runtime. Both named-only and combined
FilterName/WhereCondition calls use the original Jet criteria, not a
translated SQLite predicate. This applies to an actual active physical
table datasheet, with the original project, page and model identities
checked again after finishing active editors. Unsaved changes still
refuse without discarding the draft. The ordinary filter dialog and
ShowAllRecords use the same controller. A saved named macro follows the
same real table/form dispatch. See [NATIVE_FILTERS.md](NATIVE_FILTERS.md)
for accepted query grammar and Access 2003 documentation.

GUI regression cases cover qualified date criteria, named-only and
combined predicates, absent/partial/sorted/parameterized/action/unrelated
query refusals, unsaved draft refusal, named macro calls and restoration
of all rows without changing stored data. Editable and readonly query datasheets can additionally use the complete
physical-projection proof described below. No claim of complete Access 11 parity.

## Named filters on complete saved-query datasheets

An editable or read-only native saved query can use a named filter if its
actual original SQL is an unparameterized complete unaliased projection of
a single verified keyed physical table. Its catalog SQL must match the
open document's source, and the actual model's physical fields or
read-only result headers must match the projection. The original source
WHERE and order remain independent of the user filter; the named
condition and an optional caller WhereCondition intersect the original
query result. ShowAllRecords restores the original query, not the
unfiltered physical table.

The controller verifies the current saved SQL, model identity, physical
table, schema generation, base condition and named-query proof before
changing either an editable model or a materialized result. It checks
again after finishing active editors or executing the read-only
replacement, before replacing the result. Dirty drafts and a changed
catalog/source refuse without discarding the previous view. Partial,
aliased, parameterized, joined and other unproven projections still
refuse named filters. Existing explicit-criteria behavior is unchanged.

GUI checks exercise the actual editable original WHERE, broader named
selection, dirty draft and stale saved-query refusal, macro and
ShowAllRecords, read-only original WHERE/descending order, empty
intersection, retained result on stale query and Requery. Tests also
retain explicit-criteria filtering of partial and parameterized results
while named filters on those models refuse.

## Selection filters in native physical tables and read-only query results

Physical-table predicates now compile using the actual ordered main-table
fields and current checked model types. This avoids comparing a Currency
storage tick directly with an Access currency number, and uses the existing
typed Jet predicate compiler. Temporary shadows, changed field identities or
unsupported physical types cannot be silently assigned a predicate domain.
The old untyped comparison returned zero rows for two matching Currency
values; the new regression checks both ordinary values and adjacent exact
high-magnitude ticks, including a qualified field reference.

Records menu selection filtering and RunCommand 208 use one complete
visible stored field in a clean physical table or read-only query result.
The actual value, not its display format, supplies the literal. Multiple
cells and open cell editors are not guessed to be whole-field selections.
The existing filter controller combines active criteria, preserves query
read-only status, and never rewrites data. Apply/Remove Filter/Sort commands
93/144 retain the last runtime predicate; a physical table's native sort is
removed and can be reapplied together with its filter using the existing
checked read pipeline. This excludes editable-query projections, partial
text selections and the full Windows Access event/persistence oracle.

The checked whole-value selection lane also includes date/time values at
canonical second precision, Yes/No, exact Decimal, proven legacy Currency,
and finite Single/Double values that retain their native representation.
Filter Excluding Selection (Access 2003 acCmdFilterExcludingSelection, 277)
uses the typed not-equal predicate for a non-null selected value and Is Not
Null for a selected Null. A Null in a non-null comparison remains unknown,
not an empty string or zero. These are native SQL whole-field semantics;
partial text selection and exhaustive Windows 2003 UI parity remain open.

Read-only query criteria use the common lexical boundary (including the
existing prohibition of subqueries and multiple statements), then bind
against the actual query output. The former untyped SELECT-star preflight
rejected otherwise valid exact Decimal filters before this typed controller
could run. Both direct DoCmd.ApplyFilter and the selection menu now use
the actual typed query result. Form/report and named-filter preflight
boundaries are not claimed as expanded by this change.

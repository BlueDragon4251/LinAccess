# Native visual query and source designer

The existing SQL query editor now has an Entwurf action. Its actual Qt dialog
lists real project tables and fields from schema metadata. Output checkboxes,
aliases, field order, ascending/descending sort, per-field criteria and DISTINCT
compose a real native SELECT. Field up/down controls set projection/sort priority.
Hidden fields can filter/sort; DISTINCT requires sorted fields to be visible.
Criteria are predicate tails such as >=4, Like "A*", Is Null, Between 1 And 3 or an
IN literal list. Explicit numeric/string/date/Boolean literals can omit =. Native
predicate validation rejects extra SQL clauses/subqueries. The same existing SQL
compiler and execution path provide expression semantics; no alternate data engine
or invented records are introduced.

The preview prepares columns without stepping records or executing SQL/VBA value
callbacks. It never runs an action query. Applying transfers SQL to the existing
editor as one native text undo operation; only its explicit Run action executes the selected query type.
Cancel leaves editor text unchanged. Invalid/empty selections, duplicate output
names, malformed criteria or source changes disable Apply. Reload explicitly
rebuilds from the current source. No table is fabricated or chosen when no source
has been selected.

Saving an owned query records optional visual_query metadata with a SHA256 of
its exact SQL text and the design. It is reused only for matching text; manual SQL
changes remove stale visual metadata on save. Existing SQL in the bounded selection, left-deep join and grouping subset
over available tables and saved-query views can now be recovered into the grid. Unknown/advanced SQL remains in the SQL editor, with an explicit notice
that applying a new design replaces it; the visual dialog does not guess its structure. Project/generation entry guards reject design,
run and save for a closed/replaced project; full callback/window scheduling remains
outside this scope. Imported sources remain outside this
native-owned authoring path.

Scope includes physical tables or installed saved selection-query views, up to
eight ordered INNER/LEFT/RIGHT joins, fields/literal criteria/native supported functions,
AND/OR field groups, declared parameters, calculated scalar projections, grouped
aggregates, distinct and ordered output. General join syntax and arbitrary SQL round-trip parsing and the complete Access QBE/window/locale oracle remain open.
The native 255-field/64-character name and criteria/predicate bounds apply. The
SQL editor retains its broader existing capabilities. No full designer parity is
claimed; F067/F068/F080/F148 remain open, fixed catalog456/386/70 unchanged.

The existing document target drives the real nested dialogs: actual schema fields,
ordering/alias/filter/sort, disabled invalid input, Cancel, actual query execution
compared with independent SQL, save/restore and stale-metadata removal. An actual
SQLite callback counter proves preview/apply/restore do not execute row expressions;
Run then evaluates the real records. Technical fixture objects are cleaned up.
There is no new CTest ID, production demo data or Windows reference output.


Validation: application built. The existing SQL model target passed in the initial
bundle; the new GUI fixture caught a QJsonValueRef copy error during row movement.
Using a real value snapshot fixed that defect. Only the affected GUI target was
repeated afterwards:1/1 passed (14.73s). No new core/original/Windows/full-suite
or package proof is attributed to this frontend change.


## OR groups and declared parameters

Up to8 criteria groups are editable as Kriterium/ODER columns. Fields within a
nonempty group combine with AND; nonempty groups combine with OR. Empty groups
are ignored. Moving a field retains all its criteria. Add/remove group actions
change only the draft; existing SQL changes only on Apply. Old saved designs
without group metadata retain their original single criterion group.

The parameter dialog declares up to64 unique, quoted names with native Text,
Long, Integer, Byte, Single, Double, Currency, DateTime or YesNo types. It produces
an actual PARAMETERS header; criteria use bracketed parameter names. No parameter
response is persisted in visual metadata. The existing query Run/DAO binding path
prompts and converts values. Type/range/locale/Currency boundaries are those of
the existing native binder. Preview/Apply/restore remain schema-only, including
parameterized queries. Saving preserves group/parameter design metadata under
the existing exact-SQL hash rule.

The existing GUI fixture drives both parameter declarations and actual successive
input dialogs, compares the OR query against independent SQL and reopens the design
with its groups/parameters intact. Cancel and later manual SQL invalidation remain
covered. The existing GUI/SQL bundle passed2/2 (14.51s) without follow-up reruns.
No new CTest ID, core/original/Windows/full-suite or new package proof is claimed.
F067/F068/F080/F148 remain open; the fixed456 catalog is unchanged.

## Calculated fields

The draft now adds and removes actual calculated output rows. Each expression
requires an alias and supports the same output, sorting and AND/OR criteria as
physical fields. The emitted SQL contains the expression itself (parenthesized),
not a fabricated stored column. Expressions and row order survive saving and
reopening under the existing exact-SQL hash rule. Removing a row changes only the
draft, never a table column or its data. The255-row and4096-character limits apply.

Expressions use the native bounded scalar expression compiler: arithmetic, field
references and supported scalar functions. Aggregates, subqueries, unknown VBA/SQL
callbacks and live object/file/clock values are refused in this designer scope;
manual SQL remains available with its existing explicit runtime boundaries.
Repeating expressions for criteria/sorting must not introduce external side effects.
Preview/Apply/restoration remain metadata-only. This scalar-field stage adds no joins; grouping is described below.

Validation: existing GUI/SQL bundle2/2 passed (15.09s), application built.
The same GUI fixture compares calculated values and sorting against independent
SQL, reopens the saved expression and refuses a callback without invoking it.
No new CTest ID, Windows/original/full-suite or package proof is claimed.

## Grouping and aggregates

The Gruppierung dialog enables a totals query and assigns each physical or
calculated row one of Group By, Where, Count, Sum, Avg, Min, Max, Var or StDev.
Group By expressions form GROUP BY; aggregate rows project the actual aggregate
and their criteria form HAVING. Where rows must be hidden and unsorted and filter
input records through WHERE. Each clause combines its own nonempty criteria groups
with OR, and fields within each group with AND. WHERE and HAVING apply together;
this is not a single OR spanning input and aggregate predicates. Both clauses and
GROUP BY are visible in the generated SQL before Apply.

Sorting applies to the group expression or aggregate. Alias, parameters, row order
and grouping choices persist in the same visual metadata; disabling totals keeps
the choices in the draft. Native SQL/DAO aggregate type, Currency and unsupported
expression boundaries still apply. There is no alternate aggregation engine,
record calculation in the preview, new CTest ID or claimed Windows oracle result.

Validation: GUI/SQL2/2 passed (14.62s), application built. Schema extension
review found that newly hidden columns must not change an existing GROUP BY;
they now default to Where with no criterion. Only affected GUI1/1 was repeated
(14.36s), including reopening after an actual added/updated technical column.
Results of grouping, Count, Sum, WHERE and HAVING match independent SQL.

## Owned report sources

The native report editor exposes the same real visual query designer through
Datenquelle entwerfen. Applying replaces its SQL source as one text undo edit;
Cancel leaves it intact. The report stores optional visual_query metadata with
its exact SQL hash. Matching saved text restores the design; manual SQL changes
remove stale metadata on save. The existing native report layout/preview/PDF path
uses this generated SELECT, with its existing32-column and formatting bounds.

Report sources currently have no parameter prompting/binding, so this entry hides
the parameter declaration dialog and refuses persisted parameter declarations.
It does not save responses or guess values. Query editor parameter support is
unchanged. Previewing the design and saving the report definition prepare only;
explicit report/query execution reads rows. A project identity/generation guard
also covers report source editing, definition generation, saving and output.
Full report rendering/event/pagination parity and the Windows oracle remain open.

Validation: application built; existing GUI/SQL2/2 passed (15.31s). The GUI
fixture authors and saves a report source, verifies undo/redo and Cancel, reopens
its saved design and invalidates metadata after manual SQL. A callback counter
proves no values execute during design or save; explicit execution returns the
actual expected records. No new Windows/original/full-suite/package proof.

## Saved selection-query sources

The source list includes actual physical tables and installed read-only saved-query
views, excluding internal project/SQLite objects. Existing native dependency-view
installation runs before opening the designer; field discovery still prepares
without stepping data. A design can select, calculate, filter, group and sort the
output fields of an existing supported saved selection query. The metadata keeps
that source's real name. Saved-query dependency, type-lineage and parameter-view
boundaries are unchanged: sources that cannot be installed as native views are
not guessed or populated with fallback records. Arbitrary SQL reverse parsing,
a full QBE/Access oracle remains outside this scope.

Validation: existing GUI/SQL2/2 passed (15.84s), application built. An enum
conversion build error was fixed before running the bundle. Actual nested query
results/filter/order and saved design restoration are covered; callback counts
prove metadata preparation does not execute row values. No new CTest ID or
Windows/original/full-suite/package proof.

## Joined sources

Quellen verknüpfen builds up to eight ordered INNER/LEFT/RIGHT joins across real
tables or installed saved selection-query views. Each new source joins an already
present source through explicit field comparisons. LEFT preserves previous-side rows
with actual Null values on unmatched new-side fields. The dialog previews the
actual parenthesized FROM clause; no records execute there. Removing the final
join also removes its draft field rows; calculated expressions that still refer
to a removed source must be corrected before Apply. Cancel changes nothing.

Fields carry their source separately from their displayed name, preventing
ambiguous duplicate physical names from being resolved to the wrong source.
Joined field labels show source.field; duplicate output names require explicit
aliases. Criteria, ordering, calculations, parameters, grouping and report source
reuse go through the existing native SQL compiler and execution semantics.

The draft preserves the ordered joins and source/field identities on reopening.
Source aliases permit source reuse as described below, with at most255 combined
source fields. Composite and non-equality comparisons are now supported as described below;
OR-connected join conditions remain outside this visual entry.
No Access SQL reverse parser or complete QBE/window/locale parity is claimed.

Validation: existing GUI/SQL2/2 passed (14.92s); application built. After
strict metadata/partial-row cleanup guards only GUI1/1 repeated (14.90s). The
fixture compares two-level LEFT results including Null against independent SQL,
reopens joins, removes dependent sources, changes to INNER, and rejects malformed
metadata. No new CTest ID or Windows/original/full-suite/package proof.

## Owned form sources

The native form designer also exposes Datenquelle entwerfen. It applies the
actual generated SELECT to the editable source selector; available bound fields
come from that query's prepared columns. Query forms retain their existing
read-only behavior and explicit non-parameter source boundary. This does not
claim editable joined/aggregate queries. Parameter declarations are hidden and
refused as for report sources. Physical/unbound form creation remains available.

The form persists optional visual_query metadata only for a matching exact source
hash. Manual source changes remove stale design metadata on save. Its existing
form-level undo/redo now snapshots and restores the source design together with
selected fields, layout, events and other authoring state. Canceling the nested
designer leaves the source unchanged. Project identity/generation is checked for
source authoring, saving and history capture/restoration. The source selector has
a bounded preferred width so long SQL does not force an enormous designer width.

Validation: application built, existing GUI/SQL2/2 passed (15.47s). The fixture
verifies source/metadata undo/redo, saving/reopening/manual invalidation and opens
the actual generated query form with a real bound value and AllowEdits=False.
The callback counter distinguishes schema preparation from execution. No new
CTest ID, Windows/original/full-suite proof. The checked DEB at fe01e1d predates
this form integration; its Build-ID/payload/dependency checks and all seven
fixture/upload original hashes passed.

## Source aliases and self joins

Each newly joined source can now have an explicit alias. Reusing the same physical
table/view requires a distinct alias; all source identities are unique under the
existing native case folding. The main source retains its real name. Joins refer
to source identities, whereas metadata discovery always reads the underlying
actual table/view. Aliases are quoted, limited to64 characters and persisted with
the ordered join design. The left-side selector includes existing aliases and
shows their physical origin as a tooltip. The totals dialog qualifies source
identities too, so duplicate field names remain distinguishable.

This permits actual parent/child self joins and further joins from an alias,
including LEFT Null rows. Draft fields retain alias identity across reordering,
criteria, calculations, grouping, saving/restoring and removing a joined source.
Duplicate output labels still require output aliases independently of source
aliases. Eight joins and255 combined source fields remain the bounded scope;
multiple AND-connected comparison predicates are described below; OR-connected
join conditions remain outside this visual entry. No full Access designer or SQL reverse parsing parity is claimed.

Validation: application built; existing GUI/SQL2/2 passed (16.45s). An actual
parent/child LEFT self join matches independent SQL including unmatched Nulls.
An alias containing spaces persists/restores; alias metadata fields resolve from
the underlying source. Ambiguous aliasless reuse is refused without adding the
join. Preview does not execute rows. No new CTest ID or new original/Windows/
full-suite/package proof.


## Composite and directional joins

INNER/LEFT/RIGHT joins now accept1..16 AND-connected field comparisons with =,
<>, <, <=, > or >=. Comparisons can refer to any previously joined source/alias;
the other field always belongs to the newly joined actual table/view. RIGHT
preserves the new-side rows, with actual Null fields on unmatched earlier sources.
Native SQL type/coercion/updateability boundaries remain unchanged.

Vergleich vormerken retains a comparison and clears the current field pair for
another. The staged list and any complete current pair form the ON condition.
Partial pairs, invalid operators, missing fields, duplicate staging and excess
comparisons are refused. Changing the new physical source clears staged fields;
Neue Verknüpfung verwerfen discards only the unadded draft. OK refuses an
unadded source/condition draft. The existing FROM preview contains exactly the
added joins. Buttons share a compact row and labels wrap within the dialog.

The composite-join stage introduced version2; the current action stage writes
version3 and still reads versions1/2, including the
legacy single-equality join representation. Older designers that support only
version1 will not silently reinterpret version2 composite join metadata. Manual
SQL and its exact hash remain the authoritative stored query/source.

Validation: application built; existing GUI/SQL2/2 passed (15.54s), without a
follow-up rerun. Actual native executeAccessQueryPlan RIGHT results for compound
keys match an independent reversed LEFT query including Nulls. Restored INNER
metadata with <= also matches independent SQL. Earlier version1 designs, aliases,
query/form/report persistence and preview non-execution remain in the same target.
No new CTest ID or new original/Windows/full-suite/package proof.

## Native action-query authoring

Abfrageart offers selection, make-table, append, update and delete drafts. The
query/source SQL remains authoritative; applying the draft changes only editor
text. Metadata preparation never executes an action or reads its records. The
existing SQL editor Run uses the actual native DAO QueryDef/parameter/execution
path. No alternative DML or record-copy engine is introduced.

Make-table emits SELECT ... INTO with an explicit unused project table name;
existing targets are refused rather than overwritten. Append emits INSERT INTO
with an explicit one-to-one mapping from actual prepared output columns to real
existing target fields. Duplicate/missing mappings are refused. Omitted target
fields retain the native default/required/type/AutoNumber rules at execution.
Both derive from the current real selection, including its supported parameters,
criteria, calculations, grouping and joins. Native SELECT INTO metadata/precision
propagation boundaries remain those of the existing DAO engine.

Update/delete require a single physical project source without joins, totals,
DISTINCT or sorting. Update explicitly selects fields and bounded scalar SET
expressions (up to4096 characters), including declared parameter references.
Delete uses the actual criteria as WHERE. Both change the selected physical
source only on explicit Run; no affected-row count is invented during preview.
The source/output selection must remain valid for schema preparation. Joined or
saved-query updates and more general expressions retain their existing manual
SQL/DAO support boundaries; this is not full Access updateability.

The action mode, target/mapping or update expressions persist under the exact-SQL
hash. The action stage introduced version3; the current TOP stage writes version4
and reads versions1/2/3/4. Older designers
will not silently reinterpret the new action format. Form/report source entries
remain selection-only and hide the action chooser as well as parameter declarations.
Saving and reopening action designs does not execute them. SQL text undo keeps
its existing behavior; complete visual/SQL reverse parsing remains outside scope.


Validation: the initial make-table/append GUI/SQL bundle passed2/2 (16.23s).
Their real source/target schema and records were unchanged during design/Apply;
actual editor Run created/copied the expected records and target defaults. Saved
modes, target and mappings restore without execution; duplicate mapping is refused.
After extending update/delete, only the affected GUI target was run. A Qt JSON
iterator build error was corrected. The failure initially attributed to update
was localized to delete preparation: DELETE * FROM was changed to native
DELETE FROM. Final GUI1/1 passed (15.79s), application built. The same fixture
executes a declared Long update parameter, checks only matching rows change,
reopens its expression metadata and executes a criterion-limited delete. These
are existing targets, not new CTest IDs. No new core/original/Windows/full-suite
or package proof is attributed to the actions.


## TOP selection

The TOP control selects a positive signed32-bit integer, or Alle Datensätze (0)
for no TOP clause. Ordered queries retain the native RANK tie semantics: TOP2 can
return three actual rows when the second value is tied. Unordered TOP retains the
existing native LIMIT behavior. Hidden rank columns are not user output fields.
Raw __la_top_ helper views are excluded from source/join/target choices; the
public saved query remains a normal selectable source.

TOP is currently selection-only in this visual entry; action mode cannot silently
ignore the limit. Action selection is disabled while TOP is set, and non-selection
metadata with TOP is refused. PERCENT, ordered DISTINCT and other existing native
TOP grammar/type/budget boundaries remain explicitly unsupported here. No larger
result materialization or Access oracle scope is claimed.

Saved designs write version4 with the exact integer top value; versions1/2/3/4
are read. Fractional, negative or out-of-range persisted values are refused rather
than silently clamped. Manual SQL changes retain the exact-hash invalidation rule.

Validation: application built; only existing affected GUI1/1 passed (16.14s).
Real editor Run includes boundary ties and removes the hidden column, compared
with independent SQL using the nth sort-value boundary. Saving/reopening, clearing
the limit to return all rows, helper-view exclusion, invalid metadata and callback
non-execution are covered. No new CTest ID or additional core/original/Windows/
full-suite/package proof.

## Bounded SQL-to-design recovery (Access 2003)

The actual query editor and the form/report source design dialogs can recover
the supported single physical table selection query when matching saved visual
metadata is absent. This follows the original Access 2003
[SQL/Design view workflow](https://documentation.help/MS-Office-Access-2003/acdecGetStartedWithAccess97.htm)
without pretending that arbitrary SQL can be represented by the native grid.

Recovery recognizes explicit fields with optional qualified names and aliases,
DISTINCT/DISTINCTROW, TOP including percentages, simple conjunctions of literal
comparisons, LIKE/NOT LIKE and IS [NOT] NULL, and representable ascending/
descending field sort priorities (including hidden criteria or sort fields).
Parentheses in simple conjunctions and around field/literal operands are
handled. Exact table/field identities come from real schema metadata.
The original and generated selections are prepared using the existing Access
compiler; their column names and types must agree. Neither preparation steps
through source rows.

Unsupported stars, table aliases, joins, aggregates, OR, repeated field
criteria, action queries, unrepresentable sorting and ambiguous alias references
are not silently approximated. Accepting an unchanged recovered design retains
the original SQL text, including formatting. An actual changed grid emits the
normal native visual selection SQL, and its visual metadata is tied to that
exact text by the existing hash.

The actual GUI tests open manually typed SQL, verify fields/criteria/sort,
preserve original text on unchanged Apply and Save, edit a condition, compare
actual Run results with independent SQL, and use that recovery in saved form
and report source dialogs. Negative cases preserve unsupported SQL on Cancel.

An additional read-only local audit on the pinned original Access 11 Kassa
handoff checked all 98 recovered query artifacts. The bounded reverse path
accepted 12; original versus generated execution on the isolated prepared
copy matched all 12 typed row multisets (161,915 rows total), with zero
unavailable or mismatched results. This does not resolve the other original
query definitions or claim general Access 2003 design-view parity.


### Existing joined SQL

Recovery also accepts a bounded left-deep tree of actual physical tables:
INNER, LEFT and RIGHT joins with explicit qualified field-to-field comparisons,
including complete AND-conjunctions and optional aliases on the joined sources.
The original tree order and join types are retained; only a comparison written
with the newly joined source on the left is direction-normalized. Unqualified
field names must resolve uniquely across every joined source.

Right-nested join trees, arbitrary expressions or OR in ON conditions,
ambiguous/self-conflicting sources and unsupported projections remain in SQL
view rather than being approximated. The genuine GUI test restores a nested
two-join query, verifies the joins in the existing source editor, preserves
unchanged SQL, changes a criterion and executes the actual restored selection.
Independent SQL checks also cover INNER/RIGHT and reversed non-equality
comparisons.

After this expansion the read-only pinned Access 11 Kassa audit accepted
13 of 98 original query artifacts. All 13 original/canonical typed row
multisets matched, totaling 161,930 rows. No unavailable or mismatched
result occurred; the remaining queries are not claimed as visual round trips.


### Existing totals and saved selection-query sources

The reverse adapter also resolves actual installed saved selection-query views
and restores explicit aggregate fields, GROUP BY, HAVING, and separate hidden
Where rows, following Access 2003
[totals query design](https://documentation.help/MS-Office-Access-2003/acdecCalculateSumAverageOtherTotalInQueryS.htm).
Available saved queries are installed through the existing prepare-only view
mechanism. One field can appear in the currently supported grid only once;
repeated uses in different total modes, calculated aggregate arguments,
COUNT(*), alternate grouping order that cannot be represented, and ambiguous
output-alias criteria are refused instead of approximated.

The actual design grid restores Group By, Sum, Count and Where modes, separate
before/after-aggregation conditions, and aggregate sorting. Tests recover
global and grouped totals, hidden grouping keys, and a real saved QueryDef
source with independent SQL comparison. They reopen the saved-source SQL in
the visual editor, inspect existing total options, retain exact unchanged
SQL, edit a HAVING condition and execute the resulting query.

The pinned original Access 11 Kassa audit now accepts 34 of 98 original query
artifacts. On the isolated read-only prepared copy, 31 original/generated typed
row multisets match (176,357 rows in total). The other three both fail with
the same DAO error 3061 when no missing parameter values are supplied.
Neither originating nor reconstructed executions differ in availability or
result multiplicities. These three are not counted as working original
query executions. No arbitrary SQL reverse-parsing parity is claimed.

### Alternative criteria recovered from SQL

An existing selection can also recover up to eight explicit OR groups of
AND-connected literal predicates, including BETWEEN bounds and IN lists.
A field may have a separate comparison in each alternative; empty cells
remain empty. The reverse parser keeps AND/OR precedence and parenthesized
groups, without distributing nested disjunctions or rewriting a repeated
field within one conjunction. A subquery inside IN, nonliteral range
bounds, and simultaneous alternative WHERE/HAVING clauses remain in SQL
view rather than being approximated.

The actual design test recovers three alternative groups, checks the
literal lists, range and empty cells, retains the original unchanged SQL,
changes one alternative and executes the saved query. Independent SQL
checks also cover AND precedence, repeated fields in different alternatives
and alternative aggregate criteria. Repeating the pinned original Kassa
comparison still yields 34 recoverable queries, 31 identical typed row
multisets (176,357 rows) and three matching missing-parameter errors, with
no mismatch. This improvement expands the native design vocabulary but
does not by itself increase the number of recoverable Kassa queries.

### Explicit calculated output fields

Existing selection SQL can recover an explicitly aliased deterministic scalar
projection as an editable calculated row, alongside ordinary visible or
hidden physical fields. Original expression spelling is retained. The bounded
parser recognizes Unicode identifier letters and marks, and retains the
existing native scalar validation: clocks, external/live objects, unsupported
functions, additional clauses or subqueries remain outside this recovery.
Grouped calculated expressions and ordering through output aliases are not
inferred.

The actual grid restores IIf, arithmetic and text concatenation, keeps the
unused physical fields available but unchecked, preserves unchanged SQL, then
edits the calculation and runs/saves the resulting query. Independent SQL
checks verify null handling, the Unicode table/alias and a LEFT JOIN case.

During the pinned Kassa differential comparison, the original
qryArtNrOPfrei completed while the reconstructed RIGHT JOIN with calculated
output exceeded the existing SQL execution budget (DAO 3035). This combination
initially remained in SQL view pending runtime proof; the budget was not
weakened and the original query was not rewritten. In that bounded stage, 40 of 98
original query artifacts are recoverable. Of those, 37 return identical
typed row multisets (176,385 rows), and three return matching missing-parameter
errors (3061). There are no mismatched accepted results.


### Right equijoin with calculated output: existing optimized execution restored

The failure above was reproduced on the unchanged original query and explained
by the visual generator wrapping every join source in outer parentheses.
The runtime's existing simple RIGHT-to-LEFT optimization only recognizes a
top-level single equijoin. The visual generator now leaves that one root
unwrapped; nested and compound source grouping is unchanged. For calculated
RIGHT queries, both original and reconstructed SQL must qualify for the
existing optimization on two ordinary physical tables. The grid retains RIGHT
as the actual join type; execution uses the established equivalent LEFT
strategy. No execution limit, original data or original SQL is changed.

The actual query editor recovers the RIGHT join with a calculated IIf field,
compares all 2,000 typed original and generated rows under the normal execution
budget, changes the calculation in the grid, runs and saves it. The exact Kassa
read-only comparison now includes qryArtNrOPfrei: 41 of 98 queries recover,
38 original/generated typed row multisets match (177,385 total rows, including
the 1,000 previously failing rows). Three still fail with matching missing
parameter error 3061; no accepted query differs in result or availability.

### Dynamic all-fields projection

Access 2003 documents a genuine asterisk column in the MDB design grid:
it automatically includes fields added to the source later, while separate
hidden fields can supply sort order and criteria. See the original
[all-fields design guidance](https://documentation.help/MS-Office-Access-2003/acconUsingAsteriskInDesignGridS.htm)
and [criteria/sort guidance](https://documentation.help/MS-Office-Access-2003/achowSpecifyCriteriaSortOrderUsingAsteriskInDesignGrid.htm).

A single-source selection now recovers an actual unqualified or qualified
wildcard row, including DISTINCTROW and DISTINCT. This is not a frozen list
of the current schema fields. The grid retains separate hidden criteria and
sort fields and permits native authoring with the all-fields button. Mixed
visible projections, joined wildcard and grouped/action wildcard designs
remain outside this deliberately bounded visual path.

The actual query editor recovers and changes a DISTINCTROW star selection,
runs and saves it, then adds a physical field to the underlying test table.
The saved SQL immediately returns the new field without regeneration. Tests
also verify a qualified star from an actual saved QueryDef, authoring a
wildcard using the native grid, unchanged SQL and proper hidden field state.
The pinned original Kassa comparison now recovers 53 of 98 query artifacts,
50 original/generated typed row multisets match (206,425 rows), and three
both return the same missing-parameter error 3061. No accepted query differs
in row results or availability.

### Aggregate functions over calculated operands

The Access 2003 total row supports First and Last as well as calculations
over a scalar operand. The original documentation covers
[First/Last](https://documentation.help/MS-Office-Access-2003/dasqlfirstlast.htm)
and [group calculations](https://documentation.help/MS-Office-Access-2003/acdecCalculateSumAverageOtherTotalInQueryS.htm).
The design now restores an explicitly aliased aggregate with a validated
deterministic calculated operand, preserving the total mode separately from
the editable operand. This bounded recovery supports physical grouping fields;
nested aggregates and calculated grouping keys remain outside its scope.
First/Last result order depends on the underlying source order; no new
ordering rule is invented.

The original Access 2003 [DISTINCTROW documentation](https://documentation.help/MS-Office-Access-2003/dasqlalldistinct.htm)
states that the modifier has no effect for one table. Accordingly, the
existing native single-source selection path can retain DISTINCTROW together
with a grouped or TOP design; multi-source combinations remain guarded.

The real editor recovers and changes Sum(amount*qty) while retaining Last,
runs, saves, and checks the calculated totals. Separate tests recover First,
and TOP with Last sorted descending. The pinned Kassa differential comparison
now includes qryltzteBonID and qryRechnungen_nurGeldflussOKassaIntBuch2.
55 of 98 original query artifacts recover; 52 return identical typed
multisets (206,472 rows), three matching missing-parameter errors (3061),
no mismatched accepted execution. This does not claim the entire original
receipt printing or daily closure workflow is finished.

### Calculated group keys and sort expressions

A projected deterministic scalar expression can now serve as an actual
Group By design row when the same tokenized expression occurs in GROUP BY.
An ORDER BY expression can also recover the exact projected calculated row
(and total mode). Field or function spelling is case-insensitive, but literal
text and token kinds are not folded or otherwise rewritten. The implementation
retains projection and grouping priority and refuses an unprojected calculated
group/sort key, unmatched expressions, or an ambiguous output-alias order.
No hidden calculated alias is invented.

The actual design test recovers Format$ date components as grouping and
descending sort keys plus a Sum(IIf(...)) calculated operand, compares all
typed results to the original and an independently evaluated SQL grouping,
preserves unchanged SQL, edits the total, runs and saves. A distinct calculated
aggregate sort also recovers only when its exact projected expression matches.

The pinned original differential audit now additionally recovers qryBon,
qryTagesbericht, qryTagesberichtKassa and qryTagesBerichte_alleTagegruppiert.
59 of 98 original query artifacts recover; 56 original/generated typed row
multisets match (207,434 rows, including 962 newly compared rows), and three
have matching missing-parameter error 3061. No accepted query differs in
result or availability. This recovers the data-source design, not the
still-unavailable Access 11 report group metadata or full original report
printing and closing workflows.

### Expression total mode using earlier projected aliases

The Access 2003 total row includes an Expression mode. This bounded native
path restores a calculated output assembled from earlier projected, explicit
aliases (for example a month and year joined into a period string) rather
than automatically adding that expression to GROUP BY. Alias dependencies
must already be present in the projection and cannot collide with physical
field names. The deterministic operand is restricted to alias references,
literals and scalar operators; forward references, source-field collisions,
live values, arbitrary functions, and independent sort/criteria on this
Expression row remain refused. The existing group keys retain their exact
order.

The real design editor restores the Expression total choice, preserves
unchanged original SQL, changes a period string, executes and saves it.
Independent SQL grouping verifies period labels and sums. The pinned Kassa
comparison additionally recovers qryLotto,
qryRechnungenUmsatzohneGflTAbschl, qryRechnungen_U_EK_Wert and
qryRechnungen_U_ohneGeldfluss. 63 of 98 original query artifacts recover;
60 original/generated typed row multisets match (207,616 rows), and three
have matching missing-parameter error 3061. No accepted query differs in
result or availability.

### Parenthesized aggregate criteria and sorting

Access-generated SQL frequently encloses an aggregate expression itself in
parentheses before its comparison or sort direction. The reverse parser now
retains these bounded wrappers for a direct aggregate field operand; it does
not reinterpret aggregate predicates as pre-group WHERE criteria, flatten
unmatched parentheses, or combine multiple conditions into one field cell
without proof.

The real editor recovers the nested Sum(amount) Is Not Null criterion and
descending aggregate sorting, preserves unchanged SQL, replaces the criterion,
executes the grouped query and saves it. Independent SQL and exact original
data comparisons establish the behavior. The pinned Kassa audit additionally
recovers qryRechnungen_Bar and qryRechnungen_nurGeldfluss: 65 of 98 original
query artifacts recover, 62 identical typed row multisets (207,709 rows),
three matching missing-parameter errors (3061); no accepted mismatches.

### Connected nested INNER equijoin sources

Access 2003 permits nested INNER JOIN operations (see the original
[INNER JOIN operation reference](https://documentation.help/MS-Office-Access-2003/dasqlinnerjoin.htm)).
The native ordered grid can recover a right-nested pure INNER tree as a
connected equivalent left-deep graph when every source is an ordinary physical
table, all participating identities are distinct, and every join condition
is a qualified equality between declared integer fields. Every original
conjunct is attached exactly once when its second source enters the graph.
Original projection, group and sort order are retained; unchanged Apply keeps
the exact original SQL. Mixed outer trees, noninteger/non-equality conditions,
ambiguous graphs, DISTINCTROW, TOP, wildcard and order-sensitive First/Last
remain outside this reordered path.

The actual query editor recovers a four-table right-nested tree, shows all
three existing join edges, confirms original and reconstructed typed results
including duplicate matches, changes a criterion, independently compares the
result, runs and saves. The pinned Kassa differential comparison now includes
qryGeldeinlageGrund, qryGeldentnahmeGrund and qryRechnungen: 68 of 98 original
query artifacts recover, 65 identical typed row multisets (222,073 rows,
including 14,364 newly compared rows), and three matching missing-parameter
errors (3061). No accepted query differs in result or availability.

### Negated comparisons and integer exclusion lists

The Access 2003 [IN operator reference](https://documentation.help/MS-Office-Access-2003/dasqlinoper.htm)
documents NOT IN as the opposite membership condition. The native reverse
path now accepts a negated comparison such as Not (customer)=99 with its
complementary comparison. Multiple not-equal conditions on the same field
within one conjunction can share an explicit NOT IN criterion when each
operand is a non-null signed 32-bit integer literal. This retains SQL
three-valued null behavior; other repeated field conditions remain outside
the recovery scope. Existing unchanged SQL is retained.

The actual design test recovers a grouped pair of exclusions, includes null
rows in the test source to check they do not pass the predicate, modifies the
exclusion list and executes/saves the selection. Independent SQL and exact
original typed results are verified. The pinned Kassa comparison additionally
recovers qryRechnungen_nurGeldflussOKassaIntBuch. 69 of 98 original query
artifacts recover; 66 identical typed row multisets (222,174 rows),
three matching missing-parameter errors (3061); no accepted mismatches.

### Local calendar Date() in visual calculated expressions

The original Access 2003 [expression examples](https://documentation.help/MS-Office-Access-2003/acdecExpressionExamplesS.htm)
include Date() as the current date. The visual query scalar validator now
explicitly accepts this zero-argument intrinsic, using the existing native
SQL calendar implementation. The older domain-expression validation API
retains its restrictions; Now, Time, Timer, Rnd, file functions, live objects
and incorrect Date arguments are still refused by this visual path.
Projection, calculated grouping and ordering preserve the actual expression
without freezing its value at design time.

The genuine editor test compares Date() with the local calendar (including a
midnight boundary), recovers a grouped selection, retains unchanged original
SQL, edits the date by one day, executes and saves it. The original Access 11
Kassa comparison additionally accepts qryAnmeldung: its supplied test source
has zero result rows in this execution, so it is not evidence that the full
original login workflow succeeds. In total 70 of 98 original query artifacts
recover, 67 match typed row multisets (222,174 rows), three matching
missing-parameter errors (3061); no accepted mismatches.

### Criteria on matching calculated fields

A deterministic calculated WHERE or HAVING operand can now recover the
matching already projected calculated grid row with the same expression and
total mode. Balanced redundant parentheses around the entire expression do
not change that identity, but the parser does not strip internal grouping,
fold literal spelling, infer unknown aliases, or apply a HAVING predicate
before grouping. It does not invent an unprojected calculated criterion or
merge repeated calculated criteria without proof.

The actual grid restores IIf group criteria and a calculated Sum(IIf(...))
HAVING condition, compares original and regenerated results, retains
unchanged SQL, modifies the projected criterion, independently evaluates SQL,
runs and saves the real query. The pinned Kassa differential comparison now
includes qrytblMünzlisteJournalABuEB with its original TOP 5 date-dependent
group expression and HAVING condition: 71 of 98 original query artifacts
recover, 68 identical typed row multisets (222,179 rows, five additional rows),
three matching missing-parameter errors (3061); no accepted mismatches.
This checks the cash-float query design, not full original day closeout.

### Nested RIGHT orientation and hidden calculated group keys

The bounded source recovery preserves a right-nested outer tree by the exact
orientation identity of a single left leaf RIGHT JOIN (right subtree) as
(right subtree) LEFT JOIN the leaf. The right subtree remains grouped as
before, and its qualified integer equality predicates and distinct ordinary
physical sources are checked. Mixed associative outer transformations,
complex left operands, order-sensitive totals, TOP, DISTINCTROW and wildcard
remain outside this reordered path. A calculated grouping expression not
projected in the SQL can now be an actual unchecked grid row without an
invented output alias; the original grouping priority must still be exact.

The actual design test verifies null-preserving nested outer joins including
duplicate matches; unchanged SQL, editing a criterion, real Run and Save
succeed. A separate hidden calculated group key yields identical results.
The pinned original comparison additionally recovers qryBon2: 72 of 98
original query artifacts recover, 69 identical typed row multisets
(222,179 rows), three matching missing-parameter errors (3061); no accepted
mismatches. Its basket is empty in the initial snapshot.

A separate actual original barcode/parking/restore regression checks both
qryBon2 and qryBon after the unchanged source handlers populate the basket.
Each returns one equal nonempty row, identical column metadata and identical
typed serialized row digest for original versus reconstructed SQL. The
original park/restore and source-row rollback assertions remain intact.
This comparison is now retained in the existing exact Kassa corpus test,
not a new mock or new test catalogue entry.

### Direct Forms control values

Access 2003 query expressions can use actual form control values, distinct
from declared prompt parameters. This visual path now preserves exactly
Forms!form!control or Formulare!form!control in calculated scalar fields and
comparison criteria. Nested object access, property/method calls, report
objects and external/runtime callbacks remain rejected by this bounded
validator. Other domain-expression consumers retain their prior restrictions.
Preparation and visual Apply do not read form controls; execution uses
the existing native form object value resolver.

A real native design test uses a counted, isolated resolver to verify zero
design-time reads, then executes original, reconstructed and edited SQL.
More importantly, the exact original Kassa corpus checks two actual EAN
values and two actual cash-flow button values assigned through the original
open form's controls. The original and reconstructed qry tblArtikel fuer Kassa
and tblSchaltflaecheGeldflussBuchung return identical columns, typed row
multisets and independently checked result counts for all four live inputs
(5,597 total rows across those four comparisons). The exact original form
and source rows remain unchanged; this permanent check is in the existing
original Kassa suite.

The initial read-only comparison with no form open now accepts 75 of 98
original query artifacts: 69 identical typed row multisets (222,179 rows),
six matching unavailable parameter/context errors (3061), no accepted
mismatches. The three newly recoverable definitions are
qry tblArtikel fuer Kassa, tblSchaltflaecheGeldflussBuchung, and
qryReNrSearchPrint. The last receipt-search query has not received a
successful live-form result comparison here; printing and actual daily
closure remain separate acceptance dependencies.

## Repeated physical fields in selection designs

An explicitly named output may reuse a physical field, including separate
Sum, Avg and Count columns, or a separately hidden Where row in a totals
query. Each output label remains unique; repeated physical grouping keys
must retain their actual occurrence order. Criteria and sorting resolve the
physical field together with its total mode rather than conflating Sum and
Avg (or Where and Group By). Ambiguous duplicate labels and repeated action
fields remain refused, and mixed unsupported sort orders remain SQL-only.

The native grid permits adding the selected physical field again and assigning
an alias. Actual dialog tests edit and execute the recovered grouped query,
save its revised criteria, and add another named projection via the grid's
field button and in-cell editor. The pinned original Kassa differential
still accepts 75 of 98 query artifacts, with 69 exact typed row multiset
matches (222,179 rows), six matching missing-context errors and zero
mismatches. This extension does not establish additional original receipt,
report, or Access reference parity.

The separate exact Access 2003 receipt fixture now also reimports its six
physical source tables, opens the unchanged receipt-search form, enters its
real invoice filter, selects an actual displayed record, and compares
qryReNrSearchPrint with reconstructed visual SQL while ReNr is resolved from
the genuine calculated form control. The selected receipt returned one
independently counted row, with identical projected names, column types and
typed row digest. The existing original A4/BON report checks still explicitly
refuse output at the missing original lookup source; this is not a printing
or daily-close success. No physical printer or original MDB was changed.

## Grouped-field expressions and conditional calculations

Expression-mode output now also admits literal constants and IIf calculations
over a uniquely resolvable physical field explicitly present in GROUP BY,
plus earlier noncolliding projected aliases. This is a conservative reference
provenance check in addition to the existing deterministic scalar validator.
A physical name appearing in multiple sources, aliases shadowing physical
fields, forward aliases, ungrouped fields, live object accesses and arbitrary
new functions remain outside this path. An aggregate alias that the native
runtime cannot evaluate is still refused, not silently replaced or mistaken
for a grouped physical field.

The actual design and execution test uses typed INTEGER4 source columns,
grouped amount and tax class, dependent tax expressions, and a literal column.
The expected fractional results are verified independently for tax class 1;
Null and nonmatching tax classes are included in exact original/reconstructed
comparisons. The dialog edits and saves the literal column.
The separate pinned original Kassa differential now recovers 77 of 98
artifacts, with 69 exact typed row multiset matches (222,179 rows), eight
matching missing-context errors and zero mismatches. The additional queries
are qryOPEAN and qryReAuswahl. The cold reimported original receipt test
selects an actual A4 invoice and compares all reconstructed query columns,
types and the nonempty typed row multiset; its independent original grouping
count is one. The preexisting BON check also passes. Original printing still
refuses the missing lookup source.

The original open-item form input is also verified against two actual
OPgenEAN selections, not a synthetic parameter: qryOPEAN returns 17 and
6 rows respectively. An independent physical grouping of the six joined
source tables confirms the expected counts, and the original/reconstructed
typed row multisets agree. The original source data and query definitions
remain unchanged. This validates the open-item selection query, not the
subsequent settlement or invoice printing workflow.

## Nested RIGHT leaf with an initial RIGHT pair

When an already reversed right-nested leaf still begins with a simple
unaliased physical RIGHT pair, the reverse designer swaps that initial pair
to LEFT without reassociating any subsequent join. The existing physical
integer-equijoin proof and exclusions for order-sensitive aggregates, TOP,
wildcards and DISTINCTROW still apply. Ordinary two-table RIGHT designs are
unchanged.

The actual calculation and dialog test compares nested RIGHT and canonical
LEFT results including duplicate detail rows and an unmatched lookup,
edits a criterion and saves the real design. The pinned Kassa comparison
now also recovers qryRechnungenSearchPrint: 78 of 98 original artifacts
accepted, 70 exact typed row multiset matches (236,310 rows), eight matched
missing-context errors, zero mismatches. The recovered original receipt
search adds 14,131 rows to the differential proof; this does not establish
receipt output or daily-close success.

## Ranked groups across equivalent nested INNER joins

The narrow associative integer-equijoin path now also recovers a fixed
TOP count when an explicit GROUP BY is ordered by direct integral Max/Min
aggregates. Unordered TOP, TOP PERCENT, outer reversal, DISTINCTROW and
other ranked aggregates remain outside this extension. Access 2003's
[TOP predicate documentation](https://documentation.help/MS-Office-Access-2003/dasqlalldistinct.htm)
specifies that equal values at the boundary are retained. The complete
boundary tie set is therefore verified, not a particular order within a tie.

The native design test selects two tied highest groups from TOP 1, retains
the original SQL on no-op, edits the real TOP control and executes/saves the
result. A lower group and a Null maximum remain distinct. The exact Kassa
differential now recovers qryltzteRe, with 79 of 98 original artifacts
accepted, 71 exact typed row multiset matches (236,311 rows), eight matched
missing-context errors, no mismatches. The unchanged original Kassa invoice
handler also posts a disposable test invoice; its original latest-receipt
query, saved query and visual reconstruction return the same single typed
receipt row and independently checked currency amount. The historical print
refusal and retry behavior remain unchanged; this is not a print success.

## Qualified same-named source fields and saved-query children

A selection with two unaliased physical fields of the same name from
different joined sources now preserves their Access-qualified output names.
This is accepted only when the actual prepared selection metadata proves
the exact qualified names, all outputs remain unique, and the original
projection stays physical. Repeated occurrences of the same unaliased
source field, explicit alias collisions and action-query duplicate names
remain refused. The native grid still stores the actual source and field
identity, without invented field aliases.

A three-part saved-query reference such as query.source.field is also
accepted for a single saved selection source when its native temporary view
and saved query definition prove the actual composed qualified field name.
A two-part quoted canonical field and the terminal output name preserve
the same prepared metadata; the unchanged original SQL is retained on
no-op. Ordinary table navigation paths and missing fields remain refused.

The real editor saves a joined TOP query with both sets of qualified names,
then creates a child query using that genuinely saved parent, verifies
the same columns/types and rows, edits a child criterion and saves it.
The pinned original differential now additionally recovers
qry_tbl_dzt_angemeldet and its saved child query
~sq_fufrm_qry_tbl_dzt_angemeldet. Across 98 original artifacts, 81 recover;
73 exact typed row multisets agree (236,313 rows), eight matched
missing-context errors, no mismatches. This compares the original currently
logged-on journal selection, not an actual authentication or login flow.

The separate exact original corpus test compares both one-row results and
all actual prepared column names, types and serialized row digests. It
also independently matches the child's five columns to the correct
qualified parent columns and verifies the unchanged original row digest.

## Direct joined UPDATE designs

A limited joined UPDATE can now be recovered and authored in the existing
query designer: a single unaliased physical INNER equijoin, identical
supported integer/date key types, exactly one direct field assignment to
the first physical table from the other table, and no criteria, totals,
sort, parameters or DISTINCT. The SQL action compiler and DAO write path
remain responsible for execution; design validation checks physical fields,
the row identity and prepares only the read-only source selection. The
existing single-table updates/deletes and appended or make-table designs
remain separate. Joined DELETE, outer joins and arbitrary update expressions
are outside this visual scope.

The actual dialog test opens the original joined action without modifying
data, changes its source field, verifies the design remains read-only,
then runs the action on the isolated synthetic test database. Both original
and reconstructed SQL separately update the same single test row and roll
back; the altered design updates the intended field. The pinned original
Kassa action ReKopfReNrAKTUALReDetReNr is now representable. Independent
physical grouping identifies 76 targets with conflicting source values.
The original SQL and visual SQL both raise the existing native 3251
conflict refusal on a disposable actual source copy, and all rows remain
unchanged. This is a verified native boundary, not an Access 2003 oracle
for ambiguous writes. The other original action's missing table was not
synthesized. Keep the 81/98 selection-recovery count separate from this
joined action; it does not yield a successful result set.
The normal native differential audit accepts 82 of 98 definitions when
this action is included. The 73 selection result multisets and 236,313 rows
are unchanged; eight selection definitions still need context (3061),
and the action is equally non-row-returning (3065) in the result-only
audit. The separate permanent action test above verifies the real native
conflict behavior rather than interpreting 3065 as execution success.

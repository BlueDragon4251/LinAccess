# Native DAO physical-field query projections

The same strict single-table validator now maps explicit physical-field lists to
native DAO mode2 dynasets. Subsets, reordered fields and qualified names retain
exact visible field count/order, physical types and SourceField/SourceTable.
The physical row identity is selected separately and need not be visible. UPDATE
and DELETE still target that identity and checked WHERE membership; clones retain
the projection. Existing full-star behavior is preserved.

Only selected fields supply native draft defaults/type metadata. Omitted physical
columns are left to their real SQLite defaults, including a Date default; no
attempt is made to read a missing default field from a shorter buffer. Unfiltered
AddNew is supported when generator fields needed for checked reservations remain
projected. If a generated field is omitted, AddNew refuses3251 before any draft
or allocation. Filtered AddNew remains3251. Actual aliases, duplicate physical
fields, computed columns, parameters, joins and keyless targets are not promoted;
mode4 remains read-only. Complete Windows refresh/locking/metadata identity and
saved-query-target resolution remain open.

App/DAO/query-model/Currency built; one existing bundle5/5 passed3.98s (DAO3.48).
Review found that omitted generator fields also need a preallocation boundary;
that boundary was added before mutation and only the affected existing DAO check
was rerun1/1 in3.43s. Actual keyed SQL proves subset/reordered writes, hidden-key
selection, clone values, source metadata, omitted Text/Date defaults, hidden-
generator refusal without rows/drafts, alias/duplicate/snapshot/keyless bounds.
An actual VBA procedure edits a selected field without exposing its key.
No new CTest/catalog IDs;456/386/70 unchanged; F054/F055 remain broader open scopes.
Latest checked package/Original is stillc67cbd9e before query-writing changes;
latest inventory4ebc3f6c100/78/22 is not a Windows result oracle.

## Authored, typed parameter dynasets

A native owned or temporary QueryDef may also open a mode-2 editable dynaset
when the same physical single-table projection and direct typed predicate used
by the native form proof can be established. The opening parameter values are
frozen into the checked physical predicate: changing the parent QueryDef does
not retarget the existing cursor, its clone, optimistic updates/deletes or
parameterless Requery. The original source and bound query remain available to
the separate existing derived snapshot lane. A result outside the physical
write proof retains its existing read-only behavior. Explicit read-only and
snapshot opens remain read-only. Imported query recovery/override plans are not
upgraded to writable sources by this feature.

The actual DAO regression exercises Long, quoted Text, DateTime, Boolean and
supported Currency parameter comparisons, independent snapshot results, original
parameter lifetime, clone writes, exact physical Currency values beyond Double
precision written through other typed parameters, rejection of stale membership,
physical deletion, a Null parameter, and actual VBA using QueryDef.OpenRecordset.
For authored keyed physical queries, a Currency parameter outside the generic
binder's lossless REAL range now uses an independently checked native bound read
projection. The literal is the exact signed Currency tick value; no conversion
to Double occurs. Both the actual physical write cursor and its read-only,
snapshot, clone and derived-selection paths use the original opening value.
Tests distinguish adjacent positive values beyond Double precision, bind the
minimum signed Currency, compare physical source field metadata and preserve a
previous snapshot after the real update. Computed or otherwise unproven query
projections still receive the existing refusal rather than rounded values.
The generic binder and imported recovery paths are not widened.

The parameterized physical-write proof additionally refuses a stale cursor
after a main-schema change, requiring reopen for physical operations. An actual
raw DDL rename of a non-projected predicate field cannot redirect a pending
write. Derived read-only snapshots instead prepare the original bound read
query anew: unrelated DDL does not disable that existing read path, but a
removed required field is refused. This is a conservative native proof
boundary, not a claim of exact Access behavior.
Filtered AddNew, general parameter expressions, joined writes, exact Access 11.0
error parity and general replacement of a different query source remain open.
See [DAO Recordset.Requery](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-requery-method-dao)
for the original-parameter behavior when no replacement query is supplied.

### Requery with a replacement QueryDef object

A checked authored parameterized dynaset or snapshot can now receive its
original QueryDef SQL/name/project with new parameter values through
`Recordset.Requery(NewQueryDef)`. It first opens an independent genuine native
cursor to validate the replacement's source, result shape, type, field origins
and write policy, then transfers only the checked opening bindings and
predicate/read proof and reloads the existing cursor. A failed replacement
retains the old values and records. Parameterless Requery is unchanged.

The general and exact Currency read lanes can have different sparse internal
type maps, so a change between them is allowed only after independently preparing
both actual outputs and proving identical ordered field names, declarations and
origins. Types are not guessed or coerced. Tests exercise both directions in
actual dynasets and snapshots, existing bookmark invalidation, named and
temporary QueryDefs, missing parameters and invalid source/project/argument
choices, an uncommitted edit, clone restriction and a real VBA named Requery
argument. The native scope does not yet recreate a cursor from different SQL
or a different record source, nor change an existing cursor's write policy.
Requery with replacement parameters on an actively shared clone is still
refused. These boundaries are explicit, not a complete Access 11.0 oracle.

A separate [checked joined projection](DAO_JOINED_QUERY_PROJECTIONS.md) now
covers target-only Edit/Update for an independently proved INNER JOIN.
Its limitations are distinct from the ordinary single-table projection lane.

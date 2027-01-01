# Checked DAO single-target inner-join dynasets

A separate authored/inline DAO selection path can edit the explicitly projected
fields of one physical, keyed target in a direct INNER JOIN. It requires a
second distinct physical table with a single-field, unique primary key and a
qualified equality to the target's matching native integer field. The initial
scope permits qualified target `*` or an explicit qualified target-field list,
including aliases, and physical target ordering. It refuses projection of the
lookup table, self joins, ambiguous or nonunique join keys, computed projection,
multiple/outer joins and unproven source identities. The same proof is reused by explicit existing-row native forms
(see [native query form design](NATIVE_QUERY_FORM_DESIGN.md)) and by the
bounded owned query-result datasheet adapter described below.

The original selection is independently prepared to prove the exact ordered
output names, declarations and physical origins. The writable cursor uses the
real target row identity and a correlated physical lookup EXISTS predicate that
is equivalent for the proved unique match. A literal WHERE may be a conjunction
of qualified ordinary integer/Long comparisons and direct text equality or
inequality on the target and lookup tables. Independently proved target criteria
remain outside the EXISTS and lookup criteria become part of it. An explicitly
declared, bound predicate may use the existing direct typed parameter grammar
on either single qualified side, or a direct conjunction of qualified field
comparisons to declared parameters across both sides. The partition independently
binds exactly each side's used declarations, including a shared parameter, and
requires all original declared parameters to be accounted for. Cross-source OR
and unproven LIKE or computed predicates remain outside this proof. The frozen
opening predicate is checked at Update together with the observed original row
values; a removed lookup match or a changed qualifying lookup value causes the
existing optimistic-change refusal. Raw
main-schema changes invalidate the physical write proof and require reopening.
Ordinary read-only and derived snapshot paths prepare the original query.

In this bounded scope the selected target fields support actual Edit/Update;
AddNew and Delete remain explicitly unsupported for joined projections. The
adapter does not invent an insertion membership rule or infer which related
records Access would delete. No additional confirmation dialogs are introduced.
The independently checked physical selection also handles authored joined
Currency parameters beyond the generic binder's lossless REAL range. The
read-only snapshot and editable cursor use the same proven target projection,
typed predicates, unique lookup membership and physical field origins; no
large value is routed through Double. Unsupported joined shapes still refuse
the exact binding rather than approximating Currency. Previously
imported named QueryDefs and their recovery/override paths remain unchanged.

The DAO tests exercise aliased fields and hidden target identity, both target
positions in the join, exact Currency values beyond Double precision written
through the real target, clones and source-field metadata, original snapshot
results, a target integer predicate and native Long/Text/Currency parameter
queries, explicit replacement-QueryDef Requery and physical update. They also
prove no unintended lookup or other target row is changed, optimistic rejection
after the lookup match disappears or its filtered value changes, rejection after
raw lookup schema alteration, and existing read-only behavior for nonunique,
mixed-projection and unsupported predicate shapes. The additional lookup tests
cover mixed literal criteria, target text criteria, actual single-side typed
lookup parameters, snapshot equivalence and explicit Requery with changed
values. The mixed-parameter cases cover exact adjacent large Currency values,
the signed minimum on the lookup table, explicit Requery between generic and
exact binding ranges, Null, shared parameters, and stale lookup changes during
Edit. Cross-source OR remains read-only in the ordinary range and is refused
when no exact binding is available. Actual VBA uses the joined native cursor
with Edit/Update.
All rows are synthetic in the focused test.

References: [DAO Recordset.Updatable](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-updatable-property-dao)
and [Microsoft Access query editing](https://support.microsoft.com/en-us/access/edit-data-in-a-query).
This is a scoped native implementation, not a Windows Access 11.0 join,
collation, deletion or multi-table updateability oracle.

## Existing-row owned query-result datasheets

The native editable query document can open an owned, unparameterized,
checked single-target INNER JOIN as an actual target-backed grid. Its
visible fields and aliases are exactly the proved projection; unprojected
fields and the stable primary key are not writable. The source lookup
membership is retained in the data model's base filter, included in the
optimistic target UPDATE and reconfirmed within the same transaction
before retiring the edit. A changed lookup match, target observation,
source definition or schema prevents a stale write. A target edit that
would leave the checked membership is rolled back in this bounded grid
lane; no Access 11.0 behavior for that transition is inferred.
Insertion/deletion remain outside this scope. Additional typed query-grid
filter overlays are available for the complete unaliased physical target
projection as described below. The previous mixed projection, imported named
query and parameterized query-result read-only paths are unchanged.

Actual native GUI and model tests exercise a saved owned query, the visible
projection and case-preserved aliases, a keyboard edit and genuine Save,
exact Currency, stale lookup and changed saved definition rejection,
membership rollback, schema invalidation and an unchanged read-only
mixed-source result. All physical rows are synthetic test data.

## Typed overlays on a complete unaliased joined projection

The owned query grid retains its original checked join membership while
applying the same existing typed physical-table criteria used by native
table and complete query grids. A separate raw criteria value and
independently compiled physical predicate are retained, and strict
preparation refuses unknown fields instead of using SQLite's legacy
double-quoted-string fallback. The original source/schema and the active
overlay are reproved before saving; both remain in the optimistic UPDATE
and in the same-transaction membership check. Dirty drafts prevent
filter changes.

Manual ApplyFilter, Filter By Selection, Filter By Form and Advanced
Filter/Sort operate on the complete unaliased projection; clearing or
restoring the filter/sort restores the actual original join's result and
order, not the entire target table. The focused native tests exercise
typed Currency criteria, the filter dialogs, actual order and Requery,
dirty/invalid filter refusal and a saved physical edit. Additional overlays
on partial/aliased projections, named filter queries and broader joined
write targets are still separate. This does not claim Windows Access 11
filter/event equivalence.

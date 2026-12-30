# Original Jet 4 table field presentation properties

The read-only native metadata helper preserves nine physically present table
field presentation properties in their checked scalar representations:
DisplayControl, DecimalPlaces, RowSourceType, RowSource, BoundColumn,
ColumnCount, ColumnHeads, ColumnWidths and LimitToList.

These are a bounded named catalog, not an inferred complete DAO Properties
collection. An absent catalog (an older import) stays unproven, while a
physically missing property in a proven catalog returns error 3270.
Named TableDef.Field.Properties and direct Recordset.Field.Properties provide
Name and Value (and the default scalar Value); modification/deletion and
unproven original Property.Type/Inherited metadata are refused. No
RowSource SQL, callback or expression is executed by the metadata reader.
Access 2003 defines the role of these properties in table design and
datasheets: [DisplayControl](https://learn.microsoft.com/en-us/previous-versions/office/aa195849(v=office.11)),
[RowSource](https://learn.microsoft.com/en-us/previous-versions/office/aa196559(v=office.11)),
[BoundColumn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223987(v=office.11)).
The actual lookup editor, selected-key/caption rendering and inherited form
control behavior need separate implementation and tests.

The exact matching Access 11 inventories and raw MDB properties prove 25
Keks and 447 Kassa values, including all 16 recorded lookup definitions.
The associated actual imported TableDef property values are tested against
the original exported inventory. A real direct Keks Recordset property is
also compared, with read-only/missing/stale reference cases. A tampered
RowSource claim contradicting the original source is refused before
creating the destination table. No original row is modified.

This work also removes repeated native metadata reads in the *internal*
full import: the catalog is constructed by the importer itself from its
own private hash-verified temporary MDB, with source hash and table/column
identity checked before creating each table, and the complete snapshot
rechecked before the transaction commits. Direct imports that accept a
caller-provided schema still independently read and verify the source
properties, and verify the hash again before releasing the savepoint.
Neither the public schema input nor a forged metadata object can select the
internal proof lane. No test is skipped and test deadlines are unchanged.

## Bounded original datasheet lookup

For a proven ComboBox with two direct Table/Query columns, BoundColumn 1,
hidden first column, visible second column, LimitToList Yes and no column
headings, native table display now resolves the caption and retains the
physical key in the edit/clipboard/data paths. A direct, checked physical
SELECT projection with optional direct ORDER BY is constructed from canonical
table and field names, without executing arbitrary original SQL. Missing
tables, unsupported expressions, ambiguous/shadowed sources and duplicate
typed keys are not silently substituted. Other lookup configurations remain
outside this editor's scope.

The actual Qt table editor uses a noneditable combo whose item data is the
stored typed key rather than the visible caption. A stale selection must
pass a fresh same-source caption/key check before writing to the pending
row buffer. The original Keks recipe lookup is exercised in a disposable
imported native copy: independent physical caption check, combo selection,
stale-choice refusal, pending versus stored key, then physical save.
The missing original ingredient source remains unsupported. This is a
bounded datasheet implementation, not general Lookup Wizard, multi-column
display, unrestricted text input or original Access UI equivalence.

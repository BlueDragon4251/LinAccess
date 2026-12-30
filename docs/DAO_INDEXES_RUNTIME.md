# Read-only native DAO.Indexes

TableDef.Indexes reads the original, versioned main._la_access_indexes metadata
preserved by the read-only MDB helper. Original names are checked against the
complete actual main SQLite index catalog before returning Count or any item.
Legacy projects without source evidence refuse3251; generated SQLite names are
never returned as invented Access identities. The source metadata/import scope
and new build dependency are in SOURCE_INDEX_METADATA.md.

Supported native types are DAO.Indexes/DAO.Index, including explicit declarations
and TypeOf. The collection supports Integer Count, named/zero-based Item(Index),
Refresh and For Each. Index exposes Name, Boolean Primary/Unique/Required/
IgnoreNulls and Fields. Held items/field collections retain identity. Each index
field exposes its original Name, OrdinalPosition and Long Attributes: dbDescending1
or0. Source field Type/Size/defaults, Index.Foreign/Clustered/DistinctCount and
Append/Delete/CreateIndex/property mutation remain unproven/unsupported. Imported
index and field property writes refuse383.

Every read checks current main table columns/key order, exact catalog shape,
unique source definitions and supported raw flags. Ordinary indexes must have the
actual importer-assigned physical name, complete field order/directions, matching
Unique, BINARY collation and no partial/expression fields. Primary definitions
must match actual primary constraints; a verified single ascending INTEGER
primary may use SQLite's implicit rowid alias. All native indexes must be
accounted for. Additional or changed unknown indexes refuse3251 instead of
returning a partial catalog. Catalog size is bounded4096.

Logical MDB kind2 records with unproven empty fields, IgnoreNulls configurations,
unknown flags, unproven Required constraints and collated/expression/partial
indexes explicitly refuse. This includes source tables with logical relationship
records even when some physical indexes are understood. No Foreign property is
guessed from incomplete logical records. These are bounded native guarantees,
not general Jet collation/NULL/index-update semantics.

Readers retain their TableDef owner, main schema version, workspace lifetime,
rollback revision and original source definition. Observed DDL/drop/recreate,
rollback or replaced valid definitions refuse3420 on held wrappers. Reacquire
TableDef.Indexes after invalidation. Malformed/incomplete fresh metadata refuses
3251. Refresh validates the live catalog; it does not reconstruct an original MDB
or revive invalid readers. TEMP objects cannot shadow the main metadata or index
resolution. Conservative whole-catalog invalidation may be stricter than Access.
Unobserved external generation changes and full Windows lifetimes remain open.

Existing DAO tests cover typed VBA, VarType, named lookup, field directions,
enumeration/identity, readonly/unknown refusals, TEMP shadows, metadata changes,
rollback and unknown native indexes. The technical real Jet reference checks
original named composite/single DESC primary indexes through actual imported
DAO objects. The original Kassa test checks all20 original primary and48 other
index identities/properties/ordered fields after real import. No new CTest target
or full Access2003 oracle claim. Fixed catalog456/384/72; F055/F121/F122/F130 open.

Validation: existing DAO/import/original Kassa3/3 (11.69 s) passed, plus the
new uploaded Kassa copy with all68 original DAO index identities. Current app/
package, app/helper Build-IDs, installed helper load, SQLite3.54.1 and four
original/three upload hashes passed. Last full suite74d75c7:48/48 (85.91 s),
preceding this increment. Public PIA Indexes.Count signature200006 confirms
Integer; field Attributes uses the existing Long interface contract.

## Detached indexes for new native tables

New detached TableDefs support CreateIndex, Index.CreateField, Index.Fields.Append
and TableDef.Indexes.Append before physical TableDefs.Append. Names, field ownership,
field count1..10, final table-column identity, duplicate names/fields and at most
one primary index are checked before DDL. Index.Primary, Unique, Required and
field dbDescending are supported; IgnoreNulls=True and Binary/Memo indexes remain
refused. Primary implies Unique. Primary/Required index columns receive actual
NOT NULL constraints; no nullable primary identity is fabricated.

The table primary constraint, ordinary/unique indexes, managed counters, declared
native field metadata and explicit native index identities share one outer
savepoint. Ordinary physical names follow the existing table_index namespace;
collisions fail the whole table creation. Native declared names are stored in
the same checked versioned format as imported names, with the actual new table
columns; they are not represented as original MDB observations. Empty native
index catalogs are stored explicitly as empty, rather than reported as unknown.

After attachment, held builders resolve through the existing immutable live
catalog. Catalog/schema/generation/rollback/close checks apply. This is new-table
construction only: mutation of already attached/imported indexes, relationships,
Jet locale/collation/IgnoreNulls, original-format writing and complete F121/F130
remain open. Fixed catalog456/384/72 is unchanged.

Validation for detached construction: existing DAO/import2/2 (1.22s), app build
passed. Actual VBA creates primary and descending unique indexes; checked DAO
catalogs reflect physical definitions, and SQL duplicate insertion is rejected.
A deliberate physical namespace collision after table/counter creation proves
complete rollback and corrected retry with first generated ID1. No new target or
broad suite; no Windows oracle or attached-index mutation claim for this stage.

## Index mutation on an existing checked table

Existing TableDefs with a complete, verified native/imported index catalog now
support CreateIndex and Indexes.Append/Delete for ordinary indexes. Detached
builder ownership is tied to the existing table generation/workspace. Final
field identity, supported type, field order/direction, duplicate name/field and
Required semantics are checked again at mutation. A Required index on existing
columns requires their actual NOT NULL declarations; no data-driven guess or
silent table rebuild is used. Adding/deleting primary indexes remains3251.

DDL and the complete updated index definition share one savepoint. Failed unique
creation leaves source rows and the stored catalog unchanged. Delete resolves
actual declared names and removes the matching physical table_index object.
Unique-index deletion on a referenced table is refused pending full dependency
analysis, preserving existing foreign-key validity. Unknown, partial, expression,
collated or incomplete catalogs retain their previous explicit refusals.

Attached builders keep their actual immutable index reader rather than looking
up a replacement definition by name. Old index objects/fields invalidate after
schema changes and rollback; reacquire the table's Indexes collection as before.
This does not implement Access-compatible locks, locale collation, primary-key
rebuilds, IgnoreNulls or full Refresh/lifetime semantics. F121/F130 remain open.

Validation for existing-table mutation: DAO/import2/2 (1.31s), app build passed.
Actual existing data, composite ASC/DESC, duplicate-data unique failure, successful
delete, primary refusal, stale object identity and workspace rollback were checked
in the existing DAO target. No extra target or broad suite.

## Graphic index management

Select a native table in the project explorer and choose **Ansicht →
Tabellenindizes bearbeiten**. The actual modal dialog lists the complete checked
index catalog with field directions, primary and uniqueness information. New
ordinary/unique indexes accept an ordered1..10-field list, ascending/descending
per field and the existing Required constraint option. Normal indexes can be
deleted after explicit confirmation; primary deletion is disabled. Actual DAO
refusals still protect dependent unique indexes and unsupported catalogs.

All changes use the same DAO mutation functions; there is no second schema
writer. Failed operations retain the entered draft and show the real failure.
Dirty table-model drafts must be saved/discarded first. The dialog does not
edit primary keys, rebuild table constraints or pretend unsupported source
indexes are available. Its scope is ordinary index management, not a complete
Access table designer or original-MDB writer.

Graphic-flow validation: existing mainwindow/DAO2/2 (5.11s), app build passed.
The real modal dialog creates a descending index on the UI-authored table,
reloads its actual catalog, deletes that index through confirmation and preserves
both existing rows. No new test target or broad suite.

## Primary indexes on existing native tables

Existing native TableDef.CreateIndex/Indexes.Append now accept Primary=True;
Indexes.Delete can remove a native primary index. The graphic index editor
exposes Primary and confirmed deletion. Physical primary uniqueness and NOT NULL
constraints are rebuilt atomically from complete known native declarations;
duplicate/Null existing keys fail3022/3314 without schema/data changes. A second
primary is refused3283. Rowid/value digests, non-primary indexes, triggers,
views, explicit field rules and counter state are preserved. Deleted primary
constraints release only implicit null restrictions; explicit Required and
remaining required indexes still enforce their own constraints.

Dependent declared relationships must be removed before primary deletion.
Original/imported/mixed or custom unreconstructable schemas, active transactions
and reserved counter drafts are refused. Held cursors/clones need Requery after
a successful rebuild; index bindings are checked before savepoint release.
Postcommit connection-restore failure is reported as stored/reopen, not as a
failed write. Mainwindow requires matching table/editable-query documents closed
before index editing. Existing index property setters remain readonly; this
does not close F121 or claim an original MDB writer/complete Jet locking.

App built; graphic existing target1/1 (4.30s), final DAO1/1 (1.64s). The first
DAO case setup was corrected to use supported single-row parameterized native
inserts and release its clones before testing transaction refusal. Actual DAO
checks duplicate/Null rollback, DESC primary keys, physical NOT NULL/uniqueness,
existing-key removal/recreation, dependent relation refusal, counter frontier,
BLOBs, views/triggers, zero-length rules and cursor/clone guards. GUI deletes
and recreates the actual id primary key without changing rows. No fresh broad
suite or additional target; fixed456/384/72 unchanged.

## Required indexes on existing nullable native fields

Existing native Index.Required=True now builds actual NOT NULL rules through
the same checked schema rebuild, even when the fields were previously nullable.
Existing Nulls refuse3314 atomically; data are not filled. Nonunique Required
indexes remain nonunique. Removing such an index removes only its implicit null
restrictions; explicit Required, primary keys and other Required indexes keep
their rules. Deleted physical indexes are omitted from reconstruction rather
than inadvertently restored. Ordinary index field order/directions, other schema
objects, field validation, values and counter state are preserved. Declared
relations must be removed before deleting a constraint-bearing index. Complete
Access locking/foreign index flags and in-place property mutation remain open.

Existing GUI/DAO2/2 passed (5.73s), app built. Actual GUI observes label NOT NULL
appear/disappear with Required index create/delete while keeping its primary
key. DAO proves nullable-data refusal, retry after explicit data correction,
nonunique duplicate acceptance, separate Field.Required=False metadata, physical
Null rejection/removal, original zero-length checks and unchanged counter state.
No new target/broad suite; fixed456/384/72 unchanged, F121 remains open.

Native `Index.DistinctCount` and its named DAO Property now return the live
count of distinct complete physical key tuples, including duplicates only
once, using the checked BINARY index catalog. It works for composite and
single native indexes, and the original imported Jet 4 primary index is
checked against an independent row count. The read-only Long updates when
rows change. Microsoft's [DAO DistinctCount reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/index-distinctcount-property-dao)
notes that Jet statistics can be stale after deletions or rollback; LinAccess
reports actual native cardinality rather than recreating stale values or
inventing original source statistics. Unknown/partial/collated/IgnoreNulls
indices still refuse under the existing catalog proof.

## Native single-field IgnoreNulls indexes

The detached DAO Index IgnoreNulls property and native index dialog now create
an actual SQLite partial index for an owned nullable Byte/Integer/Long or
Short Text field. The supported index is nonunique, ascending and has exactly
one field: the physical predicate is precisely `field IS NOT NULL`. A null row
remains stored in the table. The catalog matches index identity, field/order,
partial flag and exact predicate; an arbitrary partial index is not accepted.
The ordinary index lifecycle (create, delete, rename, table schema rebuild,
copy and table rename) retains the predicate. DistinctCount excludes Null.

Selecting that index on a table-type DAO recordset excludes Null rows from
navigation/Seek; clearing Index restores the full table. Same-recordset
bookmark tokens of previously observed excluded rows survive index selection
when the underlying row still exists. Setting a selected IgnoreNulls key to
Null and saving is explicitly refused before writing; clear the index first.
Non-Null inserts and edits are supported. Multi-column, unique, required,
descending, imported and ambiguous partial indexes remain outside this slice,
as do exact original Access 11.0 cursor edge-case comparisons.

Microsoft's [DAO IgnoreNulls single-field example](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/index-ignorenulls-property-dao)
shows that selecting an index with IgnoreNulls enabled omits the Null-keyed
record without deleting it. Tests cover table membership vs index membership,
Seek, hidden bookmark recovery, actual writes and rejection before a Null-key
write, physical partial indexes and predicate substitution refusal, native
metadata/lifecycle and the real desktop index-creation dialog. No new CTest or
catalog ID; F121/F054 remain broad requirements.

### Access 2003 SQL route for IgnoreNulls

`CREATE INDEX [ByN] ON [TableName] ([N] [ASC]) WITH IGNORE NULL` (with ASC
optional) now compiles to an explicit managed-index action, not executable
SQLite DDL. Database.Execute and detached/named DDL QueryDef.Execute use the
same physical partial-index and catalog mutation as the DAO Index builder.
The stored QueryDef keeps its original SQL and DDL type; RecordsAffected is 0.
`DROP INDEX [ByN] ON [TableName]` removes that verified native IgnoreNulls
index without modifying table rows. The target must be an owned physical
table with unshadowed metadata; open table Recordsets are refused.

The bounded grammar still supports only one ascending nullable owned
Byte/Integer/Long or Short Text field, nonunique, not Primary/Required.
Multiple statements, DESC, UNIQUE, missing or unproven fields and unsupported
IgnoreNulls shapes refuse without catalog/physical changes. WITH DISALLOW NULL
is a separate SQL shape, not an alias for IGNORE NULL (see below). Tests cover DAO Execute, saved QueryDef, actual VBA,
zero-valued and empty-String keys, collision and transaction rollback.
No new CTest or catalog ID. Access 2003 [CREATE INDEX](https://documentation.help/MS-Office-Access-2003/dasqlcreateindex.htm)
and [DROP](https://documentation.help/MS-Office-Access-2003/dasqldrop.htm)
syntax define the intended source route; live Access 11.0 error parity remains
open.

### Ordinary, unique, primary and required Access SQL indexes

The managed grammar also handles ordinary `CREATE INDEX`, `CREATE UNIQUE INDEX`,
`WITH PRIMARY` and `WITH DISALLOW NULL` on owned native Access tables, including
up to ten ascending/descending direct fields. PRIMARY creates the real unique
non-null primary constraint; DISALLOW NULL creates the existing Required index
constraint, optionally unique. Existing Null or duplicate data are not changed
to satisfy a new constraint: the checked schema migration refuses and rolls
back. Ordinary unique SQL indexes require structurally non-null fields unless
PRIMARY/DISALLOW NULL supplies that proof. Access 11.0 exact nullable-unique
semantics have not been assumed. The previous single-field IgnoreNulls scope
remains unchanged. `DROP INDEX name ON table` removes the checked native index
through the same DAO catalog and protected schema reconstruction, including
primary and required indexes. Explicit field Required metadata is preserved.

The compiled action is deliberately incomplete and can only be executed by
the index catalog route. For ordinary documented direct CREATE INDEX on a
legacy physical table with no Access index catalog, the executor preserves
the prior SQLite-compatible physical index behavior; it never falls back
when an existing Access index catalog would be corrupted. Existing raw SQL
syntax outside this bounded grammar is not newly claimed as Access parity.
Tests exercise actual DAO Execute, saved QueryDef, VBA, physical composite
primary and secondary index direction, SQL required/unique enforcement,
atomic duplicate/Null and outer-transaction refusal, deletion and recovery
of nullable fields with exact row/BLOB preservation. Access 2003
[reference](https://documentation.help/MS-Office-Access-2003/documentation.pdf#page=1443)
and [Microsoft SQL index reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/create-index-statement-microsoft-access-sql)
provide the original option meanings. No new CTest or catalog ID.

### Native Access SQL table creation

A checked `CREATE TABLE` statement with explicit Jet type evidence (e.g.
`BYTE`, `SHORT`, `LONG`, `SINGLE`, `CURRENCY`, `MEMO`, `LONGBINARY` or
`TEXT(n)`) uses the same native authoring route as DAO TableDefs.Append.
Other compatible explicit field types in that statement include Integer,
Double, Date/Time, sized Char/VarChar and an ordinary default-step COUNTER.
Boolean declarations `BIT`, `BOOLEAN`, `LOGICAL`, `LOGICAL1` and `YESNO`
now use DAO type 1, size 1, even in a table containing only a Boolean field.
The managed source route preserves explicit NOT NULL, enforces canonical
physical values 0/-1 and exposes a Boolean Recordset subtype. All five
spellings were exercised through saved DDL QueryDef and standalone Execute;
explicit True/False inserts, updates and rollback are tested. Generated physical
CREATE TABLE definitions remain on the internal compiler route so their existing
CHECK clauses survive schema reconstruction. This does not
claim Access 11 implicit defaults or ALTER COLUMN Boolean parity. See the
[Microsoft Jet type synonyms](https://learn.microsoft.com/en-us/office/vba/access/concepts/error-codes/comparison-of-data-types)
and [Access 2003 datatype reference](https://learn.microsoft.com/en-us/previous-versions/office/aa195829(v=office.11)).
The source statement may declare field NOT NULL and named inline or
multi-field PRIMARY KEY / UNIQUE constraints. Unique-only constraints
require explicitly non-null or primary-key members. The native table,
field and index metadata are created atomically, not inferred from SQLite
affinity. Physical length, integral range, canonical dates, single precision,
existing native Currency representation and binary/text constraints are
checked by the existing table builder. The result is a normal editable
TableDef available after reopening a project; RecordsAffected is zero.

The SQL adapter intentionally does not claim complete CREATE TABLE grammar.
Ambiguous legacy declarations without explicit Jet type evidence retain the
existing SQL route. The bounded managed route refuses unsupported clauses
rather than creating deceptively typed tables. Foreign keys, named NOT NULL
constraints, compression, defaults, nullable unique semantics, custom
Counter seed/increment mixed with these types, Boolean default semantics and
DECIMAL DDL across DAO versus ADO/ANSI-92 modes remain separate work. Existing
authoring and counter paths are not removed. Local Access 11.0 comparison
of field defaults, collation, exact error numbers and the entire DDL grammar
remains open. Reference: [CREATE TABLE](https://documentation.help/MS-Office-Access-2003/dasqlcreatetable.htm),
[CONSTRAINT](https://documentation.help/MS-Office-Access-2003/dasqlconstraint.htm),
[SQL type synonyms](https://documentation.help/MS-Office-Access-2003/dasqlequivalentdatatypes.htm).

### Native SQL column changes

A checked local `ALTER TABLE ... ADD COLUMN` with a supported explicit field
shape now goes through native Fields.Append on owned tables; an unrelated
`DROP COLUMN` goes through Fields.Delete. Named/temporary/shadowed sources and
unproved catalog shapes are not treated as native. A plain supported ADD/DROP
on a legacy physical table without an Access catalog retains its raw SQL
behavior when the declaration is not explicitly Jet-specific. Physical DDL
emitted by the native builder stays separate from the public managed plan.

ADD creates nullable fields with NULL in existing rows (NOT NULL only on an
empty table; no guessed backfill). DROP preserves all retained values and row
identities, and refuses index/relation/counter dependencies. The previously
verified exact single-key IgnoreNulls predicate is allowed when unrelated to
the dropped field, not arbitrary partial indexes. ADD and DROP check the
before/after row digest and all existing index identities within a savepoint.
ALTER COLUMN supports checked existing native Text capacities and lossless
numeric type changes through the native field property migration. Missing
NOT NULL does not authorize relaxing an existing Required property. Lossy
conversion, populated ADD NOT NULL, compound clauses, opening a table cursor
while mutating its schema, and unproved partial-index predicates refuse.

The regression composes CREATE, index creation, saved ADD QueryDef, VBA
DROP/ALTER, exact binary values, nullable index membership, rollback and
legacy SQL. This does not claim general Access 11 backfill/default/error
semantics, arbitrary constraints or lossy conversions. Access 2003 syntax:
[ALTER TABLE](https://documentation.help/MS-Office-Access-2003/dasqlaltertable.htm).

The pinned SQLite 3.54 backend declares a result column for `ALTER TABLE ADD
... NOT NULL` even when an empty table is altered successfully with no returned
rows. The native builder explicitly checks emptiness and accepts only this
internal DDL result descriptor (no actual row and no query error); general
DAO Execute SELECT/RETURNING refusal is unchanged. The regression inserts an
explicit required value after the operation and rejects an omitted value.

### Named Access SQL constraints

Checked local `ALTER TABLE ... ADD CONSTRAINT name PRIMARY KEY (...)`,
`UNIQUE (...)` and `NOT NULL (...)` use the existing native Primary, Unique
and Required index lifecycle. The corresponding named inline or table-level
`NOT NULL` form is also accepted in checked typed CREATE TABLE. Explicit
field-level Required metadata survives the drop of a constraint, while
columns required only by the dropped constraint become nullable again.
Duplicate/Null existing data are not changed to force a new constraint;
ordinary unique constraints still require checked non-null members.

`ALTER TABLE child ADD CONSTRAINT name FOREIGN KEY NO INDEX (...) REFERENCES
parent [(...)] [ON UPDATE CASCADE] [ON DELETE CASCADE]` creates an actual
native enforced relation with the original named, ordered field mapping.
Omitted parent fields use the checked matching primary key. The explicit
NO INDEX form preserves existing child indexes; default automatic foreign
index creation/naming is deliberately not assumed. Existing relation type,
parent uniqueness, exact storage and row preservation checks apply. The
checked non-null unique child determines the native one-to-one flag. A
nullable unique child, self-link, SET NULL action and ordinary FOREIGN KEY
without NO INDEX remain unverified. DROP CONSTRAINT resolves an owned
primary/unique/required index or an owned enforced relation on its child,
not an arbitrary ordinary index, imported relation, or ambiguous identity.
Related-key dependency checks and rollback remain active. This route does
not claim full Access 11.0 error/catalog or automatic foreign-index parity.
Reference: [Access 2003 CONSTRAINT](https://documentation.help/MS-Office-Access-2003/dasqlconstraint.htm).

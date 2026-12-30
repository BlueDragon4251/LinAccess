# Copy standalone imported Jet 4 tables

The usual database navigator Copy action and same-project DoCmd.CopyObject
can now copy a bounded standalone imported table in addition to an
authored native table. The original source table stays unchanged; the
target has its own table name, preserved row identity and actual stored
values. The native application can read and edit the copied records
independently.

The imported branch reconstructs the known MDBTools import DDL from the
exact field declarations, verified index catalog, physical declared type,
primary-key order, source default literal, text capacity, required and
zero-length constraints, and exact Currency/Decimal storage. It compares
this reconstruction against the actual SQLite schema before creating the
target, then rechecks the new physical schema, index catalog and complete
row-value digest. Currency tick and encoded Decimal representation are
never converted through native REAL. Source field metadata remains source
metadata; the copy does not invent DAO-native declarations. Independent
format/caption/description property identities are regenerated. The copied
logical indexes have independent physical names. The original field
declarations, row values and constraints must remain unchanged.

The scope refuses unproven AutoNumber/other generated values, relationships,
custom triggers, unproven fields, mixed native/imported declarations,
ambiguous destinations or stale table metadata. The operation has no
silent schema reconstruction or omitted relationship. Structural changes
to original imported field metadata still require further support; exact
Access 2003 allocator/linked-table copy and Windows comparison remain open.

Verification exercises the actual native navigator with a synthetic
imported table and independent Currency edit; the pinned original Kassa
coin journal has 27 fields, seven rows, eight exact Currency columns,
a source literal default and one index. Its actual disposable copy is
edited independently by DAO and the source is unchanged after rollback.

Normal DeleteObject and the explorer Delete action also accept local imported
tables with readable metadata (including independent copies), through the
existing DAO schema transaction and normal confirmation. ACE attachment
snapshots and open datasheets remain protected.

Verified managed Long counters from Jet imports retain their exact allocator
witnesses, with source and destination DDL reconstructed separately and the
new generator default bound to the target identity. The exact legacy observer
pair is preserved where its stored frontier is present; unknown triggers
remain refused. The pinned original article-number table has 1000 rows and
is exercised with a separate DAO AddNew allocation, preserving both original
frontiers and rolling back only the test copy. This does not claim Windows
Access clipboard/allocator seed parity.

Ordinary rename of a standalone imported table without a generated counter
now uses the exact same DDL witness, checks before and after the native
physical rename and preserves its field declarations, index catalogue and
all rows without reconstructing records. The existing native rename workflow
invalidates stale field handles. Boundaries remain for relationships, counters,
custom triggers and unavailable or conflicting source/destination metadata.
The navigator and direct TableDef.Name are exercised, including collision
refusal, exact original Kassa metadata and independent copy removal.

The full original project includes managed temporary query views, including
unresolved expressions. Rename refreshes and temporarily removes only the
tracked view catalogue inside the same schema savepoint, then reconstructs
it from unchanged saved SQL. Main and unowned temporary views are not
dropped; failure rolls back the view catalogue and its connection registry.

Ordinary field rename is also available for proven fields of a standalone
non-counter imported table through DAO Field.Name and the existing field
editor. Exact before/after DDL, the full typed values, original declaration
properties and updated verified index column names are checked. The same
managed-query-view reconstruction protects unrelated unresolved Access views.
Other imported field property changes remain outside this bounded operation;
relations, unproven fields and custom triggers are refused. Generated field names require exact allocator rebinding.

Ordinary rename of proven standalone imported managed Long counter tables
now rebinds the generator and exact managed/legacy observer identities to
the new physical name. In the schema transaction, a scratch table is
created from the independently reconstructed destination DDL and every
rowid and typed value is copied explicitly without allocating any ID.
The stored Jet and legacy frontiers, increments, indexes, field declarations
and datasheet setup are preserved. No custom trigger or relationship is
silently omitted. The original 1000-row article-number source copy is
renamed, a custom trigger refusal is exercised, and the next generated ID
is verified against the unchanged source frontier. Ordinary non-generated fields on counter-bearing imported tables can now be
renamed with the same exact DDL checks and additional unchanged frontier,
trigger and increment proof. The actual copied article-number table's Long
field and the generated ID are renamed. For a generated field, the exact
destination DDL is reconstructed after SQLite propagates field identifiers;
its bound default and observer identities are recreated with the new field
name and unchanged frontier/increment metadata. The renamed copy still
allocates its next ID independently. Duplicate names remain refused.

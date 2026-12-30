# Direct native form recordset field reads

Me.Recordset.Fields exposes actual loaded table/query result fields by name or
ordinal, Count, Item, default indexing and For Each. Direct recordset default and
bang reads use those same live fields. Native DAO.Field/Fields identity and named
Index arguments use the existing binder. This is a read-only native facade, not
an editable DAO dynaset or a claim that a query is updateable.

A held field reads the form's current stored row after normal bookmark/selector
navigation. Values come from the actual loaded typed snapshot; unsaved widget
or record-field drafts remain separate until saved. An unavailable current stored
row raises 3021. Snapshot replacement on Requery invalidates held fields and
collections with 3420; reacquiring Fields uses the new snapshot. Closed/destroyed
forms reject further reads with 2450. Independently held RecordsetClone cursors
retain their documented separate lifetime.

Name, Type, Size, OrdinalPosition, Value, FieldSize and GetChunk delegate to the
actual native DAO snapshot. Unsupported/unprovable metadata remains an explicit
error, including frozen-source Attributes. DataUpdatable is False because this
facade has no field-write path. Values preserve native typed Null/numeric/text/
binary representations; binary GetChunk uses actual bounded bytes. Field writes,
AppendChunk, Properties and unsupported direct-recordset navigation remain errors.
Field reads do not save the form or navigate any clone. GetChunk argument scalar
defaults are resolved before rechecking the live source and positioning the
snapshot; indexed field lookup rechecks form lifetime/source after index coercion.

The existing navigation fixture exercises actual VBA Fields(Index:=...), bang
reads and typed For Each, held-field navigation, blocked unsaved edits, stale
source rejection, closure, read-only SELECT rows and actual BLOB/partial bytes.
Validation results and any correction are recorded in handoff/progress. F054/F160
remain open for full editable recordsets, concurrency/locks and Access oracle.
No new CTest or catalog ID is introduced.

## Owned physical field metadata in live recordsets and clones

The read-only limitation above has since been narrowed by the documented
direct physical Edit/AddNew/Delete and LongBinary scopes in
FORM_RECORDSET_CLONE_RUNTIME.md. Independently positioned clones remain
read-only. A new complete physical-table snapshot can now capture proven own
native field declarations in addition to the actual stored rows.

The metadata source is accepted only for an unambiguous main physical table
directly bound to the form, not a query or linked subform, with the same
SQLite schema version as the loaded rows, no TEMP shadow, and an exact
ordered column/type match. Only owned native field declarations supply
SourceTable, SourceField, Type, Size, Required, AllowZeroLength, DefaultValue,
ValidationRule and ValidationText. No imported, unknown, projected or
attachment field declaration is fabricated. Existing generic snapshots do
not gain physical provenance. Field properties remain read-only; the live
facade does not hand out a writable TableDef or property collection.

Live metadata reads are tied to the same snapshot family as the field.
Requery after a genuine rule change replaces that family; previously held
live fields refuse with 3420, newly acquired fields report the new rule,
and earlier independent clones retain the captured old metadata and rows.
Actual tests cover native Text size/Required/AllowZeroLength, numeric
validation/default/source, exact Currency defaults, VBA field-property
reads, read-only assignment refusal, the old/new snapshot distinction and
an unowned BLOB whose provenance and rule remain unsupported. No live
Access 11.0 oracle or complete F054/F160 claim.

## Proven editable query field provenance

The physical snapshot metadata capture also accepts the existing checked
editable single-table query projection, including partial/reordered aliases,
original query criteria/order and proven bound parameters. The exact source
and schema are re-proved before capturing declarations; if this proof is
unavailable, existing row snapshot reads remain possible without new
metadata. Each distinct visible field must map to a distinct physical
field with a matching stored type. Only owned native field declarations
provide the metadata. Generic or unowned snapshots do not infer it.

Actual native tests distinguish visible Name=qty from physical SourceField=label
in a parameterized query whose hidden numeric qty is the predicate and sort
field. DAO/VBA reads get the physical Text field's Type, Size, Required,
AllowZeroLength, ValidationRule and ValidationText rather than the hidden
number's attributes. Clone metadata is read-only. Requery after a genuine
physical ValidationText change invalidates held live field objects (3420),
refreshes newly acquired fields and leaves older clone declarations intact.
An unowned raw alias still refuses physical rule and origin metadata.
This does not expose a writable TableDef, generic query metadata or a full
Access 2003 reference claim.

## Proven imported Jet field declarations

The same exact physical column/type mapping now allows the independently
verified original Jet field declarations captured by the importer. Live
Form.Recordset and RecordsetClone expose SourceTable, SourceField, Type,
Size, individually proven Required and AllowZeroLength, and the original
DefaultValue expression (including proven absence rather than synthesized
Boolean storage defaults). This works even when the form's current
recordset is empty. Source aliases require the existing editable-query
projection proof. Missing/unproven metadata, unknown types, attachment
keys and generic query snapshots do not gain additional metadata. Imported
ValidationRule/ValidationText and Attributes remain unproven here and are
not synthesized; this does not add table-definition mutation or full
Properties enumeration.

The pinned Access 11 inventories independently verify all 316 Kassa and
9 Keks fields on frozen physical snapshots and independent clones, with
original type, size, source names, defaults, and 388 field constraints.
Both complete exact-source diagnostics passed, preserving all prior
lookup and default tests. The unchanged original empty Kassa Münzliste
form also exposes the three selected physical DAO declarations through
its real live Recordset and Clone. Its date-linked sums, original coin
normalization and transaction rollback still pass. The local desktop,
DAO, core, format and table-import tests pass (5/5, 72.41 seconds).
The fixed catalogue remains unchanged; no new CTest or full Access
2003 parity claim.

## Named read-only snapshot Field.Properties

For a proven mapped physical field, named display and presentation properties
are captured with the same snapshot as the field declarations. The field
does not acquire a mutable TableDef; the original/native captured property
identity and supported metadata remain read-only. Complete enumeration and
Count are still explicitly unsupported, as is inferring transient live
editor DataUpdatable through the captured collection (use the actual Field
member for that state). Generic snapshots without declaration proof refuse
Properties; unknown metadata and unproven original inheritance/Type flags
are not synthesized. A changed visible type invalidates captured properties.

A live form's Properties collection and returned Property objects also
check the owning form and snapshot on every operation. Requery invalidates
held live objects (3420); a separate clone retains its captured caption and
old snapshot independently and rejects access after its own Close. Closing
the form invalidates the live property (2450). A real parameterized native
alias regression executes VBA Properties("Caption").Value, preserving the
physical field caption rather than the similarly named hidden field, with
actual table caption changes, read-only refusal and old/new snapshot tests.
Both pinned original source inventories independently verify all 472 known
presentation properties through frozen and clone Fields, with actual
original values and rejected writes. Local exact-source tests, focused
native query lifecycle test and five existing local regressions pass
(79.22 seconds for the latter). No new catalog or CTest count.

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

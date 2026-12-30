# Editable native copies of imported Access 2003 query SQL

Select an imported query source in the database navigator, choose the
copy action (or the context-menu action "Bearbeitbare SQL-Kopie erstellen"),
and give it a new name. The copy is a native query: its SQL can be edited
using the existing query designer or DAO QueryDef.SQL. VBA
DoCmd.CopyObject with an omitted destination database and acQuery
also creates the independent copy.

The supported source is one unambiguous archived access-query-sql
source_only artifact with a verified-format database SHA-256 and exact
UTF-8 SQL bytes. The operation captures its original ID, name, database
hash and SQL bytes hash and rechecks them inside a savepoint after the
name dialog. It rejects ambiguous/replaced sources, inherited name
collisions, physical or temporary table/view conflicts and orphaned page
settings. The original source remains unchanged; the native copy
stores its provenance and can change independently. No SQL, actions,
events or macros execute merely because the copy is saved.

The native SQL draft copies the exact original SQL, and any already
saved native datasheet page setup, not arbitrary Access QueryDef
properties, arbitrary implicit form-parameter bindings, original designer geometry, source object dependencies or
execution guarantees. Unsupported SQL may be preserved and repaired
as a draft. The original is never silently replaced or redirected.

Verification covers the actual navigator, edited native SQL, VBA
CopyObject, stale source and collision refusal, DAO result counts, and
the real Access 11 Kassa qryMaxReNr query from the pinned user handoff.
The original query and independently edited native copy are compared
against physical-table aggregate results on a disposable rollback
project. Exact Windows Access 2003 comparison remains outstanding.


## Exact original QueryDef metadata on unchanged SQL

A native copy can expose the Access 11 source Type, complete field
declarations (type, size, source table/field) and exact parameter
inventory when its SQL still matches its recorded source hash and the
unique archived source plus matching metadata receipt is independently
validated. The owned query remains independently editable, even when
the original compiler cannot execute the SQL; unsupported execution
continues to fail. The metadata receipt is never an execution grant:
declared parameters use only reconciled native compiler bindings.
Implicit form-reference parameters may be inspected but cannot gain an
explicit native value binding merely through copying.

When the copied SQL changes, the original source or sidecar becomes
ambiguous/unproven, or provenance doesn't match both source and copy,
native metadata inference applies instead; unsupported values remain
refused. Existing Field and Parameter handles reject changed
declarations through the normal source/generation checks. Source
archives remain untouched. Tests cover exact metadata, mismatched
provenance, changed source, invalidation after edits, supported
declared-parameter execution and unsupported crosstab inspection.
Two actual Kassa queries verify the copied original field metadata and
implicit parameter inventory, with an independent edited aggregate and
rollback on the original disposable project.

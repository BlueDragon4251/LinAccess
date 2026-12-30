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
properties, parameter metadata inferred only from the original DAO
receipt, original designer geometry, source object dependencies or
execution guarantees. Unsupported SQL may be preserved and repaired
as a draft. The original is never silently replaced or redirected.

Verification covers the actual navigator, edited native SQL, VBA
CopyObject, stale source and collision refusal, DAO result counts, and
the real Access 11 Kassa qryMaxReNr query from the pinned user handoff.
The original query and independently edited native copy are compared
against physical-table aggregate results on a disposable rollback
project. Exact Windows Access 2003 comparison remains outstanding.

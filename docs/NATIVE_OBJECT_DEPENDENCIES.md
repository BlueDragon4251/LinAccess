# Native object dependencies (read-only)

Select a native table, query, form or report in the Navigator, then choose
**Objektabhängigkeiten anzeigen** in its context menu or the View menu.
The dialog lists observed direct data-source references in both directions;
missing and ambiguous names are explicitly marked. Native form RecordSource
names and the direct FROM/JOIN references of bounded native SELECT statements
are collected from saved definitions. Name resolution uses the physical table
and native/archived query catalogs, not execution results. No query is prepared
or run, no generated query view is installed, and no catalog entry is changed.

This recognizes a single SELECT scope with an explicit FROM and JOIN relations,
including common parenthesized Access joins. It is not a full SQL dependency
parser: subqueries, unions, action queries, comma-source lists, external
sources and unsupported shapes are not treated as proven dependencies.
Unexamined native definitions are counted and an unexamined selected source
is identified. VBA, macros, imported definitions, control expressions, nested
form/report references and indirect dependencies are outside this view. A
lexically observed reference is not proof the query executes successfully.

Tracking is deliberately distinct from Name AutoCorrect. Renaming a saved
query does not silently rewrite form/report sources, SQL callers, VBA or
macros. Broken direct sources are visible after such a rename. The explicit separate Navigator action **Umbenennen + direkte Datenquellen
korrigieren** performs a bounded native query rename with atomic correction
of exact named native form RecordSource bindings and single-source SELECT
references of native form/report/query definitions. Normal Rename (including
VBA/DAO Rename) remains unchanged. The explicit correction replaces only the
source token in the actual saved SQL, preserving other literal text, VBA and
macro definitions; stale visual designer metadata is removed only for changed
sources. Qualified old-name fields, joins, nested/complex sources, imports,
macro names and VBA are not rewritten. Stored revision and project guards,
closed query/form/report documents, ambiguous source-name refusal and the
existing DAO savepoint protect the whole operation against partial writes.
No Access 2003 automatic name-map persistence or exact Windows UI parity is
claimed.

The existing native GUI acceptance test authors a saved SELECT, a bound form,
a report based on the saved query, and a macro caller. The actual dependency
dialog shows the physical table and both native bound designs, with the
macro explicitly outside scope. A rename preserves the saved caller bytes
and shows the missing source in each bound design. After restoring the name,
the reopened form reads the original row and the report counts four records.
The original composed project persists unchanged after removing scratch
objects. Local mainwindow_documents: passed (29.02 seconds).

The extended GUI acceptance also exercises the explicit corrective rename:
form RecordSource, report FROM and the direct query FROM are moved to the new
name. A matching SQL string literal, the form's actual Form_Load VBA text,
the separate macro caller and qualified query remain unchanged. After the
correction, the real opened form reads the original note and its Load event
sets the original tag, and the report counts four records. Local
mainwindow_documents passed again (28.86 seconds). No complete Name
AutoCorrect scope or Windows Access 2003 result oracle is claimed.

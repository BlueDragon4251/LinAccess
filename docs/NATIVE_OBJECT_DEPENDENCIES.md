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
macros. Broken direct sources are visible after such a rename. Supporting
optional bounded reference correction is separate from this inspection step;
no Access 2003 name-map persistence or exact Windows UI parity is claimed.

The existing native GUI acceptance test authors a saved SELECT, a bound form,
a report based on the saved query, and a macro caller. The actual dependency
dialog shows the physical table and both native bound designs, with the
macro explicitly outside scope. A rename preserves the saved caller bytes
and shows the missing source in each bound design. After restoring the name,
the reopened form reads the original row and the report counts four records.
The original composed project persists unchanged after removing scratch
objects. Local mainwindow_documents: passed (29.02 seconds).

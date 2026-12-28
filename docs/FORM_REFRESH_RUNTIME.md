# Native Access 2003 Form.Refresh

A clean, complete direct-table or proven native editable single-table
query form with an existing current record supports
`Me.Refresh`, object-model `Form.Refresh`, and the active form command
`DoCmd.RunCommand acCmdRefresh` (18). The implementation preserves the
existing physical record identities, selection, filter membership, order
and held snapshot/bookmark family. It retrieves the values of those rows
only, using the checked main-table source and a parameterized SELECT.
Existing records now outside the original filter remain in the displayed
set; new records do not enter until explicit Requery. A changed schema,
column identity, invalid/colliding identity or interrupted read refuses
before publishing the replacement values.

The existing current row's controls are reloaded, the held native
RecordsetClone values are refreshed and the form's Current event runs once
on successful Refresh. A nested Refresh is refused. No automatic interval
or new-row, linked-subform, arbitrary read-only query/datasheet or truncated-source
behavior is claimed. Pending edits are preserved with a refusal rather than
saved/discarded implicitly. If a previously displayed physical row has
disappeared, the bounded implementation refuses atomically (3167; use
Requery); it does not yet render Access's deleted-row placeholders.
Exact Access 11.0 dirty-save behavior, rowid reuse and error/timing oracle
remain open.

Native test uses two independent SQLite connections to a disposable file:
one changes existing rows to values both inside and outside the filter,
inserts an unrelated new row, then the actual VBA Refresh updates the
visible data and preserves old membership and a held clone bookmark.
Actual Current events are counted through SQL. Dirty draft refusal leaves
both the typed draft and independent database update intact. Undo followed
by the VBA Refresh command retrieves the new value. Deleted-row refresh
refuses without partially updating earlier rows; explicit Requery adopts
the new source membership. A separate schema change refuses. No original
fixture data is modified.

Archived Access 2003 references:
[Refresh](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221562(v=office.11)),
[Current event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211356(v=office.11)),
[RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11)).

The standalone native form navigator also exposes a compact reload-icon
button with German accessible name and tooltip, outside the keyboard tab
sequence. It uses the same bounded Refresh implementation, not Requery.
The native widget test clicks the button to see a change made through the
second database connection. A later click with a pending edit displays
save/undo guidance; the typed draft and Current event count remain unchanged.

Native editable single-table query forms use their checked physical field
projection, retaining visible alias names, parameter bindings and the
original ordering and row membership. The physical mapping, source SQL and
schema generation are checked before and after the read. The query's
predicate is not rerun by Refresh. The actual native query test changes an
existing row so it no longer meets its original parameterized predicate,
changes an alias-shadowed text column and exact Currency value, changes the
relative sort order and inserts a new row from the second connection.
The widget refresh preserves the held clone and bookmark, alias values,
exact Currency ticks and original order; Requery adopts the new selection.
A changed saved query definition is refused without replacing displayed
values. Arbitrary joins, unproven query writes and read-only synthetic
identity sets remain outside this bounded implementation.

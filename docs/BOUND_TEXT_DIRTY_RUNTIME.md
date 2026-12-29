# Bound TextBox Dirty event (Access 2003)

Native directly editable form text boxes preserve the imported `OnDirty`
binding and execute the declared procedure (or supported event binding) on
the first direct keyboard edit in the current control edit episode, after
the existing form-level Dirty handling and before Change. Native authoring
preserves the declared event; the runtime TextBox `OnDirty` string is
readable/writable. An unbound text box or a VBA Value assignment does not
dispatch this new control event. The accepted Value remains available while
the editor holds the pending Text, and subsequent keystrokes in that episode
do not dispatch Dirty again. Accepting/undoing the control or reloading the
record starts a new episode. Cancellation restores the record draft and
suppresses Change for the rejected input.

The independent GUI test types real text, checks one Dirty event with the
prior accepted Value and first pending Text, cancels and retries, verifies
database state, and exercises the runtime binding override. The pinned real
Access 11 handoff opens unchanged frmArtikel, chooses an actual article
through the visible name search, and types a temporary description. Its
unchanged Bezeichnung_Dirty copies the accepted description into the
original BezeichnungTmp control; undo restores the original article and the
complete table digest remains unchanged. The later exact original search
and new-record checks remain in the same corpus.

This is a bounded implementation, not full Access 2003 event ordering.
ComboBox Dirty, programmatic Text assignment, arbitrary nested data sources,
and cross-object event-order parity still need separate implementation and
an Access 11 oracle. Existing Form_Dirty behavior is not replaced.
See [Access 2003 Dirty event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211370(v=office.11))
and [OnDirty](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213734(v=office.11)).

## Buffered ComboBox and alternate text editing (29 December 2026)

The common bound-control dispatcher now covers editable ComboBox text input,
including a focused VBA Text assignment, in addition to the TextBox pathways.
Native ComboBox authoring preserves the declared event and its OnDirty
property supports the same bounded runtime override as TextBox. Direct Value
assignments do not dispatch the control Dirty event. Verified real GUI tests
cover the prior accepted Value and first pending Text, once per edit episode,
successful commit, cancellation without Change, Undo, retry and disabled
binding. The ComboBox test uses actual native editor input; popup-only
selection, noneditable combinations and full Access 11 ordering remain
separate compatibility requirements.

TextBox VBA Text assignment, Ctrl+' copying the previous record's field,
and accepting the native Shift+F2 Zoom editor also dispatch the buffered edit
event. Zoom may close before the windowing backend restores native focus.
During the synchronous accepted Zoom edit only, Text can read that same
logical editor if no other widget has focus and no modal window is active.
The property remains focus-restricted outside that scope; no global or
persistent exception is installed.

The native tests use real previous-field and modal Zoom entry points and
verify the old Value, exact pending Text, unchanged database until acceptance,
and record rollback. The exact original frmArtikel Bezeichnung Text path
changes a neutral temporary sentinel through the unchanged Dirty procedure,
then undoes the draft; the complete original article digest remains intact.
The independent exact cash, search, number helper and synthetic insert/rollback
tests remain in place. Cross-object order and all complex Lookup/ComboBox
popup paths are still open; no Access 11 Windows oracle is claimed.

# Native Form.RecordsetClone

RecordsetClone returns an independent existing native DAO snapshot cursor over
the form's actually loaded filtered/sorted record source. It works for direct
tables and read-only SELECT forms. Moving/searching the clone does not navigate
the form; assigning its Bookmark to the form uses the normal save/cancel and
Current-event navigation path. Separate property reads return separate cursors.

The property takes no arguments and is read-only (450 / 383). Reports, unavailable
sources, truncated results and closed forms retain the existing explicit errors.
Clones are read-only: this does not implement editable Form.Recordset or writable
query support. Supported existing Clone/Find/Fields/Move/Bookmark behavior and DAO
transaction restrictions apply. A Requery starts a new bookmark family; already
held clones keep their prior snapshot. Independently held clones can outlive the
form, while new property access through the closed form fails 2450.

The existing navigation fixture now exercises actual VBA Set rows=Me.RecordsetClone,
independent table cursors, cancellation/save navigation, read-only sorted SELECT
clones, empty-query BOF/EOF, stale-bookmark rejection and closure. One bundled
existing layout/GUI check passed 2/2 (12.40 / 14.29 seconds). No new test target,
full-suite/Windows oracle or refreshed installer proof is claimed. This extends
F054/F160; their complete requirements and catalog 456/386/70 stay unchanged.

## Live Form.Recordset: navigation and find

Access 2003 distinguishes the live Form.Recordset from an independent
RecordsetClone: advancing the former also changes the record displayed by
the form. The native facade now supports bounded stored-record navigation
with MoveFirst/Last/Next/Previous, relative nonzero Move and Move from an
explicit StartBookmark, and all four Find methods. A successful search or
movement resolves a bookmark from a temporary independent cursor using
the loaded record source; the native form then performs its existing
save/validation/Current-event navigation. The form-associated NoMatch
state is available on repeated property access. A no-match result leaves
the displayed record unchanged. BOF/EOF on an empty source and ordinary
stored positions, and zero-based AbsolutePosition and Bookmark assignment
to an existing record, are supported.

The former Form.Bookmark path now also checks the actual token after save
rather than the old ordinal: saving a sorted form can move a record to a
different position. A missing/stale target is not replaced by a different
row or the new-record slot. A cancelled save still keeps the form draft;
events that redirect navigation are not reported as the requested success.
The independent clone remains independent. Direct live field writes,
recordset replacement, bare Move 0 as a live form refresh, new-record
boundary transitions, requery and edit methods remain outside this scope.

The existing form-layout regression reproduced the prior unsupported
live Find (3251). The new native callback tests include actual VBA named
Find/Move arguments, Current events, the held typed Fields facade,
no-match across separate property reads, moving to/from valid bookmarks,
cancelled BeforeUpdate preserving input, a sorted save that changes the
target's ordinal, read-only SELECT forms, empty results and old token
invalidation on Requery. Three targeted GUI/form CTests passed (79.02 s);
the extended layout case then passed again (34.27 s). Original fixture
bytes are unchanged. This implements the bounded live cursor contract
under F054/F160 and does not claim full editable Form.Recordset parity.

Access 2003 reference:
https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11)

## Current-row-only live Move 0

The live form Recordset now accepts Move 0 without StartBookmark, including
an explicitly omitted (Missing) second argument, on a clean direct-table
form with a complete stored current row and a proven non-NULL primary key.
Unlike Form.Refresh, this re-reads only the current physical row. The same
query binds its retained row identity and exact observed primary-key tuple,
including storage class and binary text comparison. The loaded membership,
ordering, bookmark family and independently positioned snapshot clones
remain intact. Only the current row's values in those snapshots are replaced;
no other row is re-read. No navigation or synthetic Current event is issued
for the same row. This is measured native behavior, not an Access 11.0
event-order claim.

An unchanged physical row is required: deletion, changed primary-key tuple
or reused rowid with a different key is refused as error 3167. No-key forms,
projected/linked sources and new-record slots remain outside this scope.
A pending user control draft is not silently discarded or saved by Move 0
(error 2501). This differs from the documented pending DAO Edit/AddNew
behavior; editable live Form.Recordset is still not implemented. The bare
Move 0 limitation in the earlier section is therefore superseded only for
these clean, proven direct table forms.

References: [Access 2003 Form.Recordset](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11))
and [later DAO Move documentation](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-move-method-dao),
which describes zero movement as a retrieval of the current underlying row.

The actual form regression uses VBA Me.Recordset.Move 0, peer edits,
held clones and a Current-event audit. Both filtered row membership and
other-row cached values remain unchanged until ordinary Form.Refresh.
A separate composite NOCASE primary-key fixture proves exact Currency
units, empty Text rather than NULL, two actual binary bytes, and successful
current-row refresh even when the other cached row has disappeared.
Full Refresh then refuses the missing member; case-only primary-key changes
and replacement at the same rowid are not adopted. The no-key and pending
draft paths explicitly refuse. The three existing local CTests passed in
117.01 s (mainwindow_documents 73.54, form_current_record 1.91,
access_2003_layouts 41.56); the extended keyless/BLOB layout test passed
again in 44.11 s. All four original MDB/Bridge fixture checksums match.
F160 remains a broader open requirement; no new CTest or catalogue count.

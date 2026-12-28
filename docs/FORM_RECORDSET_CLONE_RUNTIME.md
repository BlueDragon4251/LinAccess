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

# Native direct-table DataEntry

SaveAsText DataEntry metadata and native VBA Me.DataEntry/unqualified DataEntry
now select a real direct-table entry session. Existing rows are excluded by a
bound SQL rowid predicate, not a display-only flag. Rows inserted by this form
remain in its session; successful key changes update their identity and committed
native deletion removes the session identity. The session is bounded to 10000
saved rows, matching the native materialized-form limit.

DataEntry has an effect only with AllowAdditions=True. Changing AllowAdditions
rebuilds the effective view after checked saving. Switching DataEntry=False saves
the current record, removes active filter/sort state and restores all source
rows; a new True transition starts a fresh entry session. Complex OR filters are
grouped before combining the session predicate. VBA property routes preserve
checked Boolean/Null handling; cancelled validation retains the previous mode.
acFormEdit overrides imported DataEntry to False. Native acFormAdd now starts
this direct-table entry session; see FORM_DATA_MODE_RUNTIME.md.

Existing native GUI regression starts with pre-existing rows, performs real
keyboard inserts and a primary-key update, checks the session recordset against
physical SQL counts, switches through native VBA, removes filter/sort and checks
AllowAdditions dependency. It also covers OR-filter isolation and unqualified
VBA DataEntry reads. Desktop build and form_current_record pass (0.60 s). No new
CTest target, full-suite or package rerun for this increment.

Writable query/join entry sources, arbitrary external SQL/rollback/rowid reuse,
all requery/filter/event/window combinations and exact Access 2003 session
reference behavior remain open. Unsupported active non-table sources fail
explicitly before native opening. This is a UI/data-session policy, not database
authorization. The last grouped 48/48/package evidence covers 992d082; later original-fixture
checks are recorded separately in PROGRESS.md.

Reference: https://learn.microsoft.com/en-us/office/vba/api/access.form.dataentry

## Scoped live Form.Recordset in a direct entry session

A native flat, unfiltered and unordered direct DataEntry form with
AllowAdditions now supports real live DAO Recordset.AddNew, Edit, Update,
CancelUpdate and Delete under the form's existing permissions. Every
loaded physical identity must match the complete set of rows committed
in this entry session; newly committed DAO inserts add their actual
identity to the session, and successful DAO deletes remove it. Ordinary
Requery keeps only the session's surviving records. A stale membership
set after independent deletion refuses further DAO writes instead of
broadening scope. Deleting a row retains the normal deleted-position
marker until navigation, and the original rows hidden by DataEntry are
not treated as editable session records.

The scoped runtime requires an ordinary direct keyed source, no active
filter/sort or linked child, and no arbitrary table triggers or
self-referencing mutation cascades that could affect unobserved pre-entry
rows. Filtered/ordered or query-backed entry sessions, external rowid
reuse and Access 11 event/cursor equivalence
remain separate. Actual form VBA and native DAO tests create, edit,
cancel, delete and requery a session including exact Currency, verify
unrelated existing rows, refuse a trigger and an externally invalidated
session, and restore pre-existing visibility on leaving DataEntry.


## Independent DAO RecordsetClone

The same direct-table entry scope supports an independently positioned
writable RecordsetClone, including AddNew on a fresh empty session,
Edit/Update/CancelUpdate and Delete. The first clone insert does not
navigate the live form away from its blank new-record slot. A clone can
explicitly select its LastModified bookmark and edit other saved session
rows even while the live form remains on that clean slot. Live form
drafts and stale clone generations still refuse writes. Inserts and
deletes update the shared entry membership only after the physical
operation succeeds, so Requery and mixed live/clone operations retain
the same scope. Existing rows outside the session remain untouched.

Actual native form VBA and DAO tests verify independent bookmarks,
exact Currency, mixed live/clone operations, cancellation, hidden-row
trigger refusal, stale snapshots and external invalidation. The same
limits on entry membership, direct flat sources and form permissions
apply. This does not claim Windows Access 11 cursor/event equivalence.

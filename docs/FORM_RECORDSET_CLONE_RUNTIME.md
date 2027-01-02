# Native Form.RecordsetClone

RecordsetClone returns an independent existing native DAO snapshot cursor over
the form's actually loaded filtered/sorted record source. It works for direct
tables and read-only SELECT forms. Moving/searching the clone does not navigate
the form; assigning its Bookmark to the form uses the normal save/cancel and
Current-event navigation path. Separate property reads return separate cursors.

The property takes no arguments and is read-only (450 / 383). Reports, unavailable
sources, truncated results and closed forms retain the existing explicit errors.
The initial clone implementation was read-only. Bounded independent editing of
clean direct physical forms is documented below; other clone sources remain
read-only. Supported existing Clone/Find/Fields/Move/Bookmark behavior and DAO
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

## Direct live Recordset existing-row DAO Edit/Update

A clean writable direct physical-table form with a complete current row,
stable rowid and non-NULL primary key now supports explicit Recordset.Edit,
Update, CancelUpdate and EditMode. The separate edit buffer belongs to the
form, so repeated property reads expose the same pending DAO edit. The
existing native typed Field.Value path is used by named/ordinal Fields,
default members and bang notation. Only writable non-key scalar fields
are in scope; primary-key, generator, binary write, attachment, new row,
projected-query, linked/subform and read-only form edits remain refused.
DataUpdatable identifies writable fields in the active supported edit.
Direct assignments outside Edit remain unavailable.

The private native DAO cursor restricts retrieval and mutation to the
original physical rowid; before Edit, exact observed raw field values must
match in the actual table. The usual DAO optimistic Update uses that same
observation, not a silently refreshed value. One checked savepoint wraps
Update plus verification of the same original key and projection; if a
trigger changes the row identity, the write and trigger effects are rolled
back and the DAO draft is retained. The bound control draft and separate DAO
buffer are not conflated: invalid or conflicting Update preserves the DAO
draft; ordinary form navigation, Save, Refresh, Requery and close refuse
while it is pending. A user control draft created meanwhile is not silently
saved or discarded. The explicit CancelUpdate discards only the DAO buffer.
On a successful Update the actual returned current row replaces only that
form snapshot row, held clones see the committed values, and controls
refresh without inventing a form-control AfterUpdate or Current event.

Enclosing transactions are deliberately not supported in this slice.
Both Edit and Update refuse before mutation when a caller-owned SQLite/
DAO Workspace transaction is active, including one started after Edit. This
avoids publishing a bound form snapshot that an outer Rollback can later
discard. General transaction/reconciliation behavior and exact Windows
Access 11.0 form-event parity remain explicit open work.

References: [Access 2003 Form.Recordset](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11)),
[later legacy DAO Update](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-update-method-dao),
and [later Workspace transaction documentation](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/workspace-begintrans-method-dao).
The latter references do not constitute an Access 2003 executable oracle.

The actual form regression uses a real native table with field ValidationRule,
custom error 3317, exact Currency, a real bound GUI, two SQLite connections
and actual VBA Set r=Me.Recordset / Edit / bang and Fields assignment /
Update. It checks values before and after independent physical writes,
held-clone synchronization, primary-key refusal, pending navigation/
close/refusal, invalid and stale Update preserving drafts, stale Edit,
CancelUpdate, user control draft isolation, and a real trigger-induced
key change that rolls back both row and trigger. Default Workspace
BeginTrans/Rollback and BeginTrans/Commit cases test both blocked Edit and
blocked Update after an Edit begun outside the transaction; peer data remains
the original committed value and the pending DAO draft stays correctable.

Initial DAO CTest passed; the first real form test needed the existing Jet
SQL callbacks initialized on the independent raw peer connection in the
fixture. The targeted rerun passed, then 3/3 GUI/form CTests passed in
115.06 s. Final local Release four CTests passed in 112.12 s:
mainwindow_documents 59.13, form_current_record 1.73, dao_execution 13.29,
access_2003_layouts 37.97. All four original MDB/Bridge fixture checksums
match. The earlier statement that direct live field writes/Edit were
unsupported is superseded only for this bounded native existing-row scope.
F160/F055 remain broader requirements; no new CTest or catalogue count.

## Direct live DAO AddNew and LastModified

The live form Recordset now also supports AddNew with explicit Update or
CancelUpdate, EditMode 2, and LastModified. The native DAO cursor starts
with an empty physical selection on the real table; existing native defaults,
Date and Currency conversion, AutoNumber reservation and validation are
used rather than invented UI defaults. The DAO draft is shared between
repeated Form.Recordset reads. AutoNumber and binary writes remain refused
in this scope; non-generator scalar fields, including a manual primary
key, use the actual native DAO field write path.

Only a clean, unfiltered, unordered, bounded direct physical-table form
with AllowAdditions and a proven non-NULL new primary-key tuple is supported.
Existing-record editing may be disabled (AllowEdits No) while adding is
allowed. A caller-owned transaction is refused before either reservation or
physical Update. The real DAO insert and its one-row reload are checked
inside one savepoint: the resolved inserted rowid and exact key must refer
to the new row, not a replaced or previously cached record. Failed validation
or identity proof retains the draft and rolls back any insert; CancelUpdate
discards it without inserting and existing allocator reservation semantics
are retained.

Successful AddNew appends the single verified physical row to the loaded
form membership and snapshot clones, without re-reading other records.
An existing displayed record remains current. LastModified is the exact
new bookmark in the live snapshot family, so code can explicitly navigate
to the inserted row. In an empty form the native adapter displays the first
saved row. Successful existing-row Edit also supplies LastModified, and
the property and EditMode are read-only. Cancel does not replace the previous
successful modification bookmark; Requery starts a new family, so a stale
LastModified is refused. Pending live AddNew/Edit now rejects relative
movement, Find and Bookmark/AbsolutePosition even at a boundary before
the draft can be discarded or the displayed record changed. The actual
native addition capability has been expanded; live Delete, filtered/sorted
addition, writable query/linked forms, general transaction reconciliation
and exact Access 11.0 form-event parity remain open.

References: [Access 2003 Form.Recordset](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11)),
[later DAO AddNew](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset2-addnew-method-dao),
and [later DAO LastModified](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-lastmodified-property-dao).
The latter legacy DAO references describe the previous current row and
the LastModified bookmark; they are not an executable Access 2003 oracle.

The native bound-form test uses real AutoNumber, required Text, numeric
validation and exact Currency/defaults; independent peer queries verify no
row before Update or after failed validation/Cancel, and the actual new rows
after success. Tests cover generated-field rejection, correcting a retained
draft, snapshot clone membership, actual VBA AddNew/bang/Fields/Update/
Bookmark, skipped canceled AutoNumber reservation, filtered and sorted
refusal, first row in an initially empty form with AllowEdits No, and real
Workspace BeginTrans/Rollback and BeginTrans/Commit refusal with a peer
read of unchanged counts. Initial coverage found a pending AddNew MoveNext
at the old boundary returning 2105 instead of the pending-buffer refusal;
the actual navigation guard was corrected to reject 2501 before movement.
Final four existing Release CTests passed in 99.35 s:
mainwindow_documents 48.20, form_current_record 2.24, dao_execution 12.73,
access_2003_layouts 36.17. All four original MDB/Bridge fixture checksums
match; no additional CTest or catalogue count. F160/F055 remain broader.

## Programmatic direct live Recordset Delete and deleted position

A clean writable direct physical-table form with AllowEdits and
AllowDeletions and a proven non-NULL primary key can now use explicit
Recordset.Delete. It uses the isolated real one-row DAO cursor and checks
the entire original raw observation, then performs the existing native DAO
Delete in a checked savepoint. Both hidden row identity and original logical
key must disappear, so a trigger that replaces the row (even at a different
rowid) causes rollback. A foreign-key constraint blocks deletion with 3200;
stale data with 3197. Pending control and DAO drafts are refused, not
silently discarded or saved, and enclosing transactions remain outside
the current direct form mutation contract.

Unlike the interactive form deletion command, this is a programmatic DAO
operation: no UI confirmation or fabricated Form_Delete / BeforeDelConfirm /
AfterDelConfirm events. The live snapshot removes the one physically
deleted row, preserves other loaded membership and surviving bookmarks, and
marks a deleted current position with no selected record. The native form
shows a deletion status and bound controls are not editable. Recordset field
reads, Bookmark, AbsolutePosition and Move 0 refuse with 3167; BOF/EOF
remain false on Delete itself. MoveNext, MovePrevious and relative Move from
the deleted ordinal navigate the retained next/previous stored row.
Absolute existing bookmarks and the native selector may also navigate.
No row is silently selected; normal Current events run only on subsequent
navigation. An independently held snapshot clone on a removed row has no
current row, while surviving clone positions and tokens are retained.
The existing bounded form navigation policy still refuses out-of-range
movement (2105) instead of introducing a general BOF/EOF placement model;
Requery clears the deleted position and refreshes source membership.

This follows the documented distinction between DAO Delete and ordinary
form record deletion, including an explicit next movement. References:
[Access 2003 Form.Recordset](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11)),
[later DAO Delete documentation](https://learn.microsoft.com/en-us/office/vba/access/concepts/data-access-objects/delete-a-record-from-a-dao-recordset)
and [later DAO EOF documentation](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-eof-property-dao).
The native deleted-position display, retained snapshot and event timing are
measured here, not claimed as an Access 11.0 executable comparison.

The actual form regression uses two physical SQLite connections, genuine VBA
Me.Recordset.Delete, bound controls, a real foreign-key constraint, and
triggers replacing the row at the same rowid and at a different rowid with
the same logical key. Both replacements roll back, proven by independent
peer reads. It covers peer conflict before deletion, clean current refresh,
pending user/DAO draft refusal, deleted field/marker/old bookmark, surviving
and removed clones, MoveNext and negative relative movement, current-event
audit, no synthetic form-confirmation events, blocked outer Workspace
transaction, foreign-key refusal, and deletion of the last row followed by
empty Requery. Initial two CTests passed in 18.87 s; final four existing
Release CTests passed in 117.77 s: mainwindow_documents 60.20,
form_current_record 2.84, dao_execution 13.80, access_2003_layouts 40.92.
All four original MDB/Bridge fixture checksums match.
F160/F055 remain broader (query/linked/outer transaction and exact native
event/reference parity), no new CTest or catalogue count.

### Single-member deletion boundary

SQLite's direct affected-row count excludes trigger and foreign-key side
effects ([SQLite changes documentation](https://www.sqlite.org/c3ref/changes.html)).
Because this native adapter removes just one loaded form member, the same
Delete savepoint now also proves every other loaded row's hidden rowid and
exact non-NULL primary-key tuple before publishing. Another loaded identity
that disappeared or was rekeyed causes 3197 and rollback of the complete
mutation. This does not equate any auxiliary write with a membership change;
unloaded rows or unrelated audit-table effects are not used to invent new
form rows. Non-key values of other loaded rows are not refreshed by Delete.

The actual disposable self-referencing ON DELETE CASCADE fixture contains
a parent, child and unrelated row. Direct parent Delete safely refuses
and an independent peer verifies all three original values and identities
survive. Both child and unrelated bookmarks remain usable in the live form.
This does not claim general multi-member cascade reconciliation or full
Access 2003 relationship parity. Final expanded four Release CTests passed
in 96.21 s (mainwindow_documents 45.98, form_current_record 1.98,
dao_execution 11.38, access_2003_layouts 36.85); all original fixture hashes
remain unchanged.

## Owned native LongBinary form recordset edits

The direct scoped physical-row Edit and AddNew buffers now permit Byte() or
Null Value assignment and Field.AppendChunk on proven own native LongBinary
fields. A plain or imported BLOB declaration is not sufficient proof; its
write capability remains refused, and ACE attachment sources remain outside
the supported edit path. Existing protected-key, generator, clean-control,
schema, exact-row and transaction guards still apply. AddNew does not permit a
binary primary-key assignment. Direct form whole binary values and combined
chunks share the 16 MiB per-field buffer bound. Mixing Value assignment with
AppendChunk in one field edit refuses rather than silently replacing data.

FieldSize/GetChunk retain their previously supported stored-row-only behavior.
The separate pending Byte() buffer can be observed through Field.Value; live
form controls and independently held snapshot clones retain the committed bytes
until Update succeeds. CancelUpdate and failed validation or a stale peer
observation do not write pending bytes. On successful Update, the existing
snapshot family is refreshed with the checked committed row; AddNew preserves
the current record and publishes LastModified.

Actual native tests cover C++ DAO field assignment and genuine VBA named
AppendChunk arguments using a Byte() from GetChunk, high and zero bytes,
empty BLOB versus SQL Null, bound validation rollback, oversized-buffer
refusal, mixed operations, independent peer conflict, committed clone values,
AddNew with two chunks and bookmark navigation. An ordinary unowned BLOB
remains unchanged while an allowed scalar edit succeeds. No new import format,
OLE document editing, live Access 11.0 oracle or full F160 claim.

## Complete physical alias-query form Recordset edits

Explicitly native-writable query forms now permit the scoped direct existing-row
DAO Edit/Update/CancelUpdate path when their query is an unfiltered unordered
nonparameterized selection of every physical field exactly once, including
reordered columns and aliases. The existing query-write proof is revalidated
before beginning and completing an edit, with no TEMP shadow, unchanged schema
and exact physical row identity. The physical projection is mapped from the
loaded visible values into the table's actual field order before constructing
the existing checked row buffer. Pending fields are routed by their proven
physical identities; after successful Update the checked result is mapped to
the original visible order, preserving current record and snapshot membership.

Primary-key writes, incomplete projections, extra filters/orders, WHERE or ORDER
BY in the query, parameterized/linked forms and direct query AddNew/Delete remain
refused in this slice. No omitted physical value is invented; unowned BLOB and
all prior dirty-control, exact-row and transaction rules remain in force.

Actual Linux GUI/DAO tests edit an unordered four-column alias projection with
a Currency value beyond double precision, a differently named count and text
field, reject primary-key edits, verify pending/current/clone separation and
the independent physical rows, reject a concurrent conflicting peer edit and
run genuine VBA through the alias fields. Filtered, ordered and partial query
forms refuse the scope. Changing the saved query source to a different
physical table during a pending edit refuses Update with 3420, changes neither
table and permits CancelUpdate/Requery. Full F160/Access 2003 parity and
general projected/linked queries remain open.

## Partial physical query projections

The unordered, unfiltered, nonparameterized query-edit slice also accepts
distinct physical subsets that include every primary-key field. Visible
fields are anchored to their actual form-loaded values, while the isolated
physical DAO editor captures unprojected values freshly at Edit. Before any
buffer is opened the exact complete baseline is checked against the same
physical row. The existing Update guard proves that full baseline again and
assigns only changed, projected, non-key fields. Hidden changes before Edit
are preserved; a conflicting hidden change after Edit returns 3197 without
writing the pending buffer. The resulting row is projected back to the same
visible order with no hidden data inserted into the form or clone.

Actual partial alias tests preserve the exact hidden Currency, integer and
BLOB data across independent peer changes, reject missing primary keys and
absent/readonly fields, and distinguish a visible Text alias named qty from
the hidden physical numeric qty. A genuine VBA Fields("qty").Value assignment
changes only physical note, not the hidden qty, with Currency and byte
observations unchanged. Filtered, ordered, parameterized, linked queries and
query AddNew/Delete remain outside this scoped direct edit path.

## Checked query criteria and ordering

The explicitly writable single-physical-source query can now retain its
original proven WHERE and ORDER BY for scoped existing-row DAO edits,
including aliased/partial projections. The same source and predicate are
re-proved and the selected row must still satisfy that predicate when Edit
begins. Inside the existing protected Update savepoint, the row must still
satisfy the original predicate and every actual physical sort field must
retain its exact value. This check occurs after the underlying UPDATE and its
triggers, before the savepoint is released. If membership or order would change,
Update reports 3251, rolls back the database and preserves the pending buffer.
This deliberately bounded behavior avoids inventing Access 2003 positioning
semantics for such changes; the regular bound form save/Requery path remains
available. Additional form-level filters/orders, parameterized sources and
query AddNew/Delete remain outside this slice.

Actual tests prove stable exact Currency changes in a sorted filtered query,
membership-exiting and sort-changing edits refused atomically, subsequent
corrected Update, and a partial Text alias named qty whose hidden physical
numeric qty supplies the WHERE and ORDER BY. Triggers changing that hidden
field cause the same rollback; normal alias text update succeeds. A stale
physical row no longer satisfying WHERE refuses Edit, and actual Requery
returns the new membership. No live Access 11.0 oracle or full F160 claim.

## Proven parameterized query form edits

The direct scoped query Edit/Update can also use the existing manually bound
typed query parameter contract. It does not substitute undeclared values:
the loaded query definition and its parameter source/values are re-proved by
the existing query-write proof, including when rebuilding the physical sort
field mapping. The resulting exact checked predicate is used by the same
pre-edit and post-trigger membership checks. Missing or unsupported bindings
remain refused; a Null parameter producing no matching row cannot be edited.
Additional form-level filter/order overlays and query AddNew/Delete remain
outside the supported direct scope.

Actual DAO/form tests cover exact Currency parameter comparisons for adjacent
values beyond Double precision, atomic refusal of a one-tick predicate exit,
successful corrected update and unchanged excluded neighbor. A quoted Text
parameter allows a qualifying integer update but refuses changing the matching
text to a nonmatching value. An integer parameter with a hidden physical
predicate/sort column whose name collides with a visible Text alias supports
genuine VBA through that alias, preserving the physical numeric field and
other rows. No live Access 11.0 oracle or complete F160 claim.

## Full query Recordset AddNew and Delete

Explicitly native full-write query forms now support the same direct DAO
AddNew/Update/CancelUpdate and Delete buffers as physical table forms when
their original source has no WHERE or parameters, every original physical
field is projected without an alias in its original order, and the complete
query-write proof is still valid. Original ORDER BY is allowed (an added
dynaset record appends to current membership until a Requery, consistent with
[DAO AddNew guidance](https://learn.microsoft.com/en-us/office/vba/access/concepts/data-access-objects/add-a-record-to-a-dao-recordset)).
Additional form filters/orders, linked forms, data-entry-only forms, partial
or aliased queries, and parameterized or filtered sources still have no
direct DAO AddNew/Delete capability.

The same underlying primary-key, Counter, default, validation, exact
record identity, surviving cached row, transaction and separate buffer
checks apply. Actual tests create a native Counter table and saved descending
query, reject an invalid AddNew without inserting anything, cancel, append
a valid row while retaining the original current record, navigate via
LastModified and a held clone, delete the new row through genuine VBA,
and reject a trigger that would remove a second cached row. Another genuine
VBA AddNew uses the default and updates LastModified; Requery uses the
original descending order. Physical peer counts and surviving rows are
verified. No full Access 11.0 oracle or complete F160 claim.

## Additional query-form filter and order overlays

The scoped existing-row DAO Edit/Update also honors the active form-level
Filter/OrderBy overlay on an explicitly writable physical query. Filtering
uses the already checked compiled visible query and hidden physical identity
column, restricted to the exact target identity, in the same pre-edit and
post-trigger membership proof. The active OrderBy parser supplies actual
visible field identities; those map back through the proven projection to
the physical sort fields. The active view order overrides the original query
order. A changed membership or sort key refuses Update atomically; the
separate edit buffer remains available for correction. Changing the active
filter/order while a direct edit is pending still refuses rather than
implicitly saving or replacing the buffer. Query AddNew/Delete continue to
require no additional filter/order.

Actual tests verify typed Currency filter membership at the adjacent tick
boundary, successful corrected saves, refusal of filter/order changes while
pending, and visible alias sorting independent of original query ordering.
A visible Text alias that collides with hidden numeric qty uses physical note
as the active sort key and refuses altering its position. Numeric changes
that do not alter the active visible sort or original criteria succeed.
No complete Access 2003 positioning/event parity is claimed.

## Scoped linked child Recordset edits

A proven native editable flat linked subform may now use direct existing-row
DAO Edit/Update/CancelUpdate. The child uses the established typed linked
query and exact physical row buffer; link fields, primary keys and generated
fields are protected from direct assignment. The parent's persisted complete
key and source are re-proved even if the child has no widget draft. An
uncommitted master draft refuses the child DAO buffer. The exact master tuple
must still exist inside the same protected Update savepoint, along with
the child query membership, including post-trigger verification.

The master form must not navigate, close or save past a pending separate
child DAO buffer; it requires explicit Update or CancelUpdate. An unexpected
master change preserves that buffer rather than loading a different child
source. Linked DAO AddNew/Delete and direct edits of master forms which
contain subforms remain outside this slice.

Actual native stored master/subform GUI tests cover protected link fields,
master draft and navigation/closure refusal, independent peer values,
a trigger attempting to remove the master (rollback), genuine VBA via
the parent's Subform.Form.Recordset, and external removal of the persisted
master during an edit. A second composite BINARY text/integer master fixture
includes an apostrophe in its key; protected link components, exact
tuple membership, rollback of deletion of that master and unchanged child of
the other tuple are verified. No imported missing link definition or Access
11.0 reference behavior is invented.

## Linked child AddNew

An explicitly insertion-enabled native linked subform can use the full
physical DAO AddNew buffer with its current persisted master. Each checked
typed child link component is populated from that master, included in the
physical INSERT rather than relying on a table default, and made read-only
for the caller. The existing child query and durable master membership
predicate are checked after insertion and all triggers, before the protected
savepoint commits. A redirect to a different master refuses with 3251,
rolls back the row and retains the pending buffer. Query defaults, generated
keys, validation, LastModified, independent snapshot clones and parent
navigation protection retain their prior scope. Linked Delete is still
outside the supported DAO path.

Actual native linked form tests prove parent-key prefilling, refusal of
direct link assignment, redirecting INSERT trigger rollback, corrected
linked insertion, and genuine VBA through a parent's Subform.Form.Recordset.
A persisted master with zero children has no peer-visible draft and cannot
be switched while AddNew is pending; after Update the first child is current
and has a LastModified bookmark and independently accessible clone. Actual
master switches retain distinct child memberships. The composite quoted
text/integer master fixture also prepopulates both link components and
verifies the exact stored tuple. No complete Access 2003 positioning/event
parity is claimed.

## Linked child Delete

An explicitly deletion-enabled native linked flat child also supports
direct DAO Recordset.Delete with its full checked physical projection.
The selected child is proven to belong to the persisted master before the
isolated Delete; after deletion and its triggers, the same master tuple
must still exist independently (including deleting its last child). Every
other cached child must retain the exact original physical row/primary
key tuple AND still satisfy the mandatory link. Deleting the master
refuses with 3251, and removing or moving a surviving cached child
refuses with 3197. Both roll back before publication. Successful Delete
retains the existing deleted cursor marker instead of implicitly moving
to another row or to a new-entry slot.

Actual linked-form tests delete a child via genuine VBA and verify the
deleted cursor and clone behavior, reject an AFTER DELETE trigger that
moves another linked child to a different master, reject deletion of the
master by another trigger, and delete the last child of an otherwise
persisted master with actual Requery BOF/EOF and unchanged other
membership. The quoted composite text/integer master fixture also deletes
its newly inserted child while retaining both masters and the other
master's child. This is a scoped programmatic DAO operation, not a claim
of full Access UI Delete event or positioning parity.

## Editing a proven master form with linked children (2026-12-28)

An existing unfiltered direct physical master form can now stage DAO Edit
and Update on its non-key fields while flat, editable native linked children
are loaded. Each link must be proven against the current persisted full
master primary key and complete child physical projection. Missing, nested,
unproven or read-only linked sources, master AddNew/Delete and additional
master filter/order remain separate scopes. A pending child draft or DAO
buffer refuses master Edit/Update; a child DAO edit or linked child save
cannot proceed while the master's DAO buffer is pending. Cancelling the
master buffer never saves or discards a separately staged child draft.

Before Update and inside the same DAO savepoint, a SQL-only observation of
each fixed linked tuple verifies the complete cached child identities,
actual typed cell values and membership. A concurrent child change refuses
before the master write; an update trigger that moves, deletes or changes a
loaded child causes the parent update and its trigger effects to roll back.
The staged master edit remains correctable. A successful non-key master
update leaves the linked tuple unchanged, so the existing child selection,
bookmark and Recordset family remain intact rather than being unnecessarily
requeried.

The actual linked-form regression tests the trigger rollback and independent
peer edit, both draft guards, a successful correction, retained child
bookmark and updated parent/clone data, and an actual parent VBA Recordset
Edit/Update. Existing child edit/add/delete and composite-key checks are
retained. This is native bounded behavior, not a complete Access 2003
recordset or multi-form transaction oracle.

The same native master edit scope also admits proven direct physical
read-only linked children with a complete projection and a primary key.
Their snapshots need not expose SQLite rowid: a unique full typed primary
tuple identifies each cached row. Bounded exact Text and integral tuple
components are length-tagged so delimiters cannot collide; the same full
typed row/membership check runs before and within the master's savepoint.
Arbitrary read-only query projections and nested links remain outside scope.

A read-only child's master link can be a non-primary field. Explicit
master link fields are therefore protected from direct assignment and
checked against the original stored values after triggers, not merely
against the main row's primary key. The tested composite child includes
a text key containing a separator and an integer component. Tests cover
a master link-changing trigger, a child-transfer trigger, a peer child
value change, correct master save and retained child bookmark, and an
empty linked child set. A read-only child does not become editable as a
side effect. The original source tables and unrelated children are not
recreated.

## AddNew on a linked master

The same direct physical master scope now supports DAO AddNew. If an
existing master is selected, the current link and child snapshots remain
selected during and after a successful append. The old linked child
observations are checked before insertion and inside the same savepoint,
so a master insertion trigger that transfers an observed child rolls back
the new master and leaves the staged AddNew correctable. Explicit
LastModified navigation selects the new master and relinks its children.

An initially empty master is also supported when the proven children have
no persisted master tuple and no visible rows. Their own AddNew is refused
until the first master is saved; after the successful first master insert
the normal linked source is loaded, and the child can add its first record
with the fixed master key. Foreign/unlinked records never appear merely
because the parent begins an addition.

Actual SQL and VBA tests verify the rollback, correct append, retained old
master/child bookmark, a second VBA AddNew, explicit new-master selection,
and first persisted master/child records with an unrelated child preserved.
Complex arbitrary/nested linked sources remain outside this scope.

## Delete on a linked master

A clean direct physical master with proven empty linked child rowsets may
now be deleted. The initial empty-child deletion scope refused inbound
declared foreign-key actions other than RESTRICT and NO ACTION; an empty
visible child cannot establish that an undisplayed dependent would survive a
cascade. The explicitly verified cascade extension below supersedes only
that blanket refusal for the supported mappings. The bounded schema check and child observations run
before the physical write inside the same DAO savepoint. The child
observations are repeated after the write; a newly introduced orphan or
changed membership rolls back the deletion and its trigger effects.
The same in-savepoint pre/post proof also hardens master Edit and AddNew.

A successful deletion retains an explicit deleted cursor position (3167)
until normal navigation selects another master and reloads its children.
Tests exercise a real hidden cascading dependent with enforcement enabled,
a trigger introducing an orphan, successful corrected VBA Delete, and
navigation to the remaining linked rows. A separate native DAO test checks
the actual callback order and post-write rollback for Edit, AddNew and
Delete, including retry.

### Explicit flat cascade deletion

A clean master may also delete nonempty proven linked physical rowsets if
the actual writer enforces foreign keys and every mutating incoming relation
is an explicit, complete ON DELETE CASCADE mapping to exactly one displayed
child table. Relation IDs and all field pairs are inspected; a table name
alone cannot authorize the cascade. Unmapped or duplicate relations,
SET actions, disabled enforcement and deeper mutating relationships are
refused. Nonempty children without a verified cascade are still refused.

Before the write inside the DAO savepoint, the complete loaded child tuples
are verified and the outside rows of each cascading child are captured by
physical row identity and all physical fields. A shared bound of 10000 rows
and 32 MiB limits outside observations. SQLite itself executes the declared
cascade. Before release, the old tuples must be empty and every outside
row must retain its identity, typed cells and membership. A trigger changing
an unrelated child causes error 3197 and rolls back both the master and
child writes. This is a bounded proof of displayed child tables and their
declared cascade edges, not an unrestricted oracle for arbitrary trigger
side effects across other tables.

A different accepted master tuple starts a new child cursor. In particular,
after a deleted master leaves a writable child temporarily unlinked,
selecting another master with records now selects the first actual child,
rather than preserving a blank new-record slot. A same-tuple selection and
separately staged drafts remain protected.

The native regression uses two real enforced foreign keys (an editable
single-key child and a read-only composite integer/text child), binary
payload in the latter, disabled enforcement refusal, actual trigger rollback
and a corrected child edit followed by real VBA Me.Recordset.Delete.
Independent SQL checks prove deletion of both linked rowsets, preservation
of unrelated rows and exact bytes, the deleted cursor and navigation to a
remaining master. A genuine grandchild cascade and the previous hidden
dependent remain refused before deletion. This does not claim full Access
2003 cascade or event-order parity. See the [Microsoft Jet DAO relation
description](https://learn.microsoft.com/en-us/cpp/mfc/reference/cdaodatabase-class)
for declarative cascade behavior; an Access 11.0 execution oracle remains
open.


## Independent direct Form.RecordsetClone Edit/Update

A direct writable flat form with an actual primary key and complete
unfiltered/unordered physical record source now returns an independent clone
with a scoped native DAO existing-row edit buffer. The underlying read
cursor retains the native snapshot and shared bookmark family. Edit selects
the clone's own physical row; it does not navigate the live form. The
separate buffer supports fields by name/ordinal, ordinary Value/bang access,
Update, CancelUpdate, EditMode and its own LastModified bookmark. The
RecordsetClone property itself remains read-only. The initial direct-table scope kept filtered/query, linked, read-only and
keyless forms in their previous read-only snapshot behavior. The verified
query extension below supersedes only the supported query portion.

A successful update refreshes the exact edited row in the shared snapshot
while other cursor positions and form selection remain unchanged. The form
controls reload only when the edited row is the currently displayed row.
The native scoped editor checks the physical stored row; the clone also
rechecks its target bookmark, typed observed row, source generation and
the absence of a pending live form/control edit. A conflicting independent
clone or peer edit is refused without overwriting the newer stored value.
A stale held clone can still read its earlier snapshot and close, but
cannot write through a replaced form source. CancelUpdate and Close discard
only the independent buffer. Movement on that clone with a pending edit
is explicitly refused rather than silently discarding it.

The actual form regression uses two independent positioned cursors, a
separate SQL connection and genuine VBA RecordsetClone FindFirst/Edit/
Field.Value/Update/Close. It verifies noncurrent row writes, retained
bookmarks and live selection, a dirty form refusal, two conflicting clone
buffers, peer conflict, current-row control refresh and stale-source refusal.
The adapter is not a full native dynaset or an Access 11.0 event-order oracle.
The independent AddNew/Delete extension is documented below. Access 2003 reference:
[RecordsetClone property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173229(v=office.11)).


### Independent clone AddNew and Delete

The same clean direct physical clone scope now also supports AddNew when
the form permits additions and Delete when it permits deletion. The native
scoped row adder supplies the actual table defaults, AutoNumber and field
validation. Its separate pending buffer reports EditMode 2, preserves the
clone's origin until Update, and exposes the new LastModified bookmark.
Both the clone and the live form retain their previous current records.
When the first row is added through an empty clone, the live form remains
on its new-record slot until the caller explicitly assigns the appended
bookmark; insertion never implicitly navigates the form.

Delete uses the checked actual physical-row transaction and loaded row
membership. Removing an earlier or later row leaves the live form on the
same surviving identity, adjusting the displayed ordinal as needed.
Deleting the live displayed row through the clone leaves the same explicit
deleted-record position as live Recordset.Delete (3167). The rowset and
shared bookmark family are refreshed only after successful physical
mutation. A trigger deleting another loaded row refuses and rolls back
rather than adopting a different record.

The actual DAO-created table has AutoNumber, a required text field, a
numeric default and a native validation rule. Tests verify an invalid
append and correction, the independent old and new bookmarks, real VBA
AddNew and Delete, trigger rollback, earlier-row deletion without selection
changes, deleting the last displayed row, and insertion into an initially
empty independent clone. Separate SQL checks verify persisted rows and
counts. Query/linked/filtered sources and complete dynaset or Access 11.0
event-order equivalence remain outside this extension.


### Independently editable query clones

The native existing-row writer proof is now shared by the live Recordset
and the independent clone. A proven single-source editable query can use
the same physical projection and primary-key identity, including reordered,
partial and explicitly aliased visible fields. The clone maps visible
names to the exact physical fields for writes and maps the returned row
back into visible order. Hidden physical fields are not assigned simply
because a visible alias has the same spelling.

The original typed query parameters, WHERE membership and physical ORDER
BY key remain protected. A complete writable query projection with active
form filter or order uses the existing checked visible-row/physical-sort
proof; changing membership or sort keys is refused and the pending clone
edit remains correctable. AddNew/Delete are available only in the same
verified full unaliased unfiltered physical query scope as the live
Recordset, not arbitrary projected or parameter-filtered queries.

A real parameterized partial query tests independently positioned clone
edits with adjacent high Currency ticks, exact alias mapping, hidden-column
preservation, rejected membership/sort changes and corrected genuine VBA
write. A full query with additional form filter/order tests rejection and
successful unrelated-field update. The existing named full-query regression
also appends and deletes through an independent clone without moving the live
form, including native defaults and validation. Direct filtered tables and arbitrary read-only queries remain outside
writable clone scope. The linked-child extension below covers only proven
flat editable children. No complete Access 2003 query/dynaset event oracle
is claimed.


### Independent clones of a linked child form

A flat, explicitly editable physical linked subform with a persisted
master tuple now supports its own independent clone Edit, AddNew and Delete.
The live and clone adapters share the exact master EXISTS predicate,
protected link fields and fixed insertion values. An independent clone
does not transfer records between masters or navigate the parent. Editable
linked child cursors retain the previous child selection even when the
clone writes another child, or when it appends the first child of an empty
linked set. Explicit bookmark navigation selects the new child.

The parent must remain available, its exact stored master tuple must
remain present, and a pending parent control/DAO draft prevents the clone
write. Changing the parent starts a new child snapshot. A held clone may
retain its old read cursor and cancel its own pending draft, but cannot
write that draft through the new master. Deletes use both the loaded-row
membership check and in-savepoint master-existence proof, so a trigger
removing the master or invalidating another loaded child rolls back.

Tests extend the actual linked form fixture with independent noncurrent
child Edit, fixed-link AddNew, genuine parent VBA child clone
AddNew/Edit/Delete, rollback on triggers, dirty-parent refusal, stale
clone after relink, and first-child insertion under a different or empty
master. A second real linked fixture tests composite integer/text master
keys including an apostrophe in the text component. Independent SQL
checks verify exact links and neighboring rows. Pending field chunk
arguments are scalarized before rechecking the same editor and physical
field, preventing reentrant default-member evaluation from redirecting the
write. Independent master clones with displayed children, nested/readonly
linked sources and the full Windows Access 11.0 event oracle remain open.

## Unchanged original Kassa article-search ComboBox navigation

The matching Access 11 handoff's actual `frmArtikel` form and VBA module are
SHA-verified. The prior option-member MouseDown test switches the enabled and
visible article-name, EAN and supplier search controls before selection of the
option-group value. The original name and EAN ComboBoxes now also have a native
end-to-end acceptance test: open the real populated list, choose an actual
visible caption whose bound ArtikelNr is independently verified to identify
one different row in the imported `tblArtikel`, and let the existing Qt
activation execute the unchanged Access VBA AfterUpdate. The original code's
`Me.Recordset.Clone`, `FindFirst` and assignment to `Me.Bookmark` move the form
and live Recordset to the selected record, with matching new bookmarks. The
record is not dirty and the complete typed physical article-row digest is
unchanged. This is coverage of the existing native runtime, not a new DAO
implementation or a claim that every article query/action is supported.

The original supplier ComboBox is tested separately. Its unchanged AfterUpdate
refers to `Me![Kombinationsfeld34]`, which is absent from both the supplied
form definition and the actual `tblArtikel` schema. Genuine popup selection
reaches that procedure and returns native error 2465 at line 84; the displayed
record, bookmark and database row digest stay unchanged. The importer/runtime
does not substitute `cmboLieferant` or manufacture the missing source control.
The original missing linked child and this source-level mismatch remain
explicit limitations; there is no independent Windows Access observation of
this source error yet.

This test is part of the existing original layout corpus and the separately
pinned matching-source form diagnostic in `run-access2003-handoff.sh`. It does
not change the original MDB/VBA, test count, broader catalogue totals or
previous cash-float and receipt diagnostics.

Archived reference: [Access 2003 RecordsetClone](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173229(v=office.11)),
[Access 2003 Recordset](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173231(v=office.11)).

Validation: exact-handoff article-only diagnostic and independent full
cash-float-plus-article diagnostic both exit 0. Name and EAN original handlers
complete with error 0; supplier records the expected native 2465 and keeps its
record. All original cash-float cancellation/synthetic-authentication/rollback
checks still pass. Fresh Release production libraries and core test pass;
complete Linux CI is separate.

## Scoped direct-table Recordset and Clone with filter/order

A normal flat physical-table form with a complete unaliased field set,
a checked deterministic filter, and/or an actual field sort can edit
an existing visible record through its live DAO Recordset or independent
RecordsetClone. Row identity, original predicate and physical sort
fields are independently checked. The selected row may be changed
without changing the preserved membership or order; operations that
would change those are still explicitly outside this bounded cursor
implementation. An existing row may be deleted with verified surviving
membership, and an independent clone deleting a different row does not
move the form to that row. AddNew with an active normal form filter or
order remains guarded.

Within the actual mutation savepoint, the scope is read again and its
identity/order compared to the loaded form. Other rows are observed
immediately before and after the write using the same actual typed
query rather than comparing stale display caches to the database.
Unrelated preexisting peer edits do not count as trigger changes, but
trigger effects that alter a neighboring observed row or the visible
membership cause rollback. The directly scoped writer independently
checks the target and retains a correctable pending edit on failure.

The regression covers a real filtered and sorted table, adjacent exact
Currency ticks, stable independent bookmarks, original VBA clone writes,
unrelated peer changes, attempts to leave the filter or change a sort key,
triggers adding a previously invisible row or changing a visible neighbor,
and successful plus rolled-back clone deletion. The full current-record,
layout and main-window tests also preserve the earlier sorted, DataEntry,
linked and query scenarios. This does not claim Windows Access 11.0
cursor positioning parity when filter membership or sort keys change.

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

## Complete unfiltered query-backed DAO entry sessions

Both independently positioned RecordsetClone and live Form.Recordset now
use the same entry-session guard for a native writable query whose
projection is the entire single physical table, with all fields in
original order, no aliases, query predicate, parameters or ordering.
This covers inline SELECT and saved QueryDef sources. Their loaded
physical-source mapping is revalidated by the existing query/schema
and table-identity checks before each mutation. The existing session
identity set still includes only committed inserts from this entry
session; no hidden pre-entry rows can be included by Requery. Trigger,
self-cascade, active-draft, stale membership, linked-child, filter and
sort restrictions remain unchanged. At this increment, original query ordering remained separate (extended
below). Partial/filtered sources and complete Access 11 session
behavior remain separate scopes.

The existing full direct-table regression now also runs on two independent
fresh databases with inline and saved query definitions. Real VBA first
insert, exact Currency defaults and edits, live/clone mixed additions,
independent LastModified/bookmarks, cancellation, deletion, Requery,
trigger refusal and externally invalidated membership are verified
without modifying pre-entry records. A changed saved QueryDef refuses
both live and clone additions before any physical insert; the original
query is restored. Incomplete/filtered query entry continues to refuse this write scope. These are native Linux session
checks, not a Windows Access 2003 cursor oracle.

## Original query ordering during an entry session

The complete unfiltered, unaliased physical-query entry scope now
also accepts the source query's proven ORDER BY. As with ordinary
native dynasets (see [DAO dynaset ordering](DAO_DYNASET_ORDER.md)),
new live or clone records append to the current snapshot before
Requery, independently of its source sort. Requery reapplies the
original query ordering to the session identity subset only.
A live cursor retains its selected physical identity; old independent
clone generations remain incapable of writing after Requery.
Existing stable sort-field checks reject edits that would change the
ordered snapshot, while non-sort-field edits remain writable.
Additional form FilterOn/OrderByOn, partial/filtered/parameterized
sources, arbitrary triggers and stale membership remain refused.

Real inline and saved two-key descending query regressions verify
VBA and independent additions, appended snapshot order, reordered
entry rows on Requery, stable live/clone cursors, exact Currency
edits, rolled-back live/clone sort-key writes and mixed deletion.
The two original pre-entry rows remain invisible during the session
and unmodified when DataEntry is disabled.

## Direct entry forms with active OrderBy

The flat direct-table DAO entry scope now accepts an active form
OrderBy without an active filter. The complete physical field list
is checked, and the same native OrderBy parser used to load the
form supplies the exact physical sort fields to the guarded row
editor. A live or independent clone addition appends to the current
snapshot; Requery or a successful OrderBy transition sorts only
the entry session's record identities. Sort-field changes roll back
within the DAO savepoint, while other fields can be edited. The
existing source-generation, physical identity, trigger, self-cascade
and exact session membership protections remain.

The same multi-key ordered regression now runs for a real direct
entry form as well as inline and named queries. It exercises an
explicit qualified form OrderBy, VBA first insert, live and clone
AddNew, high Currency edit, sort-key refusals, active order changes
with identity preservation and old clone invalidation, and mixed
deletion. All original rows remain unchanged after leaving DataEntry.
Query entry with an additional form sort/filter is still refused.

## Direct entry forms with active FilterOn

A deterministic direct-table form filter with the complete original
physical projection permits a bounded native DAO entry scope,
including the already-supported active form ordering. The filter
must pass the physical editable-query predicate proof and agree with
the actual loaded filter query for the entire session identity set.
Every visible identity must be a session member; hidden entry rows
must still exist, including when they are not in the visible snapshot.
No pre-entry row is made visible by a matching predicate.

Live and independent clone Edit, AddNew and Delete reuse the same
verified filter membership guard within the physical DAO savepoint.
An edit leaving the filter, a new row not matching it, or a stale
session observation is refused with the draft/physical rows intact.
AddNew checks the full entry identity set for identity reuse and
capacity, not just visible rows. Requery reapplies the filter; turning
FilterOn off restores only remaining session rows. Query-backed entry
overlays, unproven predicates, outer transactions, arbitrary target
triggers, self-cascades and sort-key changes stay outside this scope.
This is guarded native behavior, not a claim that every Access 11
filtered dynaset mutation has the same result.

The direct-table regression exercises matching hidden pre-entry rows,
an empty filtered entry view, live/clone matching and refused additions,
exact Currency edits, rolled-back edits that leave the filter, visible
deletion, Requery and restoring the session without the filter. It also
checks an external hidden row becoming visible, an external hidden
row deletion during a staged edit, and a valid general read filter
whose function predicate cannot be used for DAO mutations.

## Query-backed entry with additional filter and sort

A complete unaliased physical SELECT, inline or saved, with no original
WHERE or parameters may now use runtime form Filter/FilterOn and
OrderBy/OrderByOn in DataEntry. The original source ordering is still
supported independently. A deterministic filter must prove the same
physical predicate and actual filtered projection, including the rowid
column, before and inside the DAO operation. Live and independently
positioned clone AddNew/Edit/Update/Delete share the session guard;
matching pre-entry rows remain invisible and untouched, filtered-out
session rows cannot be changed through the visible DAO cursor, and an
insert or edit leaving the active filter is rolled back.

Additional form sort fields must remain stable during DAO edits. An
entry view can be entered with already-active valid filter/sort, and
leaving DataEntry restores the normal source. More general read filters
remain usable without claiming mutation proof. Stored designer start
views, partial or aliased queries, original query predicates/parameters,
linked children and arbitrary trigger/cascade semantics remain separate.

Committed query entry identities are also bound to the exact original
query SQL, physical table and main schema version. Requery cannot
reinterpret old entry rowids against a changed saved QueryDef pointing
to another full table with the same shape. A schema/source change while
entry rows exist requires restoration of the original source or leaving
the entry session; it does not silently expose unrelated rows.

Actual direct-table, inline-query and saved-query tests exercise mixed
live/clone additions, exact Currency updates, leaving-filter refusal,
active sort changes, external hidden session membership, deletion,
entering DataEntry with active overlays and restoration. A saved query
rerouted to another physical table with an identical rowid is refused
through both Edit and Requery; restoring its original SQL recovers
only the committed original entry. Original rows and the coincidental
other-table row remain unchanged. No Access 11 session oracle claim.

## Native LinAccess saved start filter and sort in the form designer

The explicit native LinAccess startup filter is a convenience, not the
Access 2003 behavior of saved Filter text (which is loaded but inactive
until explicitly applied). The native designer and stored-form loader
now accept active startup filter
and sort together with editable DataEntry when the underlying source is a
verified complete keyed physical table or its complete unfiltered,
unparameterized query. A shared proof independently validates the actual
physical predicate and checked sort against the original field projection.
Both designer dialogs and final persisted definition use that proof; an
unproven function filter is rejected for the editable startup configuration
rather than silently storing an unsupported writable view.

Native direct, inline and saved-query tests open the persisted start view
with both flags enabled, verify matching original rows remain hidden,
exercise live and clone additions, roll back a nonmatching insert, requery
the exact entry subset in sorted order, and reopen to a new empty session.
A real desktop designer test saves both settings on a saved query, verifies
the invalid filter stays in the dialog, opens/reopens the stored definition,
and performs actual DAO writes without touching pre-entry rows. This
remains a bounded native DataEntry scope; original query predicates,
parameters, partial/aliased source projections, unverified Access 11
session behavior and broader read-only start-view behavior are separate.

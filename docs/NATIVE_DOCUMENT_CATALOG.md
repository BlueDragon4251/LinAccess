# Native document copies, rename and deletion

The actual project Navigator supports **Ansicht → Tabelle/Abfrage/Formular/Bericht/Makro
kopieren**, **Formular/Bericht/Makro umbenennen**, and **Formular/Bericht löschen**.
These are native project operations, not writes to an original MDB
or ACCDB. A query/form/report copy is a separate saved definition, not an
alias or a copy of the underlying table rows. A supported standalone
native table copy includes its committed physical data (see below). Selecting a native query and copying it also
preserves the query's saved datasheet page layout. Native form/report
definitions, including their VBA, layout, report grouping/page configuration
and native field binding, are copied as stored. No copied source is executed
by the copy operation.

The same-project subset of
[Access 2003 CopyObject](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212269(v=office.11))
is wired through actual VBA/DoCmd, the standard-module object and supported
native macros. It requires the destination database argument to be omitted
or empty, an explicit new name, source object type (acTable, acQuery, acForm,
acReport or acMacro) and source name. For example, in a native project:

```vb
DoCmd.CopyObject , "Edited invoice form", acForm, "Invoice form"
DoCmd.Rename "Renamed invoice form", acForm, "Edited invoice form"
DoCmd.DeleteObject acForm, "Renamed invoice form"
```

[Access 2003 Rename](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220691(v=office.11))
and native DeleteObject now support owned form/report designs as well as
their existing table/query paths. Native macro objects, including complete ordered
groups, also support copy, rename and deletion via their separate
[guarded storage](NATIVE_MACRO_STORAGE.md). The implementation is bounded: no
cross-database CopyObject, implicit selected-object method, imported
design rewriting, Access Name AutoCorrect, class/module copying or
original-format writeback. Other saved SQL, VBA, subform links and document
references are not silently changed. This does not claim exact Access 2003
name/error/dialog compatibility.

Every native document change uses the selected exact stored revision and
a SQLite savepoint; imported/case-insensitive conflicts are refused.
Open, hidden or embedded forms/reports must be closed before rename or
deletion. A GUI deletion requires explicit Yes; the default is No.
A configured native startup form's reference follows a rename in the same
transaction and is cleared by an explicitly confirmed deletion. If that
update cannot be completed, the entire object change rolls back. A query
copy's stored page-layout option is copied without overwriting an orphaned
destination setting. Existing source definitions and table data stay intact.

The extended actual mainwindow_documents case starts from the same
independently authored two-table project, uses the real GUI to cancel and
then create a form copy, creates a report copy through the standard-module
DoCmd interface and a query copy through actual named-argument VBA, and
uses a native macro for another report copy. It verifies exact stored
definitions, copied query page layout, external-destination refusal without
creating a file, case collisions and refusal to replace an imported name.
It verifies the startup selector follows the renamed copy, loaded-object
refusal, explicit No/Yes deletion, actual output total from a renamed
report, and existing DAO query deletion clearing the copied page layout.
All scratch objects are removed; the authored original objects and four
data rows survive. The old unsupported-type probe now uses a genuinely
still-unsupported module rename rather than a newly supported form type.

Local mainwindow_documents (27.59 s), core_tests (1.11 s) and
access_2003_layouts (23.74 s) passed after the actual runtime and desktop
were rebuilt. The complete Linux matrix and package checks remain the
exact-commit acceptance gate; the installed visible application is not
claimed merely from the offscreen tests.

## Native standalone table copy

CopyObject / Navigator table copy can duplicate an explicitly selected,
owned native physical table in the current project. Unlike a SELECT INTO
shortcut, the checked reconstruction proves the source native columns,
constraints and primary/index definitions, creates a separate physical
table, copies the committed rows with their SQLite row identities and
storage classes, then installs independently named indexes, exact native
field declarations/display properties and the stored datasheet page
configuration. A digest over row identities and typed values verifies
both the preserved source and the finished copy. The operation has one
outer savepoint, so a failed copy cannot leave a partial table or metadata.

Managed Jet Long AutoNumber columns retain their stored allocator
frontier and supported increment, even when a higher allocated row was
deleted. The target receives its own newly generated and checked
observation, Null and update-protection triggers; explicit row copying
does not consume IDs or run source insert triggers. The source trigger
set must match the known native generator statements exactly. The next
allocation on the two tables is independent. Orphan destination
catalog, counter or print metadata prevents copying rather than being
silently inherited. This is native allocator cloning, not a claim about
Access 2003's precise allocator-copy/reset behavior.

The bounded lane refuses imported tables, unproven declarations or
generator modes, custom/changed triggers, unsupported index/constraint
shapes, and source tables participating in any relationship. In
particular, no relationship is silently omitted and no table is copied
by dropping its original constraints. It copies committed stored rows;
an open source datasheet must be closed before invoking the GUI or DoCmd
operation. Pending form/datasheet drafts are not part of the stored data.

The actual authored-project regression creates a standalone native
table with Currency, Text caption, Date and BLOB fields, a unique
descending index, page layout and AutoNumber seed 10/increment 2.
It allocates 10, 12 and 14, deletes 14, rejects an existing relationship,
a custom trigger and orphan counter-step metadata, then copies through
the Navigator. Both physical row sets, the Null distinction and
zero-byte BLOB, caption, descending/unique index and saved print layout
are checked. The stored frontier on both tables is 14; their next
allocation is independently 16 rather than reusing the deleted 14.
Updating the generated ID fails. Both scratch tables and every
associated metadata row are removed; the original composed application
and its data survive the real saved reopen/export. Locally
mainwindow_documents (25.54 s) and dao_execution (8.68 s) passed,
and an independent SQLite reader checked the closed output.
The exact-commit Linux matrix is still the acceptance gate.

### Saved native form entry options

The native form designer's **Dateneingabe, Bearbeitung und Navigation** editor stores
versioned user-facing AllowEdits, AllowAdditions, AllowDeletions and DataEntry
properties and supports undo/redo and reopening. Existing forms without these
settings retain the previous defaults; saved query sources are read-only by default.
An explicitly authored AllowEdits-only form may use a checked, single physical
keyed-table query, including unique direct-field subsets, aliases and reordered
projections, supported WHERE and physical ORDER BY. Every physical primary-key
field must be included. Visible fields are mapped to their actual physical names
and types for exact writes; alias and sort-field collisions cannot redirect an
update. The native query form updates only existing selected records:
primary/AutoNumber fields are locked; new/delete/DataEntry and runtime
RecordSource changes are refused for limited query forms. Native saved or
runtime sorting on the visible projection is supported, and additional
filters are supported for the complete unaliased physical projection. The
source query predicate remains in the typed filter wrapper; clearing the
extra sort restores the query's physical ordering. Active form-filter
membership is checked again for existing-row writes inside the mutation
savepoint. Exact tick comparisons with explicit Decimal conversion also work
above the double precision boundary. Explicit CCur in an exact Currency
comparison also uses signed ticks throughout, while a generic standalone
scalar CCur REAL projection retains its existing exact-range refusal. Limited aliased/reordered/subset projections and DataEntry do
not support additional form filters; DataEntry also refuses extra sorting. The raw saved
query, table identity, schema generation and physical predicate are checked
again inside a savepoint. The UPDATE also matches the original field values
and the selected physical predicate, refusing concurrent or stale records
instead of overwriting them. Only changed bound fields are written; an unchanged
Boolean represented physically as 1, for example, is not normalized to -1
while saving an unrelated Text field. A record that leaves the source predicate
disappears on reload without presenting an editable new-row placeholder.
Snapshot mode remains read-only. For a complete unaliased physical-order projection without a WHERE clause,
the native designer can
additionally opt into insertion/deletion and DataEntry. Existing primary
keys remain protected, while new rows use the ordinary typed table default
and AutoNumber handling. The checked physical query is revalidated within
each mutation savepoint, and an existing row must still match its original
field values before deletion. PasteAppend uses the same physical table and
row identity (subject to the existing native clipboard and event limitations).
A filtered or incomplete/reordered/aliased query projection remains update-only.
Manually opened native update-only forms also accept declared ordinary
integer parameters (Long/Integer/Short/Byte) in direct
comparisons to integral physical fields, and declared Text/VarChar/Char
parameters in equality/inequality comparisons to proven physical text
fields. Declared Date/DateTime parameters also accept direct comparisons
to physical Date fields, and Boolean/YesNo parameters equality/inequality
to physical Boolean fields. Those comparisons use the existing typed
Date/Boolean SQL adapters, rather than comparing raw SQLite storage;
logical True represented as either 1 or -1 is decoded before comparison.
Declared Currency parameters in these checked forms are converted to
signed ticks, comparing actual physical CURRENCY_TICKS or losslessly
encoded CURRENCY_REAL fields via the typed Currency operators. The manual
dialog validates the complete Currency domain for this proven context;
unrelated generic scalar/parameter REAL paths are unchanged. Recreating
the same checked query as a read-only Snapshot retains the exact physical
predicate and parameter values rather than using a lossy generic query.
The designer prepares only a typed placeholder proof; actual
values come from the existing manual parameter dialog. The runtime binds
and checks integer ranges, bounded text, canonical dates and Boolean values, substitutes only verified
predicate parameter tokens as integer, quoted text or NULL literals, and
checks the exact query source and same values before writing. Apostrophes
and SQL-looking characters remain literal text, and empty text is distinct
from NULL. Text comparison follows the existing native collation, not an
independent Jet locale oracle. Checked comparisons can be combined with bounded explicit AND, OR and NOT
expressions, including parentheses; each leaf must still prove a typed field
and parameter comparison. Text ordering comparisons, LIKE, arbitrary
constants and calculated parameter predicates remain refused. The manual
German document dialog also accepts unambiguous DD.MM.YYYY dates (optional
24-hour time) and Ja/Nein, in addition to the existing ISO and Boolean
spellings. It identifies invalid fields without clearing other input; DAO
parameter conversions and SQL date literal rules are unchanged. No auto-binding is
enabled for programmatic opens or the existing DAO/datasheet proof. Calculated
projections, joins, general parameters, insertion/deletion through limited
queries and full Access dynaset behavior remain open.
Physical ACE attachment parent snapshots are also read-only form sources;
the designer defaults their edit/add/delete options to off and rejects
explicit writable options. Runtime permissions cannot override the archive
guard, and a missing or invalid archive association fails closed. Bound
scalar fields may be browsed; a stored attachment key is a technical
archive key, not an Access attachment control. Actual attachment contents
remain available through the separate archive viewer and read-only DAO
attachment child records.
Pure entry mode on a direct table hides earlier records but retains rows added
during the current session. An active saved filter/order combined with pure
entry mode is refused rather than silently hiding newly inserted rows. Deleting
a record requires both AllowEdits and AllowDeletions in the implemented runtime.
These are form behavior settings, not database security controls: deliberate
VBA assignments and explicit OpenForm DataMode retain their existing semantics
([Access AllowEdits](https://learn.microsoft.com/en-us/office/vba/api/access.form.allowedits),
[Access 2003 DataEntry](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224193(v=office.11))).
Imported form definitions are unchanged. Full Access property-sheet parity and
an independent Access 2003 comparison remain open.

Native form options version 2 additionally saves KeyPreview and Cycle (all
records/current record), while retaining version 1 input compatibility. The
form and bound-field event editor accepts explicit or automatic VBA keyboard
procedures; form deletion callbacks OnDelete, BeforeDelConfirm, and
AfterDelConfirm use the existing typed procedure runtime. The editor refuses
macro/function assignments to these procedure-only events. An imported form
with an unsupported deletion binding now refuses deletion before any record
mutation; it no longer silently skips the unknown callback. Keyboard mapping
remains bounded to the supported virtual-key and ASCII paths; page cycle,
keyboard macro/function callbacks, and full native Access parity remain open.

### Native form RecordsetType

Native form options save the Snapshot choice (version 3, previous versions
remain readable); imported SaveAsText form layouts recognize the MDB property.
Snapshot (2) is a read-only bound record source even when AllowEdits,
AllowAdditions or AllowDeletions are true. The native designer rejects
Snapshot together with DataEntry. Qualified and unqualified VBA can switch
between Dynaset (0) and Snapshot (2) in loaded flat bound forms outside
DataEntry. The existing pending record is validated first; a rejected
validation retains the old mode and pending draft. The native transition
recreates the recordset, starting at its first available record. The selected
mode is not persisted by VBA. ACE snapshots and read-only query sources do
not become editable merely by selecting Dynaset. Imported mode 1 retains
the existing bounded table/query behavior; inconsistent-update semantics,
general snapshot/dynaset query updateability and Windows event/position parity
remain unimplemented (the explicit native SELECT-star update-only scope is described above). This is based on the [Access 2003 RecordsetType
reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173230(v=office.11)),
not a Windows execution oracle.

### Declared parameters in manually opened documents

Native read-only form and report design can prepare declared-parameter
selection queries without executing data or inventing parameter values.
A manual navigator open prompts for typed values (with a separate NULL
choice) and rechecks the native design revision and resolved query source.
For forms the query runs before Open, so binding is prepared before
construction. For reports the bound Report_Open event runs first; only the
final selected source is prompted and loaded. Cancelling leaves no opened
document, although a report's legitimate Open event may already have run. Values live only in the open document, are not stored in metadata,
and are reused for supported filters/sorting and Requery until close; a
changed query source must be reopened. This does not implement implicit
Access parameters, form-reference/undeclared prompts, programmatic or
startup parameter dialogs, or editable parameterized forms.

### Native bound field properties

The form and report designers provide a field-properties editor for selected
or projected fields: caption and display Format can be set independently of
the source table. New nonempty formats are checked with synthetic values of the
prepared field type, never by evaluating query data. Unknown types are not
silently guessed. Clearing a saved mask removes the formatting of that field
in the document without changing the table. Form bound TextBoxes additionally
support Locked, Enabled, TabStop and the existing visual Password input mask.
Password masking only hides typed characters; it is not encryption or database
authorization. The form designer records these changes in its undo/redo history.
Imported layouts remain unchanged. Other Access input masks, complete formatting
locale behavior and full report formatting/authoring parity remain open.

The form-only field-properties grid also offers the single-line ControlTipText
hint, with the Access 2003 255-character bound. It is an optional per-field
design property, unrelated to the table Description and independent of the
field Format, lookup and lock settings. Generated bound TextBoxes and
inherited ComboBoxes both emit the native ControlTipText property. Clearing
the hint removes the document option; existing report field grid columns and
imported designs remain untouched. Reopening the native form restores its
saved tip as a real widget tooltip and native control String property.


Parameterized native report designs can now be previewed and exported to PDF
before saving. The same deferred typed manual prompt is used as for navigator
opening; cancelling it opens no report and creates no output file. The report
Open event precedes the final source query, while form query ordering remains
unchanged. The draft and the actual resolved report source are checked after
the prompt and after the PDF filename dialog; the loaded snapshot is used
for output. Existing same-name report instances are not duplicated.
An externally saved page-setup-only change remains independent of the draft;
other saved-definition changes require reopening. No report definition is
implicitly saved by preview or export.

## Native option group authoring

The additional form-control designer offers `OptionGroup` and a separate
option editor for two to sixteen named radio options. Each option has a
unique signed Long value and caption; duplicate names/values, insufficient
geometry and defaults outside the options are rejected. The generated
layout uses the existing native OptionGroup/OptionButton runtime, with
separate group-level bound value and events and actual table writes. The
option editor assigns bounded vertical geometry; use a separate Label for
a group caption. This is native authoring support, not all Access option
group styles, runtime child mutations or legacy event parity.

## Native unlinked subform authoring

The additional form-control designer offers `Subform` with an existing
native form name as SourceObject. Saved native subform graphs are checked
without instantiating forms or executing VBA: missing/ambiguous targets,
manual-parameter children and recursive or excessively nested graphs are
refused. The embedded runtime also guards ancestor names and depth, including
imported layouts. The existing nested form's own physical data, controls and
save path remain active. This does not yet support authoring linked
master/child fields or arbitrary imported/source-object types.

Activating an already accepted non-Null option does not change a clean
record or repeat control BeforeUpdate/AfterUpdate. Click is handled separately;
a still-pending candidate after canceled control validation retries the
normal update path. Changed-value event order is checked in the actual GUI
against the Access 2003 update/click contract (Microsoft documentation:
https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211264(v=office.11)
and https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211343(v=office.11)).

The linked browsing subset also supports a single ordinary integer master
primary-key field and a child integer field on distinct direct physical
tables. The native child must be a flat event-free form, without saved
filter/sort or manual parameters, and is opened as a read-only Snapshot.
The mandatory predicate is not the editable Filter property. Missing/new
master values produce an empty child; navigation updates the child for the
current persisted signed Long master key. User edits, source/mode changes
and independent child overlays are refused in this subset. This does not
yet implement linked inserts/edits, composite links or the imported Access
linked-form event/order contract.

The optional linked existing-row edit setting uses an internal declared Long
parameter query with the existing checked physical update path for that
child. The master must remain the current persisted key and exist physically
through the mutation savepoint. Both primary key and linking child field
are protected; filter membership and all original physical values guard
the write against concurrent modifications. Parent navigation must first
save the child's pending edits; a failed child save prevents the parent
from advancing. Child insertion, deletion and arbitrary source/overlay
changes remain refused. The existing read-only default is unchanged.

A separate opt-in for linked insertion supplies the current persisted
master key internally in each new child row and leaves its link field
read-only. A missing/new master disables the child New Record placeholder.
The same checked physical transaction revalidates the parent and the
inserted row's actual link after database triggers; a redirected row
rolls back. Ordinary child defaults and AutoNumber handling remain in use.
Deletion, DataEntry and bulk PasteAppend are still refused in this subset.

A separate linked deletion opt-in exposes a child-local Delete Record
button, using the existing confirmation and savepoint path. It checks the
active master throughout, requires exact child membership and all original
physical values, and prevents parent navigation while deletion confirmation
is active. Cancellation rolls back and restores the original child record.
The other child-creation/edit permissions and bulk restrictions remain separate.

A bounded native linked child can also contain one authored `Form_Current`
procedure (no other authored action handlers; insertion/deletion with this
procedure remains outside the scope). Initial dispatch waits for a real
related row; accepted parent relinks dispatch Current once after loading
the new child, even when its selector index is unchanged. Empty child
sets and parent navigation refused by a failed child save do not dispatch
a related-row Current. Direct child record navigation uses the same event
path. Reentrant parent/child navigation or record edits during this
linked event are refused, without disabling ordinary VBA state/database
work in the handler. This is a checked native scope, not full imported
Access linked-event ordering.

Read-only linked browsing also accepts an actual named, parameter-free
SELECT whose output contains one unambiguous proven integer link field,
including a direct aliased projection from a join. It rechecks the exact
saved query before rebinding and refuses a changed definition until the
parent is reopened. A bounded imported query child without lifecycle or
active input handlers may also browse; imported writable linking is not
yet supported. The supplied Keksrezepte MDB/Bridge contains the recipe
master and ingredient link metadata but its local table list lacks
`2_tbl_Nährwerte` and its saved objects lack `333_qry_NährwerteProRezProPerson`.
Those absent sources are not fabricated; their original linked workflows
remain unverified.

Direct physical links also support ordinary Text master/child fields when
the master is a single non-Null primary key and native column metadata
proves BINARY collation on both fields. The bounded raw text key preserves
case, quoted characters and empty text distinct from Null. Existing-row
updates and inserted membership use the checked Text parameter path;
read-only selection quotes the raw value as one literal. Text-link query
projections and general Jet locale/collation parity remain unsupported.

Native direct master/detail links also accept up to eight simple field names
separated by semicolons in each link property. Each master component must
belong to the complete, non-Null primary key and match the corresponding
physical child field type. All comparisons are conjunctive; the same complete
tuple guards existing-row writes, inserts and confirmed deletion. Text
components use the exact BINARY subset described above; a missing/invalid
component supplies no records. Composite query-derived writes, nullable write-master
keys and arbitrary control/expression links remain unsupported.

Event-free imported direct-table children and bounded parameter-free inline
SELECT children can also be browsed with a physical master. Read-only links
may use nonunique or nullable master fields; a Null or invalid component yields
no related records, rather than a partial or unfiltered selection. Multiple
proven integer query-output components can be linked conjunctively. The
complete primary-key requirement remains in force for all linked writes.
Text projection collation, unsupported events and unresolved source metadata
are not inferred. In the archived original Kassa database, for example,
`tblAnmeldeJournal` and `qry_tblAbmeldeJournal` lack the `AnmeldeID` used by
its exported link; this compatibility support does not recreate that field.

Parent saves that accept a dirty linked child before a later parent or child
failure report the already accepted child write inline. The blocked navigation
keeps the active master and only the failing draft pending; a retry does not
repeat a child UPDATE that already succeeded. This is the native ordinary-save
behavior, not a claim about Access 2003 implicit transaction/event ordering or
a new cross-form transaction. An explicit outer transaction still controls
whether accepted writes ultimately commit.

A bounded imported Access Tab/Page layout now uses actual Qt tab pages. Page
membership is decoded from the nested SaveAsText structure, including explicit
positions and ordered page indices. Bound controls on inactive tabs retain
their data/drafts but are not shown; mouse selection and the event-free Tab
Value property do not create a dirty record. Hidden/disabled pages cannot be
selected through Value. Nested tabs, eventful/bound tab controls, missing page
geometry and ambiguous page order fail explicitly; native tab designer and
complete Access Pages collection/event/visual equivalence remain open.

Native form authoring exposes Tab and Page rows in the control designer with
a Container name. A top-level Tab owns one to sixty-four pages; additional
controls name the containing page and have absolute form coordinates within
that page. Pages follow designer row order. The validated hierarchy is saved
and rendered through the same actual Qt tab runtime; invalid/missing
containers, geometry overflow, nesting and tab/page events are refused.
Autogenerated bound fields remain outside tabs; additional bound TextBoxes,
labels and other supported controls can be placed inside the page. A form
can therefore be authored, edited, saved and reopened with its tabs intact.

The native TabControl Pages collection supports count, zero-based or named
Item, enumeration and scoped Page.Controls. PageIndex changes actual runtime
page order; Caption, Visible and Enabled address the page rather than the
currently visible widget. Tab.Value stays tied to the active page index, and
page changes alone do not dirty bound records. Actual VBA exercises collection
iteration, constants, caption, order and contained field value. These bounded
properties follow Microsoft's documented [Page object](https://learn.microsoft.com/en-us/office/vba/api/access.page),
[PageIndex](https://learn.microsoft.com/en-us/office/vba/api/access.page.pageindex)
and [control type constants](https://learn.microsoft.com/en-us/office/vba/api/access.accontroltype)
contracts; collection Add/Remove still require design view, and no Access 2003
runtime event-order oracle is claimed.

Bounded Tab OnChange executes an authored or imported event when a user
actually selects another page (mouse or keyboard). Programmatic Value,
PageIndex and page visibility changes do not dispatch it, including a Value
change inside the handler. Selection itself never marks a bound record dirty;
pending field validation is checked before accepting the user page change.
The Access 2003 [Change event reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211341(v=office.11))
and [TabControl.Change contract](https://learn.microsoft.com/en-us/office/vba/api/access.tabcontrol.change)
describe the selection event and silent programmatic assignment. Other tab/page
input events and exact Access 2003 focus/event ordering remain open.

Access 2003's documented [Tab Style property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173437(v=office.11))
is supported in imported layout, native designer and VBA. Styles 0, 1 and 2
respectively render tabs, palette-based buttons and a hidden tab strip for
wizard-like forms. Hidden-strip mode blocks user Ctrl+Tab switching while
programmatic Value still selects a page silently. Button appearance is native
Qt, not an Access pixel match; MultiRow and fixed tab dimensions remain open.

The native form designer now has a visual layout dialog for bound fields and
additional controls. The canvas uses actual twip coordinates; dragging moves
an element, and its bottom-right handle changes width and height. Moving a tab
container translates its pages and all contained controls as one group. Select
a page in the layout dialog to arrange only that page's controls inside its
bounds. The existing precise field/control property editors still handle page
geometry and other properties. Invalid proposed geometry is rejected by the
same native control validation before accepting; Cancel keeps the old draft,
and the accepted layout is a single undo/redo step in the form designer.

Native report detail fields can be arranged in the same visual layout dialog.
The report stores the exact validated detail field geometry against its current
SQL source, aligns the column headings with the detail fields and expands the
detail section and report width as necessary. Changing SQL invalidates stale
geometry rather than guessing field mappings. The native PDF uses this layout;
header/footer/group section geometry and complete Access report designer
semantics remain outside this bounded detail-field editor.

Explicit Locked on a proven linked Subform opens a read-only linked snapshot, preserving saved design permissions. See [the scoped control-state contract](CONTROL_STATE_RUNTIME.md#explicit-locked-on-a-linked-subform). Dynamic lock changes and missing original child sources remain unsupported.


### Saved form navigation appearance

The same native form-options dialog now authors NavigationButtons and
ScrollBars in real form designs. Its two new settings participate in
the existing designer undo/redo, save, reopen, cancel and Restore Defaults
workflow. A nondefault chrome setting uses version 4 with an explicit
recordset_type (0 or 2), Boolean navigation_buttons and integer scroll_bars
(0–3). Versions 1–3 retain their prior meaning and default navigation
visible, both scrollbar axes permitted. Default chrome continues to
serialize through the existing version 2 or 3 format.
The generated native form layout contains the actual Access properties;
opening the saved form applies them without modifying the source data.
This is scoped to the Form view, not complete Access design or datasheet
chrome equivalence.

RecordSelectors is authored independently in the same form-options dialog.
A hidden current-record marker uses version 5, extending the version 4
fields with the Boolean record_selectors. A visible selector leaves the
earlier versions' encoding unchanged; all versions 1–4 default to a
visible selector where the form has a record source. The generated
Form view receives the RecordSelectors property, not an alteration to
record data, navigation availability, or clipboard permissions.

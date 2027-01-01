# Access 2003 form datasheet metadata

The source decoder keeps DefaultView (0–4) and ViewsAllowed (0–2)
as distinct form-level settings with the original default values of zero.
The open native form object reads the saved properties as Byte values;
changing them on this open preview is outside the supported scope.
These are saved view settings, not a claim that the current presentation
is a datasheet. Form and report layout geometry is unchanged.

The decoder independently retains explicitly saved ColumnOrder,
ColumnWidth and ColumnHidden on controls, including zero and omitted
values. Form Visible and Width remain independent. It also retains the
form's explicit datasheet font name, point height, weight, italic/underline
when present, row height, and gridline behavior/color. Missing optional
appearance settings are not filled with a guessed Windows preference.
The source definitions themselves remain unmodified.

This is the foundation for rendering actual form datasheets, especially
the original Kassa subforms. It does not yet change the native form view,
implement CurrentView or the full datasheet editing and focus/event model.

Access 2003 references:
- [DefaultView](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195838(v=office.11))
- [ViewsAllowed](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa663048(v=office.11))
- [ColumnOrder](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224067(v=office.11))
- [ColumnWidth](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224081(v=office.11))
- [ColumnHidden](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224064(v=office.11))
- [DatasheetFontHeight](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224215(v=office.11))
- [DatasheetGridlinesBehavior](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224235(v=office.11))

## Exact Access 11 source check

The verified Kassa handoff supplies 47 unchanged form layouts. The native
decoder matched 13 saved datasheet opening views, 33 explicit column
positions, 180 explicit widths, 20 explicitly hidden columns, 40 font
heights, and all 47 saved font names and gridline settings against the
original source. A source font name can be explicitly empty; that
remains distinct from an omitted property. In the actual read-only
ufrmJournal definition five direct bound text boxes are retained,
of which two are not hidden by the datasheet settings.

## Bounded native read-only presentation

A native Qt datasheet now opens for a supported saved DefaultView=2 form
when its source is loaded, all edit/add/delete policies are false, it has
only direct bound text boxes with attached labels, and it has no form or
control event bindings, timer, subforms or unsupported input masks. Its
rows are the form's existing typed recordset, not a second query. The grid
shows existing visible datasheet fields and omits hidden columns without
removing their underlying bound control values. Column width zero also
hides a column; this is independent of Form View Visible.

For the bounded column-order lane, explicit positive positions must form
a unique consecutive prefix, and normally at most one visible
unpositioned column may follow that prefix. The independently proved
complete visible native-authored source order can also establish the
additional authored-control tail; imported combinations are not guessed. Positive
saved widths and row heights use the native TWIP conversion, with explicit
font and both/no gridline settings applied. Missing appearance values use
the native defaults, not a claim about a Windows installation.

Selecting a cell changes the actual current form record. Existing record
navigation, requery and filter paths update the grid. The grid is not a
second independent editor; it does not accept cell edits or inserts,
and the existing read-only form policy is preserved. The underlying
bound controls remain available to VBA. CurrentView reports the actual
presentation (1 for the existing form layout, 2 for the native datasheet),
separately from DefaultView. Assigning CurrentView is unsupported, as
specified by the Access 2003 property documentation.

Editable or complex datasheets, view switching, active-cell/ActiveControl
and keyboard event parity, arbitrary ambiguous column positions, auto-fit,
partial-gridline modes, report/datasheet printing and Windows rendering
comparison are not implemented by this lane. Unsupported layouts
continue rendering the pre-existing form layout instead of claiming
they are datasheets.

Reference: [Access 2003 CurrentView](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224167(v=office.11)).

The initial read-only presentation milestone independently exercised
the unchanged original Kassa ufrmJournal against its pinned test database. It displayed the first
10,000 rows under the existing record-source display limit, matching
their descending physical IDs, text and exact Currency format output
against an independent SQL query. The two visible columns are Artikel
and Summe; the bound ID remains readable after moving to the last row
of that displayed set. The test verifies native behavior on the actual
source, not the Windows visual appearance or an unlimited recordset.
Ordinary direct Text output types are obtained from the query engine's
per-position physical UI-type metadata, separately from its exact
numeric transport map, not inferred from observed text.
The same unchanged subform SourceObject was also exercised inside the
original frmRegistrierkasse layout; at that first milestone its actual native grid retained 10,000
displayed rows and responds to a selected record without a dirty edit.

## Complete bounded read-only query membership

For qualifying read-only form datasheets, a non-direct query source
retains every record already materialized by the existing query engine,
rather than discarding records after the ordinary form preview's 10,000
limit. The same checked column projection determines both the eligibility
for that complete snapshot and whether to present the datasheet. The
existing query execution safety limit of 100,000 rows is unchanged.
Direct-table forms and unsupported or editable query forms retain their
existing bounded behavior. The grid and current-record navigation use
the same complete snapshot; no second query, automatic data mutation or
claim of unlimited Jet cursors is introduced.

The later complete-membership regression independently compared all
59,960 original ufrmJournal rows, in descending physical ID order,
with the native grid's text and formatted Currency output. The same
count is available through the form's RecordsetClone, and selecting
the final row reads the matching hidden bound ID. The unchanged
embedded SourceObject in frmRegistrierkasse likewise displays all
59,960 rows. A separate generated 10,017-row query verifies complete
read-only membership and record navigation, while an unsupported
editable query preview still has the original 10,000-row cap.

## Locked computed display columns and hidden Boolean/integer controls

The read-only datasheet lane can additionally retain a hidden bound
CheckBox with a proven Boolean or integer source type, without introducing
a visible checkbox editor. A locked bound TextBox with an existing Change
binding can be displayed read-only; the source control and its existing
module remain intact. This is not a new edit or event-dispatch path, and
other focus, mouse, keyboard and control-update bindings retain the earlier
boundary.

When a locked, formatted bound TextBox refers to a query output whose
compiler type is not established, a display-only path is accepted only if
every observed non-null value is a finite native Double. It uses the
existing normal-form numeric display adapter with no inferred Currency
type. Integer/tick, text, binary and nonfinite unproven output still
refuse this presentation. Empty rows do not invent values; any subsequent
source reload checks the complete current set again.

The actual original qryBon price and sum expressions have different
Access 11 metadata types (Currency and Double); the native query engine
does not yet prove their computed transport types. This lane does not
change that metadata or claim general exact numeric parity. Its aim is
to present the existing read-only output, with original display formats,
without replacing the original calculation or Change handler.

The focused original Access 11 Kassa barcode regression exercised
the unchanged embedded ufrmBon basket for unit and package cash sales
and the actual invoice-cancellation boundary. It verified the four
saved visible columns, original price/quantity/sum display against
independent physical rows, hidden bound article identity, and
the grid's empty/retained membership after payment or print cancellation.
The original event procedure and source query were not rewritten.
All physical modifications were rolled back on the disposable copy.

The open form edit/add/delete policies retain their existing writable
property behavior. Enabling one of them hands presentation back to the
existing form layout while the editable-datasheet lane is unimplemented;
disabling it restores the checked read-only grid when there is no
unsaved draft. CurrentView reports that actual presentation. This is
a bounded native fallback, not a claim that Access switches views on
these assignments. The original source's previous policy transitions
remain callable rather than introducing a new VBA refusal.

## Snapshot source policy

An explicitly saved or runtime-selected RecordsetType=Snapshot (2)
makes the form source read-only independently of its AllowEdits,
AllowAdditions and AllowDeletions values. The same checked native
datasheet presentation can therefore be used with those properties
still enabled. Returning to a Dynaset uses the existing form-layout
fallback if editing would be possible; the source itself is reloaded
through the existing runtime RecordsetType path. This does not equate
an unsupported native writable query with an Access Snapshot.

[Access 2003 RecordsetType](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173230(v=office.11)).

## Grouped record-source read-only mode

Microsoft's Access 2000/2002/2003 MDB [KB 209571](https://ftp.zx.net.nz/pub/mirror/ftp.microsoft.com/MISC/KB/en-us/209/571.HTM)
explains that a form over a non-updateable grouped query remains
non-updateable even with AllowEdits enabled. The grid recognizes a bounded
single-table qualified field projection with a matching GROUP BY list,
including numeric TOP/HAVING/ORDER BY, and a direct
qualified projection of one such installed saved query. It checks the
actual physical table without temporary shadows, the unambiguous original
query identity, and the current installed view schema. The form retains
its actual record-source result and all Allow* property values.

The proof is established for the loaded query and discarded on every
reload; replacement by an ordinary SELECT or TOP without GROUP BY does
not inherit it. No arbitrary foreign view, join, nested query, computed
field type, or missing native write adapter is considered evidence. This
is not a general writable-query or datasheet-editing implementation.

The original Kassa `ufrmMaxArtNr` form uses the direct saved
`qryArtikelMaxArtNr` projection with `TOP 1`, `GROUP BY`, `HAVING` and a
descending sort. Its single visible number is compared with an independent
physical maximum below 500000; all original Allow* settings remain True.
The ordinary INTEGER4 display kind is proved by the result's physical
field metadata. The separate `Max(...)` receipt-number helper initially had an unproved
computed output type; see the following bounded display lane.

## Single signed-Long MIN / MAX display

The bounded totals-source rule also accepts a single explicitly aliased
`MIN(Table.Field)` or `MAX(Table.Field)` over one proven physical Access
Long field, directly or through one checked qualified saved projection.
The numeric source declaration must agree with the physical backing; a
bare SQLite INTEGER, observed numeric result or arbitrary expression is
not a type witness. The loaded result must have the matching column,
at most one row, and Null or a native signed integer within the Long
range. Other numeric kinds, mixed projections and malformed storage do
not enter this lane. Only the form's display metadata is supplied; query
DAO field metadata, VBA values and stored source SQL are unchanged.

The original `ufrmqryMaxReNr` uses the pinned `qryMaxReNr` definition.
The original Access 11 query-metadata export identifies its sole field
as DAO Long (type 4, size 4), while the prepared physical source and
source declaration independently prove the Long value domain. The test
compares the real one-cell display with the physical receipt maximum and
verifies that the original Allow* flags remain true. No Windows visual
comparison, arbitrary aggregate type inference or editable datasheet
behavior is claimed.

Reference: [Microsoft Access SQL MIN / MAX](https://learn.microsoft.com/en-us/office/vba/access/concepts/criteria-expressions/min-max-functions-microsoft-access-sql).

The synthetic requery test exercises a maximum, a negative minimum and
all-Null data. Deliberately malformed physical Longs (out-of-range and
fractional) are rejected by the existing query engine with errors 6 and
13 respectively; the previous datasheet is no longer visible. Correcting
the test values and requerying restores the one-cell grid, while replacing
the saved query with an ordinary SELECT removes the totals proof.

## Editable existing-record text cells

A separate bounded native datasheet lane uses the existing form's direct
physical table, complete loaded membership and ordinary Dynaset. It
initially supported simple event-free bound forms with editing enabled
and additions/deletions disabled. Plain visible bound text boxes can be
edited; explicitly locked controls and generated fields remain read-only.
Unsupported writable field types, input masks, formats, complex controls
or policies retain the established Form View rather than silently
presenting an incomplete edit capability. The full Access datasheet focus and control-event model is still open;
the bounded new-record and deletion lanes are described below.

The native cell editor sends its committed text through the existing
bound-control draft, dirty and validation paths. The current record's
uncommitted values are shown over the shared rowset without replacing it
or issuing a second SQL update. Record navigation and Save Record use the
existing physical form transaction; Undo restores the original values.
The row remains dirty if a table constraint cancels navigation, and the
failed selection is returned to the unsaved record. Locked bound values
changed programmatically remain visible in the shared draft, without
allowing a user cell edit. Selection alone or an untouched empty Null
cell does not turn it into zero-length text.

Access 2003 references: [Dirty](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195847(v=office.11)),
[OldValue](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa172955(v=office.11)),
[Undo](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221630(v=office.11)),
[Dirty event and record save](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211370(v=office.11)).
The native Qt delegate commits a cell before the shared form record is
saved; exact per-keystroke Access Dirty/Change/focus timing is not claimed.

## New records in the same bound datasheet

The plain text native-table lane now honors AllowAdditions independently
of AllowEdits (with AllowDeletions still disabled). A virtual last `*`
row selects the form's actual new-record slot, including an empty table.
The selected new row shows the existing bound field/control defaults;
merely opening or leaving it does not write a row. Its drafted cells use
the same insertion state and current-record buffer as Form View. Editing
is enabled only for permitted existing rows or the enabled new slot.
Undo restores the defaults and does not insert; Save Record or successful
record navigation uses the existing insertion transaction and generated
key, reloading the saved row and the next virtual slot. A constraint
failure preserves the dirty new-record draft and returns selection to it.

The native GUI test creates real SQLite records through the cell editor,
checks unchanged storage before saving, the generated key and default
field, failed/undone insertion, selection without insertion, additions
with existing records locked and a completely empty source. Exact visual
record-selector and simultaneous blank-row timing, general new-field
editors and imported writable query forms remain outside this lane.
The bounded record selection and deletion lane is described below.

Access 2003 references: [NewRecord](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa172942(v=office.11)),
[DefaultValue](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195837(v=office.11)),
[AllowAdditions](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223265(v=office.11)).

## Record selector, copy and deletion

The bounded native table lane also supports record selection and deletion
through the datasheet's vertical record selector. A persisted row click
first uses the existing form's navigation and save logic and checks its
actual identity. A failed dirty-row save must not select a different
record. The real form record selection is shown across the row; clicking a
cell or pressing Escape clears it. The virtual new-record `*` row is not
a deletable persisted record.

Delete on a selected row, the existing Ctrl+- record shortcut, and
Ctrl+C on a selected row dispatch the same native form record commands
used by Form View. Ctrl++ likewise uses the existing New Record command.
There is no independent grid SQL deletion or clipboard implementation.
The existing transaction, source identity, foreign-key checks and native
confirmation with default No are retained; declining confirmation restores
the record. A failed validation or reference constraint leaves the
original row present. If additions are disabled, deleting the last row
leaves a genuine empty datasheet.

The Access 2003 [AllowDeletions](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223285(v=office.11))
and [AllowEdits](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223291(v=office.11))
properties govern deletion: the latter specifically disables Delete Record
when False. Both must permit deletion. Merely enabling AllowDeletions on
an existing read-only form does not enable edits or deletion. The test
covers selection, existing typed record copy, FK refusal, cancel/accept,
both policy refusals, ordinary cells and the new-record row not becoming
record selections, blocked dirty navigation and the empty result.
Read-only form datasheets now support adjacent full-record keyboard ranges
and complete Select All on the proved rowset (including the original
59,960-row Kassa journal). The bounded event-free direct table lane
also supports adjacent persisted-record ranges and selecting all stored
records via Ctrl+A, Ctrl+Shift+Space or acCmdSelectAllRecords. Shift+Space
marks a record, Shift+Up/Down extends or reduces the range, and dragging
from a visible record selector extends or reduces the stored-record
range. The row-height resize grip remains separate; release or a changed
view context ends the drag, and the virtual new record is never selected.
This visible-header drag is verified on the original journal and the
bounded editable table lane. Complete read-only form datasheets also use
Ctrl+Space to select/toggle the current column and Shift+Left/Right to
extend or reduce the visible column range. The selection retains the
actual current record, reports its real SelTop/Left/Height/Width, and
copies only the selected visible columns with headings. The original
Kassa journal's 59,960 rendered amounts were copied and checked, including
range extension/shrink and cancellation via Ctrl+Space, Esc, SelWidth=0
or navigation. The source rows remained unchanged. The bounded complete
ordinary editable direct-table form lane also supports Ctrl+Space and
Shift+Left/Right for selecting and copying visible stored columns; the
virtual new row is excluded. Its typed clipboard retains exact Currency
units and Null versus zero-length text, including an expanded two-column
selection. Escape or loss of the proved range context clears the
selection without changing the current record or saving a draft. This
scope covers selection and copy, not column deletion or range editing.
The proof is independent of permission to delete records, and permits
unbound command buttons whose callbacks are absent from the datasheet.
Bound control/form callbacks remain outside this lane. Losing the proved
editable context clears selection; merely disabling record deletion does
not. The separate row-range deletion proof is unchanged. The integrated
native authored form test uses its actual generated buttons and verifies
the first click and subsequent drag-to-reorder.
A plain left click in a visible header interior now selects that column
in both proved lanes, focuses the clicked field and retains the current
stored record. It uses the same range and copy path as Ctrl+Space. A
resize-grip click or double-click remains separate. Dragging from an
unselected header now extends or shrinks the contiguous visible column
selection, without changing column order, including a return to the
starting column. A subsequent drag of an already selected single column
uses the existing checked reordering path. A subsequent drag of a selected
contiguous multi-column block moves the whole block in its original order,
using a visible insertion guide and one checked presentation commit on
release. A drop into the existing block changes nothing. Hidden columns
or an unproved visible header order refuse movement instead of inferring
their position. The editable and snapshot tests verify real header
selection and clipboard values; four-field native tests additionally
verify movement in both directions, guide visibility, exact column order
and widths, unchanged record and physical data, and refusal with a hidden
column. The original Access 2003 help distinguishes selection and moving
a previously selected column: [Move a column (MDB)](https://documentation.help/MS-Office-Access-2003/achowMoveFieldsInTablesDesignViewS.htm).
In both the complete read-only navigation lane and the bounded ordinary
editable direct-table lane, F8 also opens the Extend state (EXT indicator),
plain arrow keys extend the actual visible stored-cell rectangle, Shift+F8
undoes the previous extension, and Esc or record navigation exits the
mode. Ctrl+C copies the selected rectangle as cell text without treating
it as a record selection. The actual original journal verifies a 2×2
rectangle, exact four-cell copy, both undo steps, and exit/status
restoration. A previously selected, focused cell rectangle in either proved lane
also accepts VBA SelTop, SelLeft, SelHeight and SelWidth changes within
the actual stored and visible bounds. The native implementation leaves
keyboard Extend mode while preserving the programmatic selection and
current record. Out-of-bounds writes leave the previous rectangle intact;
zero width/height clears it. Whole-column height and row-selector left
restrictions remain enforced. The original journal verifies a moved 2×1
rectangle and exact two-cell copy, plus the refusals. In the editable
direct-table test, the 2×2 rectangle excludes the new-record slot, copies
displayed values without headings or typed record MIME, and supports a
moved 1×1 rectangle, invalid dimension refusal and reset. Losing the
proved range context clears the selection without editing rows.
Dragging from the left edge of an ordinary visible field now creates a
stored-cell rectangle in the two proved lanes, distinct from a normal
editor click, checkbox or lookup interaction. The active record follows
the starting field, not the dragged endpoint; the rectangle shrinks or
extends within visible stored rows and never includes the virtual new
record. Release preserves the selection for plain-text copy without
headings, and Escape clears it. A bounded stored-row rectangle (up to
1000 records and 255 fields) in the proved writable direct form lane
also carries exact native typed values and physical field names using
the same schema-checked encoder as record/column ranges; external
text stays cell-only. Read-only and unproved typed rectangles retain
their previous plain-text behavior. The actual one-row copy/paste
test verifies Null versus zero-length text, exact Currency, Byte and
Date/Time between two native forms. A two-row rectangle additionally
verifies the existing named PasteAppend route into a separate physical
table, including generated IDs, exact Currency and an omitted target
field's literal default. The native
four-field test and the exact
original journal regression exercise these actual mouse paths.
Unselected rectangle initialization, repeated F8 word/field/record/all
escalation and multi-record rectangle writing remain separate. References:
[Access 2003 keyboard help](https://documentation.help/MS-Office-Access-2003/AccessKeyboardShortcuts.htm),
[SelHeight](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196575(v=office.11)),
[SelTop](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196580(v=office.11))
and [SelLeft](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196576(v=office.11)).
Record/column selection Ctrl+C copies visible fields and headings
as external text. A bounded complete
ordinary direct-table range with uniquely resolved visible physical field
names also carries the existing native typed grid clipboard. A renamed
TextBox is resolved through its proved direct ControlSource, so clipboard
field headings use the physical field, not the control name. This preserves
the distinction between Null and zero-length text and exact Currency units.
Paste Append into a supported direct event-free form matches those field
names, omits generated counters, and allows an omitted unbound destination
field only when its physical literal default or nullable no-default status
is proved (and agrees with available table metadata). The latter inserts
Null; a missing required/defaultless field still refuses the append.
Ambiguous bindings remain text-only. Existing generic and single-record
clipboard contracts stay unchanged. The verified native tests copy two
visible fields into separate tables, preserve both Currency values and
Null/empty text, apply the destination's omitted literal default or Null,
and leave the source rows intact. Complete Windows clipboard and
dynamic/default override semantics are not claimed. References:
[Access 2003 copy data](https://documentation.help/MS-Office-Access-2003/acdecCopyMoveDataS.htm)
[DefaultValue](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195837(v=office.11))
and [Access 2003 INSERT INTO](https://documentation.help/MS-Office-Access-2003/dasqlinsertinto.htm).
The virtual new-record slot is excluded even when the complete stored
rowset is selected and deleted. The actual selection is reflected in SelTop/SelHeight/SelWidth.
The editable range Delete/RunCommand uses one transaction with exact
observed physical values and identity per selected row. A conflict or
foreign-key restriction on a later selected row rolls back earlier deletes.
The existing native record warning is shown once for a valid group when
warnings are enabled; refusing it restores all rows. With warnings disabled
no extra dialog is added. A successful group deletion leaves the following
record as current. This path is limited to 1,000 records, complete ordinary
direct tables with no form/control callbacks, filters, linked or projected
query sources, SQL triggers or cascading referential delete actions.
The original eventful and linked paths retain their existing single-record
semantics. Access 2003 documents separate per-record Delete callbacks and
a BeforeDelConfirm after all selected records
([Access 2003 BeforeDelConfirm](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211249(v=office.11)));
the complete multi-record event order, exact Windows confirmation
behavior and imported writable query forms remain outside this lane.

## Paste into a selected text, number or date field

Ctrl+V in navigation mode on a supported editable TextBox cell
accepts single-line clipboard text through the existing cell edit and
control validation pipeline, including the already supported numeric,
Currency and Date/Time fields. The physical record remains unchanged
until the ordinary save/navigation action, and Escape can undo the draft.
A locked field, a tab-separated block or a typed record/grid clipboard is
not interpreted as a single text field. The normal active cell editor
continues to handle its own paste. Native tests verify draft, undo,
navigation save, locked-field refusal, block refusal and editor paste.
An eventful imported control still uses its existing normal Form View
fallback; its actual Dirty/Change/BeforeUpdate/AfterUpdate route was
regression-tested. The numeric/date paste tests verify actual exact
Currency units from decimal comma input, Austrian and US numeric dates
with 24-hour time, ordinary save, and rejection/correction/undo of
invalid amounts, Byte overflow, invalid calendar dates and invalid times.
Manual unmasked Date/Time field input uses the existing proved regional
date order and a checked numeric time before the same physical date
codec; the date mask and programmatic VBA assignment paths are unchanged.
The current virtual new-record slot also accepts this same single-field
paste. Native tests verify text and regional Date/Time drafts, restoring
literal defaults with Escape without inserting a record, a valid saved
date with a generated ID, an invalid date draft, and add-only editing.
The distinct explicit current-record rectangle route accepts a matching
one-row plain TSV selection of one or more visible, ordinary writable
TextBox fields in a clean proved direct-table form. It validates shape,
physical bindings and editability first, then uses the existing checked
field buffer; no SQL write occurs before the ordinary record save. The
native test verifies exact Text, Austrian Date/Time and Currency edits,
physical rows untouched until Save, restoration by Undo, and a rejected
second-field date rolling back the newly staged record. A locked field,
mismatched shape, empty plain value or multiline plain cell is refused
by the plain TSV route. A separate one-row native typed grid clipboard
with matching physical field names preserves Null versus zero-length
text, exact Currency ticks, Date/Time and checked native integer types.
It validates representability and round-trips the actual buffered field
values before any ordinary record save. A real direct-form source copy
and target paste verify Null/empty separately, 9,007,199,254,740,991
Currency ticks, a canonical date and Byte 255; incorrect field names
and Byte overflow are refused without modifying rows. The single-record
append clipboard MIME remains distinct and is not pasted into this
rectangle. Existing active editor and single-field navigation paste
remain distinct. The explicitly selected current-record rectangle
also supports the Access 2003 built-in VBA command
`DoCmd.RunCommand acCmdPaste` (191), using the identical checked
keyboard paste path. Actual VBA procedures verify plain and typed
clipboard success with ordinary record Save, missing matching selection
for a typed block and malformed shape refusal. The command also handles
an ordinary focused writable datasheet field through the same single-field
buffer as Ctrl+V, or a supported actual focused TextBox editor (including
F2 and ordinary Form View) through its native paste operation. The
eventful original-style Form View test verifies actual Dirty/Change
during VBA paste and BeforeUpdate/AfterUpdate on Save; a grid editor
test verifies the draft and Undo. Unavailable or readonly focus is
refused, and a typed range without an explicit matching rectangle is
not interpreted as an ordinary field. Access 2003's precise partial-error behavior,
multi-record paste, external Windows typed clipboard and eventful native
grid presentation remain separate. See
[Access 2003 RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11)) and
[Access 2003 copy data](https://documentation.help/MS-Office-Access-2003/acdecCopyMoveDataS.htm).

The native Bearbeiten menu resolves the current project's actual focused
form datasheet, including its independent form window. Copy accepts an
already selected supported record, column or field rectangle; Paste uses
the same checked field buffer for a matching rectangle or an ordinary
writable field. The temporarily focused menu does not change the selected
record or authorize a different form. The existing supported Select All
scope is preserved. In a navigation-mode current form draft, Undo uses the
existing form Undo event and record buffer; the same scoped operation is
available through acCmdUndo (292). No new form Cut, Delete or Redo behavior
is implied. Text editors and table/query menus retain their existing routes.
Menu paste does not save the record implicitly.

Find, Find Next and Replace in Bearbeiten route to the actual focused
native form datasheet, preserving the selected source field and the
existing typed search / writable text replacement validation. The
Access 2003 Records > Sort submenu and acCmdSortAscending / Descending
also route a stable selected bound TextBox on a complete direct table
datasheet to the existing native OrderBy implementation. The actual
current primary row remains selected after sorting. The same command now
accepts a complete, explicitly read-only, stable one-table SQL projection
with an independently proved single integral primary key output, including
a hidden or aliased key. The row is selected by that key before the normal
record-load path; no writes are enabled and the original source is not
rewritten. Loss or ambiguity of the anchor refuses the sort and restores
the previous order. The exact original ufrmJournal's 59,960 actual Currency
values are compared in both sort directions against independent physical SQL,
including its selected hidden ID and read-only state. Writable query
overlays, keyless or joined sources, linked subforms, active filter overlays,
transient editors, eventful query sources and arbitrary ranges remain outside
this scope. Complete Windows collation and event parity remain open. The actual focused
read-only unlinked embedded form datasheet is also a separate data-command
target. Screen.ActiveForm remains the main form; Screen.ActiveDatasheet
returns the focused child. The native menu, VBA selected-field FindRecord,
Sort, Copy and Select All target that same child; a read-only child cannot
send Delete/PasteAppend to the parent. Menu target identity is revalidated,
and writable, linked and nested embedded scopes are not broadened. Original
frmRegistrierkasse/ufrmJournal layout integration and a real native main-window
menu regression exercise the separate parent/child focus and unchanged parent.
See [Access 2003 ActiveForm](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223199(v=office.11))
and [ActiveDatasheet](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223196(v=office.11)).
GoToControl and default acActiveDataObject GoToRecord now follow this same
focused read-only embedded datasheet. Explicitly named form targets and
ActiveForm remain separate. Existing native record navigation and validation
also back Records > Go To (First, Previous, Next, Last, New), Save Record and
Delete Record on supported focused navigation-mode native datasheets.
Read-only data is never offered New, Save or Delete; the existing delete
warning/rollback policy remains unchanged. Actual original journal
navigation checks the hidden field refusal, final and absolute record
positions, and named unbound parent refusal. The actual authored GUI test
adds/saves/deletes a disposable native record through menu actions, and
two read-only table/embedded contexts verify the disabled writes.
Transient editor, arbitrary query and complete Windows menu/event behavior
remain separate. See [Access 2003 GoToControl](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212412(v=office.11))
and [GoToRecord](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212415(v=office.11)).
See Microsoft's
[Access 2003 OrderBy property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173175(v=office.11))
and [Access 2003 RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11)).

## Date/Time cells in the same record buffer

The bounded editable-table lane admits a declared Date/Time field with
blank or General Date format and no input mask. The cell displays the
existing native Access date formatter; editing uses the underlying raw
ISO value and the already implemented form DateTime validation path,
including its bounded numeric regional date entry. An unchanged edit
must preserve the date and time, not reinterpret the localized display.
The canonical value is used for the row draft after successful validation;
an invalid pending date remains visible as typed text, blocks record
navigation and can be corrected or undone. Clearing the cell produces
Null through the same bound control conversion. No parallel SQL editor
or new date parser is used. Arbitrary locale-specific date-time syntax,
other formats, input masks, and query-source writes are not part of this
addition.

The native GUI test checks General Date display, exact date and time in
an unchanged editor, changed timestamp without a premature database
update, failed date validation/navigation, correction and Undo, explicit
Null, and a new DateTime record. The original Kassa `Zeitpunkt` format is
General Date, but the original imported partial query form still needs
its own writable-source proof; this is a native-table test, not yet that
original form's writable behavior.

## Checked partial single-table query forms

An imported flat, event-free Dynaset datasheet may use the same record
buffer when its inline selection is an unfiltered, unaliased partial
projection of one physical writable table. The projection must contain
the entire primary key, all omitted columns must be ordinary nullable
columns, and the complete rowset must fit the existing 10,000-row
bounded writable form path with a real unshadowed row identity. Neither
a joined result nor a TEMP shadow is a writable table. The existing physical query proof is revalidated
before mutations; the saved query SQL and Allow* properties are retained.
Where saved column positions are absent, this lane accepts source order
only when every visible control and the complete query result agree in
order.

Existing changes use the same bound field validation and query savepoint,
new rows use the existing generated-key and table-default path, and
record deletion uses the existing record commands and confirmation.
Omitted fields are not written during an edit; new rows let the database
supply defaults or Null. The projection-specific path does not expand the
native full-query DAO AddNew/Delete, DataEntry, bulk append or arbitrary
filtered/aliased query support.

The exact original Anmeldejournal form (157 physical records, three
columns including the generated key and General Date timestamp) is
exercised with real cell editing and a new/deleted row on a disposable
transaction. The separately queried omitted columns and restored source
digest are checked. Synthetic tests include source/default preservation
and rejection of filtered, aliased, required-omission, no-rowid and shadow sources.

## Proven integral and exact Currency cells

The same native form buffer now accepts declared Access Byte, Integer,
Long Integer, and exact four-place Currency fields with ordinary numeric
display formats. Formatted display and typed editor values are separate;
Currency editing exposes the nominal amount, never the physical
ten-thousandths counter. The existing typed value codec enforces range
and format and handles exact decimal rounding. Plain locale decimal
separators use the existing bounded locale adapter; grouping and
arbitrary formatted input are not inferred. Integral entry uses the
existing integral text codec, not a new floating-point parser.

Invalid drafts stay visible without saving or changing the selected row;
correcting them or Undo uses the usual form buffer. Null, new rows,
generated identities, and integer/monetary extrema are exercised in
both direct and checked partial-source forms. For the latter, the
existing complete 10,000-row write limit is checked in the source
transaction before allocation; a refused new record leaves the draft
and counter intact, while existing rows remain editable and deletable.
The focused capacity regression verifies 9,999 → 10,000, refused 10,001,
then a real deletion and recovery of new-record insertion.

## Authored opening view

The native form designer's DefaultView setting now persists Single Form
(the existing default) or Datasheet. Access 2003 documents this saved
opening view and its separate relationship to ViewsAllowed:
[DefaultView](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195838(v=office.11)).
The new stored option schema preserves earlier schemas for unchanged
single-form settings. The datasheet setting produces ordered field
columns, saved width and attached captions without changing the saved
Form View geometry. Access 2003
[ColumnOrder](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224067(v=office.11))
is one-based for displayed field controls, and does not apply to
CommandButton objects. Only the native designer's known generated
record navigation/save buttons are skipped as non-field columns in the
bounded authored datasheet. Their Form View definitions are retained;
custom auxiliary controls and eventful forms keep the existing fallback.
Previously supported imported layouts are not broadened by that marker.
A native complete, unaliased, unfiltered editable query can use this
same form buffer when the original physical identity proof succeeds.
The pre-insert limit check remains in the same checked query transaction.

The native GUI regression creates and saves an authored table form with
a custom column caption, sets/reset/reselects the opening view, reopens
the persisted definition, and edits through its real bound data grid.
A saved native complete physical query form is also reopened and edited.
The rest of the form designer's earlier property versions are retained;
arbitrary controls, views and event parity remain outside this lane.

## Opening versus changing the live view

The Access 2003 [OpenForm method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220276(v=office.11))
distinguishes the default/omitted acNormal argument (Form View) from
acFormDS (Datasheet View). The native document host now routes these
requests independently of the stored DefaultView, including positional
VBA in a native standard module. Opening from the database navigator
still uses the stored opening view. An explicit unsupported datasheet
request fails rather than silently opening a different view.

The native View menu and [RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11))
commands acCmdFormView and acCmdDatasheetView switch a supported already
open bound form without requerying, reopening or saving it. The selected
record and the stored DefaultView are retained. The saved
[ViewsAllowed](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa663048(v=office.11))
setting restricts the destination view, including the two asymmetric
opening-view combinations. The regression exercises both directions,
all six opening/allowed combinations, and the same live document and
physical rows. Dirty drafts, active editors, unsupported controls or
incomplete loaded data, and popup/unrelated modal contexts retain an
explicit unsupported boundary; this is not a claim that Access 2003
itself refuses all those transitions. Continuous, Pivot and Design
views, eventful transitions, dynamically assigning the saved view
properties, and changing the view through OpenForm on an already-open
document remain outside this supported lane.

## Independently authored view permissions

The native designer stores the allowed views independently of the
opening view. Existing option schemas remain canonical when allowed
views are Both; an explicit Form-only/Datasheet-only restriction is
stored in the new full version 10 option schema. Existing ordinary
native form definitions require no rewrite: the generated bound-field
layout now carries explicit datasheet position and width, as well as an
internal exact identity of its pre-existing separate label. The original
normal-form control ordering and label geometry are preserved. The
datasheet uses that label's caption only when the exact association is
present. Previously unsupported auxiliary controls are not made
editable simply because metadata exists.

The GUI regression creates, saves and reopens a normal-start native
form with only Datasheet allowed, edits the real bound grid, then edits
the stored design to allow only Form and confirms the next opening.
An older native normal-form definition without the new option is also
opened and switched both ways; its stored JSON remains unchanged.
These additions are scoped implementations rather than completion of
the broad fixed catalog requirements.

## Live datasheet column properties

Access 2003 documents distinct [ColumnWidth](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224081(v=office.11)),
[ColumnHidden](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224064(v=office.11))
and [ColumnOrder](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224067(v=office.11))
control properties. The active supported native grid exposes these
properties through its bound controls. Positive widths are expressed in
twips, -1 selects the native default, and -2 fits the native visible
text using Qt's visible-area delegate measurement
([ResizeContentsPrecision](https://doc.qt.io/qt-6/qheaderview.html#setResizeContentsPrecision)).
Zero hides a column while retaining its pre-hide width for restoration.
ColumnHidden remains independent of Form View Visible; a historic
source width of zero without a prior width cannot be safely unhidden.
Reordering is limited to complete visible columns with proven current
positions; hidden-column relative placement is not inferred.

These operations adjust the current native grid, not the physical
record or underlying form definition. The existing column projection
and data proofs are checked before changing the view. Dirty drafts,
active editors, unsupported controls or arrangements (including a
last-column hide) retain an explicit unsupported boundary rather than
losing data. The regression checks actual grid width, caption order,
hide/restore and selected row, the unchanged physical data and saved
form JSON. This is a live presentation lane: persistence of runtime
design changes, arbitrary controls, direct header dragging/resizing
and independent Windows font measurements remain open.

## User format commands and row height

The active supported form datasheet exposes Column Width, Row Height,
Hide Column and Unhide Columns through the native Format menu. These
are the same current-document property operations as the VBA route,
not separate writes to the table. The width/height dialogs use points,
converted to twips; width offers the native default, visible-text fit
and an explicit numeric size. Hidden columns are listed for
restoration only when their original width and supported visible
projection can be proven.

Access 2003 [RowHeight](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196556(v=office.11))
expresses the form datasheet row height in twips; True selects the
default for the active font. The native grid remembers its default row
height before applying a saved or requested explicit setting. Positive
sizes use the existing twip conversion, and the default restores the
native default rather than guessing a Windows font metric. Zero height
and out-of-range native header sizes are refused. The Format actions
operate on the still-active form/control after any dialog returns,
and retain the same clean-record and projection boundaries as the
VBA column setters.

The GUI regression exercises the actual width and row-height dialogs,
VBA row height and default, hide/restore menu actions, selected row and
unchanged saved form definition. The exact Windows default font
metrics, persistent runtime form design edits, multi-column formatting
and direct header drag/resize remain outside this lane.

## Direct column header gestures

The supported active form datasheet also permits a native horizontal
header resize and column drag where its current projection is proven.
A mouse gesture retains the original visual section sizes and order;
on release the existing ColumnWidth or ColumnOrder operation validates
the actual change. The grid restores the pre-gesture visual state
before committing the model change, discards stale queued gestures
when the model generation changes, and does not change the selected
record or save a draft. A double-click at the column resize handle
uses the same visible-text fit path as the width command. Dirty
records disable the presentation gesture; hidden columns still
prevent unproven relative reordering. The underlying document
definition is not changed.

The native GUI test exercises actual mouse drag, auto-fit and column
reorder against the form's current data grid. Windows visual measurement
equivalence, arbitrary datasheet controls and persistence of runtime
format changes remain separate acceptance work.

## Direct row-selector height gesture

The Access 2003 RowHeight reference above describes dragging the lower
border of a record selector to adjust every row. The native form
datasheet distinguishes that grip from ordinary record selection.
A drag shows a temporary guide and commits the same checked uniform
RowHeight operation as the Format menu, with no individual row override.
It preserves the active record and clean record buffer; a dirty record
cannot be saved or navigated by grabbing a resize grip. Model changes,
scroll changes or an intervening height change invalidate the gesture.
The native GUI test verifies all existing rows and the new-record row,
default height restoration, regular selector navigation and the dirty
record boundary.

## Form-module VBA property references

Explicit Me.RowHeight and unqualified RowHeight in the active native
form module route to the same checked live property implementation as
Forms!name.RowHeight. CurrentView, DefaultView and ViewsAllowed readbacks
use the same form-object route. Read-only and design-only assignments
retain their existing explicit errors. The test runs actual form-module
procedures, checks real grid dimensions and unchanged record data, and
exercises both explicit and implicit property references. It does not
claim runtime design mutation or native Windows font metric parity.

## Independent saved datasheet layout

For a standalone native authored physical-table form with an exact owned
source revision and a proven ordinary datasheet projection, layout saving
on close is separate from record saving. Explicit acSaveYes commits only
the versioned row-height and named column layout metadata; acSaveNo
discards that layout, not records that were committed. Prompt mode asks
only when the proven layout changed, and Cancel leaves the form open.
The stored normal-form control geometry, DefaultView and other definition
properties are unchanged. Reopening reapplies the validated layout. The
source revision is compared before writing; imported forms cannot be
rewritten by this command. Ordinary designer geometry/caption edits
retain the layout for the same field set and source; structural source
or field changes invalidate this bounded overlay. Exact Access 11
close-event timing and embedded/linked or query layouts remain separate tests.

### Save Object while the form remains open

Access 2003 [Save method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220726(v=office.11))
saves an open object; the supported owned form-layout lane now routes
explicit DoCmd.Save acForm/name, active DoCmd.Save, RunCommand acCmdSave,
File/Save Form and Ctrl+S through the same revision-checked layout
commit as close. Saving the layout never saves a pending record. Normal
record Undo retains the independently saved layout. A named active
object cannot be saved under a new name. Other object types and unproven
form sources remain outside this lane.

## Built-in Format commands and column visibility

Access 2003 [RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11))
includes the ColumnWidth, RowHeight, HideColumns and UnhideColumns
commands. Native menu actions and the actual DoCmd/Application.RunCommand
now share the same active-form checks and real format dialogs. Dismissing
a measurement dialog makes no layout change; exact Access 11 cancellation
error propagation is not asserted. The Unhide Columns dialog supports
checking or clearing multiple independently proven columns, and validates
the entire proposed visible projection before applying any of it on Close.
The current record and data are not saved or changed by these operations.
Historical hidden widths without a proven restoration and unsupported
columns are not guessed; last-column removal remains refused. Adjacent
header range selection and exact Windows dialog rendering remain separate.

## Continuous Forms (read-only detail scope)

Access 2003 [DefaultView](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195838(v=office.11))
value 1 repeats the detail section over multiple records. The native
continuous renderer draws actual bound read-only record values in the
designed repeated detail geometry, with record selection and keyboard
navigation sharing the existing form record state. It is not a screenshot
or a datasheet substituted for a continuous form. The first lane covers
flat standalone non-eventful read-only forms with simple bound text fields
and labels, no header/footer, no incomplete rowset, and supported types.
DividingLines and record selectors apply to the repeated section. Native
authoring supports the continuous default in this read-only scope; explicit
normal opening and switching back from the supported datasheet keep the
continuous Form View identity and the same record. Unsupported imported
continuous layouts retain the clearly labeled existing single-form fallback;
a native authored continuous form that cannot prove the renderer is refused.
The initial lane did not cover editing/focus, events, linked/embedded
forms or header/footer behavior; the following sections describe subsequent
bounded additions. Exact Windows visual comparison remains open.

## Continuous form header and footer

The bounded read-only continuous detail view can additionally display a
saved FormHeader and FormFooter containing static, non-eventful labels.
Each band is rendered once, outside the vertically scrolling detail list;
its horizontal position follows the detail viewport, including the
record-selector offset. The saved section height, background color and
label geometry are retained. The renderer excludes print-only sections
and labels from the on-screen continuous layout; a print-only or hidden
detail section does not qualify for the renderer. Switching to Datasheet
view hides the bands; returning to Form View restores the same record.
Bound or interactive header/footer controls and other complex form
sections remain outside this lane. No form-printing or editable
continuous-control parity is implied.

References: [Access 2003 Section object](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223139(v=office.11)),
[DisplayWhen](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195851(v=office.11)).

### Live VBA appearance of continuous forms

The supported continuous-form renderer refreshes from the same live
control properties used by the normal form: label Caption, font, ForeColor,
BackColor, BackStyle, TextAlign, and a bound text box's Format and
DecimalPlaces. Section BackColor likewise repaints the actual band or
detail. Static label DisplayWhen and header/footer Section Visible and
DisplayWhen may be changed in the bounded continuous form, including
while its datasheet is visible. These presentation changes do not
navigate, requery or save a record. Hiding the detail section, complex
interactive bands and ordinary single-form section visibility remain
outside the implemented mutation scope. Printing is not implied by
setting a print-only property.

References: [Access 2003 Visible](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa663049(v=office.11)),
[BackColor](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223931(v=office.11)),
[Caption](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224013(v=office.11)).

## Editing existing records in continuous forms

For a flat, event-free, direct physical table form with AllowEdits enabled
and AllowAdditions/AllowDeletions disabled, existing plain Text fields
can now be edited in the continuous layout. The current record uses the
actual bound TextBox instances rather than a second cell editor; the
other repeated detail sections display the loaded records. Protected
AutoNumber or locked controls remain read-only. Focus, pending control
changes, Escape/Undo, record navigation and explicit Save Record use the
existing form record buffer and checked physical write path. Switching
to the datasheet restores the actual control widgets to their original
canvas before switching back to the same clean record.

The native designer refuses unsupported editable continuous definitions
with writable non-Text fields, additional controls, bound lookups, input
masks, or authored events/code instead of saving a form that cannot open
in this lane. Read-only continuous layouts and existing other form modes
remain distinct. Record deletion, eventful controls, linked subforms and exact Windows
visual/keyboard parity remain outside this lane. The supported typed
editing and new-record extensions are described below. Tests use actual typing,
Tab focus (without a record save), mouse record navigation, Escape,
Shift+Enter, view switching and physical-table row comparisons.

### Existing-record typed entry

The same actual current-record controls now support Jet Byte, Integer,
Long, exact Currency, and Date/DateTime with the checked standard
formats. Authoring and runtime share a field-type eligibility check.
User text in these live controls uses the existing checked typed form
draft codec: integral ranges, exact Currency including Austrian decimal
comma, and DateTime validation. Invalid input prevents the normal
record save/navigation; both the active physical row identity and other
rows are retained. Empty Currency/DateTime input becomes Null through
the ordinary form control commit path. The regression uses actual
mouse and keyboard editing, Tab, failed and successful record
navigation, Shift+Enter, Escape and independent physical reads. The
plain-text regression also exercises a rejected record update and
navigation attempt before correcting the same row. Writable Double,
Single, exact Decimal, complex input masks in continuous detail,
and multi-row edit operations are not part of the existing-record lane.
New records use the separate insertion path below.

### New records and independent edit/add permissions

A supported direct-table continuous form now includes a single new-record
slot at the end when AllowAdditions is enabled. The record selector shows
an asterisk for that position; selecting it uses the form's actual
new-record state, bound controls, table defaults and AutoNumber handling.
Leaving an untouched new slot or undoing its draft does not insert a
physical row. Shift+Enter uses the existing checked record save, and the
saved row becomes an ordinary record with a fresh new slot available.

AllowEdits and AllowAdditions are separate: an add-only continuous form
keeps all existing bound widgets read-only while allowing the new slot
to be edited. After saving, the new physical row becomes read-only.
Changing AllowAdditions on an existing row updates the new-slot
membership without changing that record. Tests exercise mouse selection,
actual typed input, default values (including an omitted field), generated
identity, Undo, an initially empty table, and independent physical reads.
Eventful/linked forms and exact Windows rendering remain separate scopes.
The bounded record-deletion and DataEntry extensions are described below.

References: [Access 2003 AllowAdditions](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223265(v=office.11)),
[NewRecord](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa172942(v=office.11)),
[AllowEdits](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223291(v=office.11)).

### Record selectors, record copy and deletion

In a supported direct physical table continuous form, clicking the actual
record selector selects the current record using the shared form record
command state. A failed validation during navigation prevents selection
of the intended different row. Escape clears record selection; Ctrl+C
uses the existing record clipboard format, including bound source values
that are not visible as controls. The new-record slot is not a selected
physical record.

For event-free forms, Delete on a selected existing record invokes the
ordinary native confirmation and checked physical delete path. Canceling
the confirmation leaves the source unchanged. Deletion requires both
AllowEdits and AllowDeletions, consistent with the Access 2003 AllowEdits
description of the Delete Record command. No unselected record is deleted,
and the next active record is determined by the ordinary form navigation
state. Multi-record selection, eventful deletion sequences, linked subforms and
exact Access clipboard interoperability are not covered by this lane.

References: [Access 2003 RecordSelectors](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173228(v=office.11)),
[AllowEdits](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223291(v=office.11)).

### Continuous DataEntry

A direct-table, event-free continuous form can open in DataEntry mode.
When AllowAdditions is enabled, the existing form recordset loads only
rows inserted in the current entry session and a new-record slot. The
continuous renderer verifies the complete identities of these real
records before displaying them; it does not run an independent query or
invent an editable row. The initial blank position uses the existing
bound controls and defaults. After a successful record save, the
inserted physical row appears in the repeated detail section along with
another blank slot. Undo on an unsaved slot does not insert a row.

Setting DataEntry to False uses the existing form transition to reveal
the complete source. If AllowAdditions is False, the DataEntry flag
does not hide existing rows. The regression exercises actual keyboard
entry and the session membership transitions against independent
physical reads, including unchanged historical rows. The new lane
does not widen the existing filter/order DataEntry proof or datasheet
view switching. Query-based or eventful continuous entry remains
outside the supported scope.

Reference: [Access 2003 DataEntry](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224193(v=office.11)).


### Linked read-only continuous subforms

A linked browsing child can repeat the supported read-only detail layout
for the actual records matching its current master. The continuous
renderer consumes the same already constrained snapshot recordset as the
existing embedded form. It does not execute an independent data query.
The child can select and navigate its matching records independently of
the parent. Changing the parent rebuilds the child's matching rows,
including an empty result, and resets the child's current position.

The regression exercises both a native stored table child and an imported
saved JOIN-query child, using real child-row selection, parent navigation,
empty and revisited master records, and independent physical reads. The
child retains the read-only policy: assignment is refused and neither
parent nor child acquires unsaved changes. Linked editing, insertion,
deletion, nested subforms and linked Current events are not enabled by
this lane.

### Editing existing linked continuous child records

A native authored flat continuous child with explicitly enabled existing
row editing uses the established checked parameterized physical-table
link. The repeated renderer moves the real current-row TextBox widgets
into their matching row, without creating an alternate write adapter.
Primary-key and master-link fields retain the existing protection.
Navigation commits the previous row through the ordinary form save path;
Undo discards the draft, and changing the master reloads only the
matching child records, including an empty result.

The regression uses actual keyboard input and child-row selection with
independent physical reads of both master and detail tables, tests
protected link assignment, saves three different child rows, and verifies
Undo and master changes. This lane does not enable linked additions,
deletions, imported query editing, or linked event procedures.

### Linked continuous additions, deletion and record shortcuts

For a native linked continuous form with explicit insertion or deletion
permissions, the existing checked physical link determines the effective
write policy. A persisted master admits the child's new-record slot;
the current master key is applied by the existing linked insertion
path, including when that master has no existing children. Defaults and
AutoNumber remain those of the physical child table. Undo on an
unsaved slot does not create a row.

Record shortcuts on the embedded continuous row list now target that
child instead of the active top-level master window. They invoke the
existing checked record operations for Copy, New Record and Delete;
the global VBA command routing is unchanged. The regression verifies
the full child record clipboard, actual linked inserts across two
masters, empty-master insertion, hidden defaults, Undo, and the normal
Delete confirmation (both No and Yes). Independent physical reads prove
all master records and all unrelated child rows remain unchanged.
Linked current events, imported writable queries and bulk PasteAppend
remain outside this lane.

### Read-only continuous checkboxes

An otherwise supported read-only continuous detail can repeat a bound
standalone CheckBox backed by a proven Boolean or integer source with
observed values 0, -1, 1 or Null. The native row delegate renders each
actual typed value using the Qt checkbox indicator, rather than a
formatted text value or the selected record's widget. TripleState
controls the partial Null indicator on every repeated row, including
after a live property change. Two-state Null remains visually
unchecked while its VBA value remains Null.

The regression compares actual viewport crops for checked, unchecked
and partial states, distinguishes only the correct Null display,
navigates real records and changes TripleState without dirtying the
form or changing physical data. Editable continuous CheckBox controls,
grouped choices and eventful layouts are not enabled by this lane.

### Editable continuous checkboxes

An otherwise proven editable continuous physical-table form can now
display its actual bound CheckBox widget in the current record. The
passive rows retain the typed checkbox delegate. A click on a passive
row must first complete normal record navigation; only the real
checkbox's hit area invokes its checked-control input path. No second
write adapter or independently writable row is created.

Native authoring admits a simple, uniquely bound Boolean or supported
Jet integer CheckBox and static label in this event-free scope.
Actual mouse tests cover editing a current row, selecting and toggling
a different row exactly once, ordinary save, Undo and insertion into
a new record with its correct AutoNumber and hidden defaults.
The other rows retain their values. Calculated controls, grouped
choices, other additional control types and active layout events
remain outside this lane.

### Read-only continuous lookup captions

A read-only continuous detail can repeat an ordinary bound ComboBox
with a verified static physical-table lookup or direct table projection.
The same typed text/integer key proof used for report lookups establishes
the first visible column, the unique bound keys and their captions.
The existing hidden ComboBox's actual loaded row model must agree with
that proof. The repeated model and delegate display the caption, while
the record's original bound key remains unchanged and accessible through
Value and Column on the actual current record.

The regression saves and reopens a native snapshot form with two
different lookup captions and a Null choice, selects and navigates its
actual repeated records and re-queries the real lookup model after a
caption change. The displayed caption changes while the bound row IDs
and physical values remain intact. Duplicate lookup keys and an absent
bound key refuse the continuous presentation instead of silently
displaying an unrelated caption. Editable continuous ComboBox input,
Value List, dynamic or parameterized row sources and eventful layouts
are not enabled by this lane.

### Editable continuous lookup controls

A flat, event-free, writable native continuous physical-table form may
now author a uniquely bound standalone ComboBox backed by a verified
static direct lookup, with a supported integer or text key and explicit
LimitToList. The native design validation checks the physical lookup
shape, key types and caption support before saving. The repeated model
retains its typed captions, and the actual current-row ComboBox moves
into the corresponding row; no second editing or write adapter exists.

A click on a passive row's dropdown arrow first navigates to the real
record through the normal save/validation path and then opens the
actual ComboBox popup. The real selection signals and normal control
and record transactions perform the edit. The regression exercises
selection of a different bound value, Undo, saving it while navigating,
and choosing a value on the new-record slot. Independent physical reads
confirm the existing rows, new AutoNumber and hidden default. Invalid
static configuration and unproved row sources remain outside this
lane. Linked editable lookup controls, arbitrary dynamic sources and
eventful layouts are not claimed.

### Continuous static Value List captions

The same genuine ComboBox and repeated caption model also support a
static Value List backed by a proven text field. The original list
parser establishes exact text keys and captions; the actual control
model must match, including the first visible column and, in the
read-only view, the optional separate heading row. Null remains
distinct from a quoted empty-text key. Duplicate case-folded keys
and incompatible or absent bound keys refuse the repeated view.

The editable scope supports the existing effective Access LimitToList
rule: a hidden bound column automatically limits the control to its
list, even when the explicit property is false. Real popup choices,
Undo and physical text writes were tested with the key hidden and
a different displayed caption, including an empty-text key. The
original Null record and other physical rows remain unchanged.
Arbitrary free text, unproved numeric coercion and dynamic callbacks
are not enabled by this lane.

The repeated mouse regression now includes an actual pointer move
into the popup before the selection click. Qt's own
[6.8.2 ComboBox implementation](https://github.com/qt/qtbase/blob/v6.8.2/src/widgets/widgets/qcombobox.cpp)
intentionally guards the release from opening a popup until its
double-click timer expires or the pointer moves. Five independent
combined runs passed with the real move/press/release sequence and
unchanged selection, save and data assertions. The application does
not disable or bypass this native popup guard.

### Linked editable continuous lookup controls

Both independently verified static physical Table/Query lookups and
text Value Lists can now use their real ComboBox controls inside the
existing checked editable linked continuous child. The underlying
linked physical-table projection, parent membership, master-key field
protection and user-selected insertion/deletion policies are unchanged.
No lookup caption becomes a stored key, and there is no alternate child
or parent write path.

A native authored parent with three records (including an empty master)
and a child containing both lookup types exercises actual popup choices,
Undo, ordinary saving on child navigation, switching masters and a new
child under the empty master. Independent reads verify the exact
selected child keys, protected OwnerID, AutoNumber, hidden defaults and
unchanged parent and unrelated child records. The regression retains the
same real popup mouse sequence as the standalone form tests. No
eventful, parameter-dependent lookup or arbitrary writable linked
query is implied.

### Bound datasheet checkboxes and hidden lookup controls

A simple, uniquely bound visible CheckBox can now use a native
Form Datasheet column. The model exposes the actual typed check state
from the loaded record, not formatted text. A Null value has a
partial indicator only when TripleState is enabled; changing that
property repaints the actual view without editing records. Editable
columns use the supported physical Boolean / Jet integer lane and
the real existing AccessCheckBox control.

A checkbox click on a passive row first completes the ordinary record
navigation and prior-row save. That press captures the exact target
identity and column; only a matching release in the native checkbox
indicator can toggle the actual control. A refused save or release
outside the indicator cannot change another record. Tests exercise
read-only and editable indicators, active and passive clicks, Undo,
a deliberately failing prior-row save, canceled pointer gestures,
new-record AutoNumber/defaults, and independent physical reads.

A hidden, uniquely bound ComboBox can remain in the imported
datasheet design without evaluating its list source or displaying
a guessed caption. The underlying actual control is retained:
an explicit Column lookup still reports a missing list source,
and unhide refuses an unsupported visible combo. This is not a
claim that the original `ufrmOP` datasheet is complete; its visible
unbound CheckBox and missing original `tblReKopf` lookup remain
separate reference/source boundaries.

### Read-only and locked datasheet lookup captions

A visible bound ComboBox in a Snapshot or other supported read-only
form, or a genuinely locked/protected lookup in an otherwise editable
form, can now show the displayed caption rather than the stored key.
The static physical Table/Query or exact text Value List must pass the
same typed, unique-key proof as continuous forms. Each non-null bound
record value must have a matching lookup row; the actual native
ComboBox row model must agree with the proof. A textual caption uses
text alignment even if its hidden key is numeric. Null and a permitted
quoted empty text key remain distinct.

Ordinary record navigation preserves the underlying Value and Column
properties. Successful control Requery refreshes the projected captions.
A supported hidden lookup can be restored; missing, ambiguous or orphaned
sources cannot be used to establish a visible lookup projection. An
explicitly requested unsupported datasheet refuses the request rather
than opening a different view; the existing saved-design fallback remains
unchanged. In an editable physical form, a locked ComboBox retains its
bound key and default on new records while adjacent editable fields use
the established form buffer and save path. A writable visible ComboBox
is not silently locked: see the bounded editable lane below.
Native tests cover both static source kinds, hiding/restoring, Requery,
physical reads, refused source configurations, and a neighboring edited
field with new-record defaults.

### Editable datasheet lookup controls

A proven static physical Table/Query or exact text Value List ComboBox
can be selected and edited directly in the native datasheet for an
otherwise supported writable form. The actual existing bound ComboBox
moves into its selected cell and opens its real native popup. Other
cells repeat the proved captions, not the physical keys or a second
editor. The original widget returns to its authored geometry when the
cell or view changes. Generic text delegate input cannot write a lookup
key independently. Only the existing control selection, validation and
record-buffer path performs actual edits.

A previous-record save must succeed before the current lookup editor
can move to a different physical record or the new-record slot. When a
successful save resets the model, the selected lookup column is restored
only for the verified physical identity or accepted new slot. Selecting
another lookup while the row is already dirty refreshes its typed draft
caption immediately after a valid selection. The complete visible
source order must agree with the additional native authored controls
when several follow the explicit column-order prefix.

Tests exercise actual mouse selection from both static source kinds,
Undo, refusal to navigate from a failing check constraint, edit of a
second lookup in the same dirty row, an exact empty text key distinct
from Null, restoring the original Form View, new-record defaults and
AutoNumber, normal save and independent physical reads. Arbitrary
editable lists, expression/callback sources, and complete keyboard and
Access rendering equivalence remain separate.

### Keyboard use of native datasheet lookup cells

The archived [Access 2003 keyboard help](https://documentation.help/MS-Office-Access-2003/AccessKeyboardShortcuts.htm)
(also corroborated by [Microsoft's keyboard reference](https://support.microsoft.com/en-us/accessibility/access/keyboard-shortcuts-for-access))
describes F4 and Alt+Down for opening the list, F9 for refreshing a lookup,
and Tab/Shift+Tab for field navigation. These shortcuts now route the
selected proved lookup cell to its actual native ComboBox. The popup
handles real keyboard selection and Escape. Tab from the real overlay
validates its own control before moving through the grid's normal
next/previous cell, not a separate form-tab order or SQL writer.

A valid typed unique caption becomes the actual bound key on control
commit and updates the projected draft immediately, including when a
row is already dirty. Invalid text remains in the editable control for
correction or Undo and refuses the Tab move without changing storage.
F9 on the selected grid cell or its real active ComboBox preserves the
same accepted physical record/new slot and field selection after a
successful lookup refresh. Existing form-level Shift+F9 behavior is
unchanged. Tests use actual key events, native list choice and cancellation,
Tab/Backtab, invalid and valid text, and F9 from both focuses while
independent physical rows remain unchanged. Other control key/event
modes, full keyboard equivalence and exact Windows rendering remain open.

### VBA focus on visible native form datasheet fields

[Access 2003 SetFocus](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221598(v=office.11)),
[GoToControl](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212412(v=office.11)),
[ActiveControl](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223188(v=office.11))
and [Screen.ActiveDatasheet](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223196(v=office.11))
document focus on the actual field/control and the active datasheet.
The supported native form datasheet now resolves its original bound
control name separately from its displayed attached-label caption.
SetFocus and GoToControl select the actual visible cell on the same
record, validate pending edits, and direct focus to the grid or its
actual selected ComboBox. Releasing the old overlay's focus before
moving it prevents Qt from choosing an adjacent cell. A hidden column
cannot receive datasheet focus, independently of the original Form View
widget's visibility. Locked visible fields need not be editable to be
selected. No separate per-cell writer or invented focus event is used.

Form.ActiveControl and Screen.ActiveControl return the actual original
control object on the focused native form cell; Screen.ActiveDatasheet
returns the actual focused form datasheet. The separate VBA caller
retains its own Me. The exact Access 11 `ufrmJournal` fixture is tested
with all 59,960 loaded rows, real Bezeichnung and Summe control names,
current last-record ID checked independently, and hidden ID focus
refused without changing the current record or dirty state. Native
synthetic tests verify a distinct attached caption, active ComboBox,
view switching, hidden column refusal, and physical rows unchanged.
Arbitrary focus/event reentrancy and the exact Windows error oracle for
all exceptional cases remain outside this scope.


### VBA selection properties on the actual native form datasheet

SelTop and SelLeft report the current visible cell (Access 2003 one-based
coordinates); without a record selection, SelHeight/SelWidth are zero.
The existing actual whole-record selection reports one row and all visible
fields; assigning zero to either dimension clears that selection through the
existing form path. These operations do not implement arbitrary rectangular
selection setters or multiple-record selection on a form datasheet.
The older normal Form View record-selector behavior is unchanged.
See [native table/query selection properties](TABLE_DOCUMENT_RUNTIME.md#active-native-tablequery-selection-properties)
for the Access 2003 property references and remaining limitations.


### Lossless long Memo cell editing and VBA text selection

The native form datasheet previously inherited the default Qt string
editor's 32,767 UTF-16-unit limit. A real editor truncated a synthetic
40,014-unit bound Memo value at opening even though the model held the
whole value. The actual delegate now sets the same input capacity as
the bound normal Form View TextBox before editor data is assigned.
Native physical field validation still determines whether a value may
be stored; this is not unlimited Access Memo storage parity.

A live transient text editor is tagged with its persistent model cell.
The bound original control's Text, SelStart, SelLength and SelText read
the actual focused editor only when its record and field identity match.
SelStart and SelLength also change the actual editor's selection, without
changing the form record. The archived Access 2003
[SelStart](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196578(v=office.11)),
[SelLength](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196577(v=office.11))
and [SelText](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196579(v=office.11))
contract uses Integer positions/lengths and Null selected text when empty.
Overflow of a selected position/length beyond Integer is refused; the
full Memo value remains intact. Text/SelText writes into the transient
datasheet editor (not ordinary Form View or the actual ComboBox) remain
unsupported until immediate bound edit/event behavior is established.
Normal form and ComboBox text paths stay intact.

The real synthetic native form cell test covers a 40,017-unit value
including CRLF, LF and Unicode, cancellation, append in the actual
editor, ordinary control and record commit, close/reopen without edits,
and physical verification of the full text and unchanged neighboring
record. The separately tested actual native table and editable reordered
query already preserve long Memo through their existing delegate,
including cancellation, commit, save and reopen. Those paths had no
reproduced truncation defect and receive regression coverage only.


### Zoom box on the selected native form datasheet Text/Memo field

The archived [Access 2003 Help](https://documentation.help/MS-Office-Access-2003/documentation.pdf#page=2222)
describes the field Zoom box keyboard action (Shift+F2).
The selected, actually focused saved record's plain text cell can open
the same native Zoom box through Shift+F2 or the existing DoCmd.RunCommand
acCmdZoomBox. Read-only text in a snapshot uses the read-only dialog.
Cancel and untouched acceptance preserve the exact source text, including
the original line endings, without writing or marking the form dirty.
An accepted edit follows the existing form-datasheet cell conversion,
validation and record draft path. The row is not stored by a second write path.

Persistent native current-cell identity, bound record/field and original
raw value are rechecked after the dialog. A change to the record or field
while the dialog is open cannot apply the text to a different cell.
Native tests open a long Unicode Memo, cancel an edited dialog, accept an
unchanged dialog, append to a second record, save, and exercise an actual
read-only snapshot and an intervening record change. Modified mixed
line-ending normalization, new-record Zoom, formatted non-text fields
and full Windows event equivalence remain outside this scope. Ordinary
Form View and native table/query Zoom are unchanged.

The same Shift+F2/RunCommand route also operates on a real transient
TextBox editor for an existing native form datasheet record. Opening
the dialog must not cause the generic editor focus-out handler to
commit the old draft. The delegate suppresses its own focus-out commit
only for the lifetime of that specific Zoom dialog; afterwards the usual
editor path remains. Cancel retains the earlier in-editor draft. Accepted
content is placed back into the same actual persistent cell editor, not
written to the form buffer or database. Text reads the new draft while
Value remains the previous bound value until normal cell commit.
Escape can still cancel the editor, and Enter followed by normal record
save stores the validated change. A changed record/editor while the
modal is open rejects the result before touching another field.

Actual long Memo editor tests exercise keyboard and VBA Zoom, cancel
and accept with an existing uncommitted draft, independent SQL checks
inside and after the modal, ordinary editor Escape and Enter, subsequent
record save, and rejection of an intervening record change. No separate
record writer or additional confirmation dialog is introduced.


### F2 navigation and editing in actual native form datasheet cells

The mirrored [Access 2003 keyboard reference](https://documentation.help/MS-Office-Access-2003/AccessKeyboardShortcuts.htm)
describes F2 as toggling navigation and edit mode. The former native
form sheet opened the generic Qt editor with all text selected; a second
F2 did not leave the editor. For editable native delegate text/typed
fields, F2 now opens the real cell editor with an insertion point and
closes it on a second F2 through the normal cell validation path. The
current record and field remain selected when editing succeeds.
The cell change is a bound form draft, not an immediate physical
record save. Protected fields do not open editable controls.

Rejected typed input must retain the actual visible cell editor, rather
than shifting focus to the hidden Form View control. A repeated F2 on
the same invalid pending raw value still calls normal validation; text
equality is not treated as successful acceptance. Once the value is
corrected, F2 returns to the same grid cell, and ordinary record save
persists the accepted fields. Tests cover a text append with the actual
caret, repeated invalid numeric input, corrected numeric input, an
AutoNumber field and independent physical records before and after the
actual save. Exact Windows caret positions, broader field-cancel cases and
reentrant event behavior remain open.


### Escape cancels the current field before the record

The archived Access 2003 keyboard reference distinguishes Escape in an
edited field from a later Escape on the current record. After a refused
native typed-cell commit, Qt previously closed the transient editor but
left its rejected value in the bound form's pending text buffer.
The native form delegate now routes Escape for that exact pending field
through the existing form control-undo operation, then closes the actual
editor only on successful undo. An untouched/uncommitted Qt editor that
has no pending bound field retains its ordinary cancellation path.
The earlier accepted changes in the same or another field remain in the
record draft. Escape from the active sheet in navigation mode then uses
the existing record undo path. The whole-record selector's separate
selection-cancellation shortcut is unchanged.

Native tests check repeated invalid numeric input, first Escape
restoring only that field while another accepted field remains dirty,
second Escape restoring the record, and a field whose previously
accepted unsaved value differs from its stored value. Ordinary transient
editor Escape and refused-draft Escape both preserve that accepted value
until normal record save. Independent SQL checks confirm that no other
record changes and no intermediate invalid value reaches storage.


### Shift+Enter saves the current native form datasheet record

The archived Access 2003 keyboard reference lists Shift+Enter for saving
the current record. The prior native form datasheet keyboard path could
commit the active cell to the bound draft but leave the record unsaved.
The actual editor now distinguishes a validated cell commit from a
refused or stale editor. Shift+Enter invokes the existing form record
save only after acceptance, and the navigation-mode shortcut also uses
that same record-save path. A rejected typed cell never causes another
pending field to be written. The ordinary physical constraints and
record-save validation remain authoritative.

For a proven existing physical record, the saved native record identity
and selected field are recovered after the model refresh, without
navigating to another record. Tests exercise actual editor and grid
navigation keyboard shortcuts, pending changes in two fields, repeated
rejected numeric input, a rejected physical constraint followed by
correction, and actual new-record insertion with AutoNumber generation.
Independent SQL checks prove the intended record is written and other
records remain unchanged. The new-record insertion uses its existing
native record machinery, not a second SQL writer. Full Access 2003
new-record focus and reentrant event equivalence remain open.


### Ctrl+apostrophe repeats the previous record's field

The archived Access 2003 keyboard reference lists Ctrl+apostrophe for
copying the same field of the preceding record. Native form datasheet
navigation now follows the existing form control draft path for the
selected editable bound text field and its actual preceding record.
The field is validated through the normal control commit; the record
is not saved by this shortcut. Existing record order and new-record
identity remain authoritative. There is no predecessor on the first
record, and non-editable cells are not copied.

Native tests exercise a text value exceeding 40,000 UTF-16 units with
CRLF and Unicode, integer input, distinct Null and zero-length string
values, the first record, and an actual new row. Independent SQL checks
verify that the previous record is unchanged, the destination is not
written before a normal save, and AutoNumber insertion happens only
through that save. Other control types remain outside this specific keyboard path. Active
form text editors are addressed by the shared bound field action below.


### Date and time insertion keyboard shortcuts

Ctrl+semicolon and Ctrl+Shift+semicolon/colon reuse the same clock
text helper as native tables and normal forms. In a native editable
form datasheet, navigation mode opens the exact selected cell editor
and replaces its existing text. Inside the actual editor, the shortcut
replaces the selected text or inserts at the caret. Normal typed
validation and record save remain separate; the insertion alone does
not alter the bound draft or the physical record.

Tests exercise an AutoNumber cell that cannot be edited, date insertion
and Escape cancellation, time replacement of a selected text suffix,
and the typed Date/Time field's date-only and time-only values through
ordinary Shift+Enter. Independent SQL checks prove the intended record
is updated only after save, and its preceding record is unchanged.
Native shortcut text uses the same ISO date and clock text as the
existing paths; exact localized Access 2003 text and event behavior
are not established by this native test.


### Ctrl+Enter in the native datasheet text editor

The [Access 2003 EnterKeyBehavior reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195864(v=office.11))
describes Ctrl+Enter for inserting a new line in a text box. The actual
editable native form datasheet plain text editor now inserts a CRLF at
the caret or in place of selected text. This follows the documented
Windows [VBA newline convention](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/miscellaneous-constants)
without normalizing existing source line endings. Exact Access 11.0
keyboard byte encoding and trailing-newline treatment are not separately
reference-tested. Numeric editors do not receive a newline. This bounded
path does not change navigation mode or EnterKeyBehavior itself.

Native tests exercise an actual preceding Shift+F9 requery after direct
SQL update/insertion (the prior requery behavior already passed), then
Ctrl+Enter append and Escape, selected-substring replacement with CRLF,
and normal Shift+Enter save. Independent SQL checks verify no source
write occurs before save, all neighboring records remain intact, and
Ctrl+Enter on a numeric editor neither edits nor advances that cell.


The same keyboard newline is available in proven bound, unformatted and
unmasked text controls in normal Form View, and the actual editable
plain-text table and writable projected-query cell editor. These paths
reuse their own ordinary draft/undo/save machinery; the native table
path excludes lookup and short-date-mask editors. Tests preserve an
existing long Memo (over 40,000 UTF-16 units with mixed line endings and
Unicode), append CRLF, cancel without storing it, save it using normal
record commands, and reopen table/query projections with unrelated
physical fields and neighboring records unchanged. Existing source
text is never globally converted. Other Enter-key behavior, control
masks and full Access 11.0 event timing remain open.


### Imported EnterKeyBehavior and live TextBox property

Access 2003 defines this read/write Boolean for form text boxes. The
source importer now retains the inherited control style and explicit
instance setting independently; the live form TextBox exposes
EnterKeyBehavior to VBA. When true, ordinary Enter in a proven plain
editable bound text control uses the established CRLF insertion path
in normal Form View and in the active native datasheet cell editor.
Changing it at runtime takes effect on the actual field; false keeps
the prior native Enter navigation path. Ctrl+Enter remains independent.

Tests cover inherited true and explicit false, live property changes,
normal form and active datasheet editing, Escape and ordinary save with
independent physical row checks. Exact original Access 11.0 handoff
metadata tests hash-check every form source and verify two enabled
TextBoxes in Kassa's `ufrm_tblSF_GF`, and four in the Keks nutrient and
recipe forms. The missing nutrient source is not reconstructed. These
are original property declarations, not a claim that the original
forms' complete event or save behavior is proven. The custom control
designer exposes and persists EnterKeyBehavior for a proven bound,
unmasked and unformatted plain-text TextBox. Source types are explicitly
requested at save generation, rather than inferred from a current value.
Tests use the real controls editor, accept/cancel, saved layout and
reopened form, ordinary Enter, and explicit false; an invalid label or
numeric-source configuration is rejected. The standard generated bound
field property dialog also exposes the Enter setting for text fields;
its definition retains the checked Boolean, validates source type and
lookup/mask/format compatibility, and generates the same TextBox property.
An actual designer test cancels a change, rejects a conflicting password
mask, saves the corrected property, reopens the form and verifies ordinary
Enter with Escape and unchanged physical rows. Masked/unbound cases and
global Move after Enter options remain separate work.

The pinned Keks handoff now also exercises the actual Bridge importer
and original recipe form through its genuine `Form_Open`. All three
recipe TextBox property getters are true, but the original physical
`3_tbl_Rezepte` supplied in the handoff does not contain `Anleitung`,
`Anmerkungen` or `Anleitung1`. No replacement fields are created and no
edit is attempted. The two missing linked subform sources remain
separately refused. This is a source inventory limitation, not proof
that the recipe workflow or its memo editing is complete.


### Ctrl+Alt+Space inserts an explicit control default

The archived [Access 2003 keyboard reference](https://documentation.help/MS-Office-Access-2003/AccessKeyboardShortcuts.htm)
lists Ctrl+Alt+Space for inserting the field default. The native direct
bound text-control path now evaluates the current explicit DefaultValue
through the existing proven pure expression parser and typed field
conversion. Both normal Form View and a selected editable native form
datasheet cell in navigation mode then reuse the existing field-buffer,
validation and record-save operations. No default is fabricated when
the control has no explicit supported expression; a reference outside
this pure evaluation scope is refused without replacing the field.

Native tests exercise a quoted string, an arithmetic integer expression,
VBA changes to the current DefaultValue, distinct Null and zero-length
text, field Escape and ordinary save, and the actual datasheet selected
cell. Independent physical record checks confirm no intermediate write
and unchanged neighboring record. A directly bound native physical form
field with no explicit control default now uses an independently checked
explicit table-field default. The native table and editable projected
query navigation paths use the same physical field-default proof and
ordinary pending edit/row save. An absent Field.DefaultValue is not
replaced by the storage backend's implicit Boolean value or a generated
counter. Source metadata and TEMP shadow checks remain authoritative.

Tests exercise actual table and query alias cells with text, integer,
zero-length text, Null, exact Currency ticks and DateTime. Physical SQL
checks prove the intended values reach the correct record only after
normal SaveRecord, and generated ID and no-default cells are unchanged.
The direct form fallback is separately tested with Escape and Save.
The exact original Kassa/Keks field-default inventories check explicit
and absent declarations across representative DAO types without
inventing values. In an actual active plain-text table or projected-query
cell editor, the same shortcut replaces the editor with the accepted
native pending default, retaining Null versus empty text in the model.
A field without a proven default leaves a live unsaved editor unchanged.
Tests exercise all six typed values in both actual editable surfaces,
failed default insertion and Escape, and independent physical reads
before the ordinary record save. Lookup and masked date editors are
outside this lane. An active native form datasheet text editor now
also uses the same validated bound field action for Ctrl+Alt+Space and
Ctrl+apostrophe. It refreshes the actual tagged editor only after the
same current cell accepts the field value. Earlier accepted fields and
the existing record-save boundary are retained; unsupported expressions
or typed defaults do not replace a live uncommitted editor in the tested
contexts. Native tests verify previous-record copy, accepted neighboring
field draft, live explicit default, distinct Null and empty string,
refused reference and numeric conversion, and independent physical reads
before ordinary Shift+Enter. Fallback through aliased/linked forms,
external/control default references, other control kinds and exact
Access 11.0 event timing remain separate work.


## Find from the actual form datasheet cell

Ctrl+F from a selected visible bound cell in the existing searchable
physical form datasheet now initializes the Find dialog to that field.
A successful search selects its actual visible matching cell, preserving
the modeless dialog's focus and normal record validation. An unsuccessful
search leaves the current record and cell unchanged. The native test uses
two editable visible fields and independent physical reads.

The same native Find path now handles complete verified read-only query
form datasheets using their existing DAO snapshot bookmarks rather than
assuming writable physical row identities. Field search uses the query
executor’s independently established per-position type when an ordinary
projected field has no transport-map entry; ambiguous names are refused.
The original Kassa journal
test searches for an actual exact label whose first occurrence lies after
the previous 10,000-row cap and compares the selected form record against
independent SQL. A missing match leaves the selection and physical records
unchanged. This does not enable edits or inserts to read-only queries.
Exact Windows Access 2003 search-dialog behavior remains separate work.


Formatted Find in the actual native form datasheet uses the visible
bound TextBox column’s rendered model display, not its hidden Form View
widget. The original journal's displayed Currency amount selects the
matching original row, with its independent database ID checked.
A separate editable native form searches a locked integer displayed with
leading zeroes and checks no-match and untouched physical rows. The
existing search bounds remain in force. Lookup, CheckBox, Null display
literals and live transient editor behavior are not inferred by this lane.


Ctrl+F from an actual transient form datasheet TextBox editor preserves
the selected text and the selected bound field through the ordinary
field-edit acceptance step. It does not force a physical record save.
Native tests check the unchanged selected substring, a modified pending
field, independent physical reads and the ordinary Escape record undo.
A refused numeric edit keeps its actual editor and unsaved input, with
no Find dialog or physical write; Escape restores the original value.


## Single literal text replacement

Ctrl+H and RunCommand acCmdReplace (29) open the native Find and
Replace dialog in a proved writable form datasheet. This initial lane
offers visible writable plain bound TextBox fields. Find selects an
actual matching record; Replace updates the current matching field via
the native typed field edit and ordinary record save. No direct SQL
replacement bypasses form validation. The synthetic test uses both actual
shortcut and VBA command, checks a changed physical row, and verifies
that a non-match and neighboring fields remain unchanged. A rejected
physical CHECK retains the ordinary correction draft without a write;
Escape restores the stored value. A read-only native form refuses Replace.
Whole-form scope, lookup fields, formatted/wildcard replacement and
exact Windows Access 11 event timing are not claimed.
[Access 2003 RunCommand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11)).


The same bounded single literal replacement also opens in ordinary flat
writable Form View for a visible, enabled, unformatted bound TextBox.
The replacement passes through the native buffered field edit, field
validation and ordinary SaveRecord. Its separate synthetic test verifies
actual Ctrl+H, matched record selection, preserved other fields,
non-match, physical constraint refusal and ordinary Escape correction.
The test also executes actual bound Dirty, Change, BeforeUpdate and
AfterUpdate VBA handlers in the native edit pipeline, without claiming
a Windows Access 11 timing oracle.


Replace All is now available for the selected visible plain TextBox field
in a direct physical-table form datasheet. It checks the complete loaded
record membership, computes literal matches, and uses the ordinary model
edit and SaveRecord for each exact physical record (not a blind SQL update).
The supported bound is 10,000 loaded records, at most 1,000 changed fields
and 32 Mi UTF-16 code units in the replacement plan. Each occurrence
within the field is replaced. A later validation refusal reports the
already saved fields and retains the actual failed correction draft;
it does not replay or silently roll back earlier saved records.
Successful completion restores the previously selected physical record.
Tests verify multi-occurrence replacement, unchanged other fields, no
match, and a later physical CHECK failure with prior saved effects and
ordinary Escape correction. Whole-form scope, projected query forms, and exact Access 11 failure
sequencing remain separate work.


The same bounded Replace All plan is available in direct, unfiltered,
event-free flat Form View. Each exact matching bound field uses the
existing native single-field replacement edit/save pipeline, with all
literal occurrences substituted. The separate native tests check full
success, the original selected record, other fields, no-match, and a
later CHECK refusal with previously saved effects and ordinary Escape
correction. Forms with event bindings retain the single replacement
command; bulk event sequencing is not inferred.


The direct native form datasheet Replace dialog also supports the visible
editable text field scope. Find and Find Next traverse the actual visible
eligible fields, including another matching field in the current record;
hidden/unbound fields are excluded. Replace acts on the exact current
matching cell, and Replace All uses the bounded physical record/field plan
for the selected visible field set (primary-key fields excluded from
bulk). The actual test checks same-record field progression, repeat Find
after closing the dialog, single replacement, then bulk across the two
visible fields, with a matching hidden physical field left untouched.
Exact Access 11 search ordering beyond the tested native lane remains
separate work.


Ordinary Form View also supports the visible writable plain-text field
scope. Find highlights the actual matching bound TextBox selection
without stealing the modeless dialog's focus. Single Replace uses the
proved current matching record and field; the event-free normal bulk
lane uses the same bounded physical plan for the visible eligible
fields, excluding keys. Duplicate underlying field names are not
replaced twice. A native test verifies same-row progression, repeat Find
after closing the dialog, actual single and bulk writes, and untouched
hidden matching physical data.


## Find actual Null and zero-length text

The Access 2003 Find What tokens Null and Is Null denote a stored Null,
and two adjacent quotation marks denote stored zero-length text, when
the user selects unformatted whole-field literal matching. Other match
modes retain ordinary literal text search. Table, read-only query result,
normal form and native form datasheet Find dialogs now distinguish these
values, including a proven numeric field containing Null. Tests use
different physical Null, zero-length text, literal Null and quotation-mark
rows and verify unchanged data. The ordinary VBA string FindRecord path
is not silently reinterpreted as a UI token. Blank-value replacement remains separate work.
[Access 2003 Help: Find or replace a value in a field](https://documentation.help/MS-Office-Access-2003/acdecFindingDataS.htm).


The same Access 2003 help documents finding a Null field by its explicit
formatted display literal. Native normal Form View, form datasheet and
table Find now search a proved nonempty formatted Null display, never
a default blank or error placeholder. Native tests verify the actual
four-section Currency mask's N/A display, the matching stored Null,
no-match, then the ordinary raw Null token and unchanged physical data.
The query result model does not invent a custom field format.

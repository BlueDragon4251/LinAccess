# Native ComboBox ListIndex and ItemData

ComboBox.ListIndex reads the selected zero-based row of the actual native model;
an empty or unmatched selection returns -1. ComboBox.ItemData(index) reads the
specified row's bound-column QVariant, independently of the displayed column or
current selection. BoundColumn=0 returns the row ordinal; numeric/text/NULL and
zero-length text values retain the existing native Variant conversion scope.
The first read lazily loads the real row source. Both properties are read-only
(383 for native assignment); unknown control adapters use 438. ListIndex accepts
no arguments; ItemData requires one index (450 otherwise). The index scalar is
resolved once, rounded with the existing integer conversion, checked as signed
Long (6 overflow), with Null 94 and incompatible text 13. Invalid native row
indices use 5; exact Windows invalid-index error identity is not established.

ListIndex is limited to native Form view; report view rejects with 3251. Its
value during an uncommitted editable text draft also rejects with 3251, because
exact Windows selection timing has not been established. ItemData can still
inspect stored row data during that draft without committing it. The differently documented ListBox property and multi-selection API now have
their own bounded adapter in MULTISELECT_LISTBOX_RUNTIME.md.
ListIndex now returns Long; exact ItemData Variant subtype identity remains open.

The regression exposed an older null-selection bug: string matching could pick
a NULL-key list row when assigning Null. Typed load/assignment/mirroring/requery
now pass null state into the widget value setter, clearing combo selection and
text for Null. A non-null empty string can still select its own empty bound row;
NULL rows are not matched merely because their string conversion is empty.
This is a bounded native normalization, not a claim about all Windows duplicate
or NULL-key selection/event timing.

Actual GUI/VBA/SQL tests cover lazy loading, selected/absent indices, numeric,
text and NULL ItemData, BoundColumn changes including zero, scalar evaluation,
rounding/error/read-only paths, report limits, pending drafts, row removal and
requery. Null and empty text yield distinct selected indices despite identical
empty displays. SQL records remain unchanged. Targeted main-window/layout/
original-heavy trio: 3/3 (40.11 s). No new original business execution is claimed.

Public references:
- https://learn.microsoft.com/en-us/office/vba/api/access.combobox.listindex
- https://learn.microsoft.com/en-us/office/vba/api/access.combobox.itemdata

ColumnHeads is now implemented within COLUMN_HEADS_RUNTIME.md. Its documented
ListCount includes a visual header row independently of selectable model data;
exact Windows behavior at that extra index boundary remains unverified.

## Bounded Value List AddItem and RemoveItem

Native ComboBox/ListBox methods now mutate the actual Value List row source and
rebuild the Qt model. AddItem(Item, Index) accepts one semicolon-separated row,
appends by default or inserts at an explicit zero-based index. Existing quoted
semicolons/quotes, Null cells and empty text cells are serialized distinctly.
RemoveItem(Index) supports numeric row indices. Both support native named arguments.
Changing choices preserves the existing bound value and does not mark a record
dirty. Source text is restored if rebuilding fails.

This scope requires Form view, Value List/Wertliste and a value-bound column.
With ColumnHeads enabled, the first row supplies the headers. The first AddItem
on an empty source initializes them. Subsequent indices count data rows from
zero and leave the header intact. Active combo popups, selected ListBox rows, removal of
the selected combo row and mutation during that control's update are refused3251.
Unique exact nonempty text keys in single-column Value Lists are now supported; case/duplicate ambiguity and multi-column matching remain open. Empty AddItem strings, single Null-only one-column
serialization, ordinal-bound cases, full event/reentrancy/error precedence
and exact Access2003 behavior remain open. Wrong indices5, Null94, arity450 and
existing row limit3035 use native errors. F162 is not closed.

Existing layout target exercises real combo append/insertion/removal, quoted
multicolumn cells, preserved bound value/clean record, and real ListBox VBA calls
with reversed named arguments. Final target1/1 passes (10.66 s); updated Debian/
build-ID/SQLite3.54.1 and four original hashes pass. Headless runtime unchanged
from FileCopy1/1 (1.69 s), last broader full suite48/48 (87.98 s). No added test
target or catalog ID; fixed456/384/72 unchanged.

## ListWidth, list subtypes and the loaded data snapshot

Imported ComboBox ListWidth respects SaveAsText control templates, overrides
and zero/Auto. The real Qt popup uses the requested twips width (15 twips per
native layout pixel), never smaller than the control unless constrained by
the screen. VBA reads a string ("Auto" or canonical twips), and can assign
numeric twips or explicit cm/in strings. Changes don't reload the list,
commit a pending text edit or change the stored value. An already open popup
and runtime report assignment are explicitly unsupported; precise localized
Access string formatting remains unverified. Actual popup windows are tested
for wider, clamped and Auto widths.
See the [Access 2003 ListWidth reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196345(v=office.11)).

## LimitToList and authored list settings

ComboBox LimitToList inherits imported template properties. As documented for
Access 2003, the effective setting also becomes true when BoundColumn is zero
or is not the first visible column. A nonmatching typed entry in this mode is
retained for correction or Undo and rejected before the control's BeforeUpdate
and AfterUpdate handlers. Exact loaded display-label matches use the real
bound value, including cases with a hidden bound key; unambiguous case-insensitive
matching is bounded to the native model rather than an Access locale oracle.
Null is accepted; a selected actual empty-text item remains distinct from Null.
Editable combo boxes no longer let Qt insert arbitrary typed text into the
choice model. With LimitToList false, free text can still update the bound field
without modifying the row source.

Imported NotInList VBA event procedures now have the bounded native behavior
described below. Macro/expression NotInList bindings remain explicitly
unsupported. AutoExpand/prefix, duplicate/locale, programmatic-Value and exact
event/error parity remain open. Real native controls and actual SQL tests verify invalid
typed data does not commit or fire control update handlers, valid selected data
and Null do, and a free-text field can retain an unlisted value without adding
a list item.

The native additional-control designer now exposes a dedicated list-settings
dialog. ComboBox ListRows, ListWidth and LimitToList; both controls'
ColumnHeads; and ListBox MultiSelect persist as typed metadata and generate
the matching classic layout. Bound ComboBox and ListBox controls can be
authored with their existing ControlSource and RowSource settings. Actual
designer interaction checks accepted/reopened and cancelled settings, persists
the selected key and text through real popup/list clicks, then reopens the
stored form and verifies its physical values. The existing extra-control
editor and non-list settings remain in the same design workflow.

References: [Access 2003 LimitToList](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196277(v=office.11)),
[Change event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211341(v=office.11)),
[NotInList](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211431(v=office.11)).


## NotInList VBA event

For an unmatched user-entered nonempty value in a limited ComboBox,
`[Event Procedure]` runs with actual String NewData and ByRef Integer Response.
The default display response retains the rejected draft; Continue suppresses
the default warning and honors an actual control Undo. Added requeries the
real row source and accepts only a confirmed unique matching entry. A handler
can therefore add the actual source record, and the bound field receives the
real selected key instead of the editor text. No record update events run
for rejected data. Repeated focus/save validation of the same unchanged
rejected draft does not replay a possibly already side-effecting VBA handler;
a new real text edit resets the attempt. Handler errors and an Added response
without a real matching source row fail closed. Already completed source
writes are not falsely presented as rolled back; explicit Requery and selection
can recover a verified new row.

Actual native tests cover added, continue, missing addition, Undo and
partial-error branches with real SQL rows/events. Native designer-authored
ComboBox procedures emit OnNotInList, and a real authored form adds a lookup
row, persists its bound key and reopens it. Authored extended ListBox selection
also exercises the saved list policy without editing a record.
Exact Access 11.0 duplicate/locale, AutoExpand, error-message and repeat-event
timing, callback-modified NewData, and macro/expression NotInList remain open.
See [Access 2003 NotInList](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211431(v=office.11)).

## Custom RowSourceType callback

An opened ordinary form may use an explicitly named public five-argument VBA
Function in a standard module as its RowSourceType. With empty RowSource and
ColumnHeads off, LinAccess eagerly materializes a bounded callback session
(Initialize, Open, GetRowCount, GetColumnCount, GetColumnWidth, GetValue,
GetFormat, End). It requires a known row count (at most 1,000), matching
configured columns (at most 32), at most 4,000 cells and a ten-second
materialization budget checked between calls. Supported uniform column
types are Text, Boolean, integral Long-range, finite Real, exact Currency
and Null; widths must be stable across the two probes and formatting must
use the default. It checks the form's current record and source identity
before and after each materialization callback. Recursive same-control
Requery and closing a busy form are refused. End is attempted once on a
failed initialized session, or once at replacement Requery or normal
accepted close for a successful session; a cancelled unload leaves it
active. End remains callable after ordinary record navigation.

Actual tests exercise VBA callbacks, width overrides, exact high Currency
ticks, bound selection, failed recursive Requery, cancelled unload and
persisted native designer-authored callback settings with a real End audit.
Linked subforms, callback-driven headings, nondefault per-cell formatting,
mixed column types, exact Windows lazy callback scheduling and forced
teardown behavior are not implemented or claimed.
See [Access 2003 callback function](https://learn.microsoft.com/en-us/previous-versions/office/aa196557(v=office.11)).

Replacement Requery keeps the actual bound key rather than confusing it
with the selected display caption. If a replacement fails after ending the
old callback session, the old choices cease to be selectable: the model is
cleared without marking the record dirty, and the bound value or editable
draft remains available for recovery. Actual ComboBox/ListBox failure and
recovery tests assert exact End counts. A callback that navigates to another
physical record while supplying a value is rejected; its navigation is not
pretended to have rolled back, and the new record is not silently assigned
the rejected callback value.

### Value List mutation with unmodified selection

Access 2003 documents that AddItem uses the leftmost ColumnCount cells
of its semicolon-delimited input, pads missing cells, and ignores extra
strings. The native method now adds exactly one row even if valid extra
cells follow. Empty input and unrepresentable single-Null-only sources
remain outside the bounded behavior.

In a known single-row insertion or removal, the loaded native ComboBox
and single-/multi-select ListBox can retain selected rows (including
duplicate bound values), shifted by their original ordinal rather than
reselecting the first equal value. Before exchanging the model, every
selected/focused surviving row is compared against the exact candidate
row, preserving Null and text distinctions. Current selection survives
the mutation without a synthetic record edit; simple-mode ordinary
Requery without a known mutation remains guarded. Removal of the
selected/focused row, active combo popup, ordinal-bound source and
reentrant validation remain explicit limitations. This is native
identity preservation, not an Access 11 selection-event oracle.

[Access 2003 AddItem reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220779(v=office.11)).

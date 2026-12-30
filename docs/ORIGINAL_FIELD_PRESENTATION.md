# Original Jet 4 table field presentation properties

The read-only native metadata helper preserves nine physically present table
field presentation properties in their checked scalar representations:
DisplayControl, DecimalPlaces, RowSourceType, RowSource, BoundColumn,
ColumnCount, ColumnHeads, ColumnWidths and LimitToList.

These are a bounded named catalog, not an inferred complete DAO Properties
collection. An absent catalog (an older import) stays unproven, while a
physically missing property in a proven catalog returns error 3270.
Named TableDef.Field.Properties and direct Recordset.Field.Properties provide
Name and Value (and the default scalar Value); modification/deletion and
unproven original Property.Type/Inherited metadata are refused. No
RowSource SQL, callback or expression is executed by the metadata reader.
Access 2003 defines the role of these properties in table design and
datasheets: [DisplayControl](https://learn.microsoft.com/en-us/previous-versions/office/aa195849(v=office.11)),
[RowSource](https://learn.microsoft.com/en-us/previous-versions/office/aa196559(v=office.11)),
[BoundColumn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223987(v=office.11)).
The actual lookup editor, selected-key/caption rendering and inherited form
control behavior need separate implementation and tests.

The exact matching Access 11 inventories and raw MDB properties prove 25
Keks and 447 Kassa values, including all 16 recorded lookup definitions.
The associated actual imported TableDef property values are tested against
the original exported inventory. A real direct Keks Recordset property is
also compared, with read-only/missing/stale reference cases. A tampered
RowSource claim contradicting the original source is refused before
creating the destination table. No original row is modified.

This work also removes repeated native metadata reads in the *internal*
full import: the catalog is constructed by the importer itself from its
own private hash-verified temporary MDB, with source hash and table/column
identity checked before creating each table, and the complete snapshot
rechecked before the transaction commits. Direct imports that accept a
caller-provided schema still independently read and verify the source
properties, and verify the hash again before releasing the savepoint.
Neither the public schema input nor a forged metadata object can select the
internal proof lane. No test is skipped and test deadlines are unchanged.

## Bounded original datasheet lookup

For a proven ComboBox with two direct Table/Query columns, BoundColumn 1,
hidden first column, visible second column, LimitToList Yes and no column
headings, native table display now resolves the caption and retains the
physical key in the edit/clipboard/data paths. A direct, checked physical
SELECT projection with optional direct ORDER BY is constructed from canonical
table and field names, without executing arbitrary original SQL. Missing
tables, unsupported expressions, ambiguous/shadowed sources and duplicate
typed keys are not silently substituted. Other lookup configurations remain
outside this editor's scope.

The actual Qt table editor uses a noneditable combo whose item data is the
stored typed key rather than the visible caption. A stale selection must
pass a fresh same-source caption/key check before writing to the pending
row buffer. The original Keks recipe lookup is exercised in a disposable
imported native copy: independent physical caption check, combo selection,
stale-choice refusal, pending versus stored key, then physical save.
The missing original ingredient source remains unsupported. This is a
bounded datasheet implementation, not general Lookup Wizard, multi-column
display, unrestricted text input or original Access UI equivalence.

The same editor also supports a three-column direct table projection with
a hidden bound key and two visible cells. The first visible cell is the
datasheet caption; the popup is an actual two-column table view. A finite
floating-point supplementary value is rendered as readable numeric text,
while its exact physical double bits are retained in the selection witness.
Both visible values must still match when accepting an old popup choice.
Multiline source text is preserved rather than dropping the whole lookup.

The exact original Kassa article lookup on tblSchaltflaecheArtikel selects
from tblArtikel, with caption and VKP as its two visible columns. The
disposable native import test checks all 5,786 ordered source rows against
independent physical SQL, including actual multiline article descriptions
and numerical values. It verifies the real two-column Qt editor, rejects
a stale changed supplementary price even though the primary caption is
unchanged, then accepts the restored selection into the pending buffer and
reverts it without changing the original stored relationship. The previous
Keks physical-save test remains intact. Full Access formatting, arbitrary
lookup SQL and other configurations are not claimed.

## Single-column text Value List

A proven one-column text Value List with BoundColumn 1 and no headings can
now be used in a real table editor, including the original Kassa
tblAdressen.Anrede field (LimitToList No). The original four list entries
are retained as distinct typed text keys. The editor uses NoInsert;
selecting a known item stores its key, whereas keyboard-entered free text
is sent directly to the bound field without adding it to the list or
consulting stale itemData. An unlisted value remains visible as itself.
An explicit Null selection and an explicitly typed empty string are
distinct, and untouched Null is never converted automatically.

The actual disposable Kassa import test uses the independently exported
four plain source entries and genuine Qt keyboard text entry/backspace:
listed selection, arbitrary new pending value, Null choice, intentional
zero-length text, and verification of unchanged physical data followed by
reverting the pending edit. The Keks and Kassa limited lookup tests still
pass. Other unrestricted Table/Query configurations, native lookup
authoring and full Access formatting remain separate work.

## Open numeric Table/Query lookups

A bounded direct Table/Query projection can now show the bound key as its
first visible column and accept unrestricted entry when LimitToList is No.
One/two visible columns, one to three direct physical projection columns,
and an optional direct ORDER BY are supported. Hidden bound keys still
require LimitToList Yes. Text/numeric conversion uses the existing checked
native field input path; unlisted numeric text becomes the typed key,
invalid numeric text is rejected without replacing the pending key, and
the lookup source is never edited. Actual relationship constraints still
apply when saving the edited record.

On the exact original Kassa database, A_R.ReNr's list contains all 9,084
unique physical invoice keys from tblRechnungskopf. The other original
A_R lookup refers to unavailable tblReKopf; it is not substituted.
The independent tblGeldeinlageGrund.BuTyp test checks all 15 ordered
booking-type keys and supplementary text values, real two-column editable
Qt selection, invalid typed text refusal, and valid unlisted numeric
pending input followed by reversion. The stored original row remains
unchanged. This does not claim arbitrary SQL/lookup styles or native
Lookup Wizard authoring.

## Native table Lookup authoring

The native field designer now has a separate Nachschlagen tab for owned
non-generated Text, Byte, Integer and Long fields. A user can choose the
ordinary text field or a supported ComboBox, Table/Query or single-column
Value List, source text, column count/widths, and LimitToList. The editor
validates the complete supported configuration and actual source before
saving, with BoundColumn 1 and no column headings. Imported original
properties remain read-only. Saving is a metadata-only optimistic
savepoint update with readback, not a reconstruction of the physical
table. Clearing the lookup leaves stored values intact. Numeric type
migration requires clearing an installed lookup first; source name/SQL
repair after unrelated rename remains separate.

Native configurations persist under their own version identity (a removed
and recreated property cannot revive a previous DAO Property object).
Named read access uses the same bounded property collection as the
original metadata; general DAO lookup property authoring is not claimed.
The actual native source/key editor and Value List have tests with
physical saved values, bad configurations/missing sources refused,
clearing/recreation, and a real table field designer save followed by
closing/reopening the project and observing the bound caption.

## Copying table lookups into newly generated form controls

When a native form designer generates a newly selected bound field from a
physical table, supported lookup metadata is copied as a separate saved
field_lookups snapshot. A generated ComboBox has the copied source,
column count/widths, bound column and LimitToList. An already saved
generated field retains its previous snapshot or ordinary TextBox.
Changing/clearing table lookup properties later therefore does not
silently change existing forms. Explicit imported form controls are
unchanged. Unknown/missing/unsupported sources are not fabricated; an
unsupported new inheritance remains a TextBox. Password-masked fields
do not inherit a lookup, and a conflicting saved combo/password mask
is refused. Only a physical, non-shadowed source table and the bounded
validated lookup forms above are covered.

The native form test creates a genuine owned table lookup, checks both
new and preexisting generated fields, clears the table configuration
while retaining the saved form snapshot, opens the generated native
ComboBox, types a displayed caption and saves the real bound numeric key.
A separate main-window designer test verifies the persisted snapshot from
the actual + Formular save path. These tests are in addition to the
datasheet and native field designer coverage.

## Explicit form designer control type

The generated bound field's Feldeigenschaften dialog now offers three
choices: preserve the existing control (automatic inheritance only for a
newly selected field), use a TextBox, or freshly copy the supported lookup
from the table. The choice is a designer draft action, included in the
draft undo/redo history and consumed on save; the actual saved control is
the resulting field_lookups snapshot or its absence. An ordinary save
cannot silently refresh an existing snapshot. Explicit refresh refuses an
unsupported or missing lookup, and cannot be combined with a Password
input mask. The visual designer shows the resulting ComboBox or TextBox.

The native form test checks old snapshot preservation versus explicit
removal and recopy of a changed lookup, missing-source/password/unknown
field refusal, then real bound ComboBox entry and physical save. The
main-window GUI test edits a previously created form via its Design
context menu, chooses an ordinary TextBox and subsequently refreshes
the lookup from the changed table configuration.

### Numeric field display precision

For an imported numeric table field with proven `DecimalPlaces` metadata,
explicit 0–15 overrides the predefined Fixed, Standard, Currency, Percent
and Scientific display precision. Auto (255) keeps the named format default.
Blank and General Number formats keep their existing behavior; custom masks
keep their declared digits. This changes presentation only, not the VBA
`Format` function, SQL values, raw editor input, clipboard, or stored precision.
The original Kassa Fixed/0 and General Number/0 fields are exercised against
real imported rows. No full Access 11 regional formatting parity is claimed.
See the [Access 2003 DecimalPlaces reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195835(v=office.11)).

Owned native non-counter Byte/Integer/Long, Single/Double, Currency and
Decimal fields now have a separate numeric `DecimalPlaces` setting (Auto
255 when unset). The field designer saves it atomically with Caption,
Description and Format. Native DAO fields, including detached builders,
expose the built-in Byte-valued property; recordset property values are
read-only. Clearing to Auto does not touch the actual stored numeric value,
and a nonnumeric datatype change or new AutoNumber requires Auto first.
Lookup metadata and original read-only properties are independent. Named
formats apply the stored precision; custom masks keep their explicit digits.
The tests cover actual DAO storage and field-designer reopen of a native
SQLite project, not Windows Access 11 runtime equivalence.

TextBox precision is now retained from the Access layout (including
control-type templates and individual overrides). Actual PDF text is checked
for both rounded example rows without changing the source. The same effective numeric
precision is applied in the form display, formatted search and report
format precheck. VBA can read or change the TextBox Byte property independently
of Format; existing pending editor protections and the unrounded Value remain.
The original handoff declares four Keks Fixed/3 controls and one Kassa
Fixed/2 control verified against the actual source. The Keks nutrient source
is missing, so only its layout metadata, not its runtime, is verified.
ComboBox layout precision is retained, but numeric caption formatting and
numeric caption formatting needs separate verification.

Generated form and report bound fields now retain their own saved
`field_decimal_places` values. Newly selected bound table fields and proved
direct query projections inherit display precision and format, with explicit
alias captions preserved. Existing fields keep their saved snapshot (or Auto
when their older definition had no precision), even if table settings change.
A report whose SQL is replaced re-inherits the proven new source properties.
The Feldeigenschaften dialog can set Auto or 0–15 on numeric fields; an
invalid field or precision refuses serialization. The generated source
includes DecimalPlaces for individual bound controls and report group headers.
Formatting remains presentation-only; the current ComboBox caption path is
not a numeric TextBox formatter. Native authoring tests check persistence,
field-property editing, original lookup configuration, and actual form/PDF
output from a projected field without changing the physical row values.

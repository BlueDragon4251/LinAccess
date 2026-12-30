# Native form-control literal defaults

## Implemented scope

SaveAsText DefaultValue is retained as an expression string, including declared
control-type templates and explicit instance overrides/clearing. Native form
TextBox, ComboBox/ListBox adapters, standalone CheckBox/OptionButton and OptionGroup
objects expose DefaultValue. Grouped individual choices, other control kinds and
report controls reject the property with 438. Getters reject arguments with 450;
Null assignment raises 94, invalid scalar types 13 and expressions over 255 UTF-16
code units 5 before mutation. Scalar defaults resolve once. Metadata assignment
changes future initialization, not the current Value, SQL row or Dirty state.

This stage evaluates only finite numeric, quoted string (VBA doubled quotes),
Null and Boolean literals, with optional leading equals. Unbound controls initialize
once per instance. Bound controls initialize on an eligible new row of a writable
direct table with additions enabled. Existing rows retain database values. Shared
bound fields receive one value across their mirrors; differing default strings
for one field reject with 3251 rather than guessing a priority. New-row load/Undo
reinitializes from current instance metadata. Defaults create no Change/insert/
Dirty events and no stored record until actual data changes. Locked text fields
can receive defaults while remaining locked for user input.

AutoNumber columns stay with the existing generation adapter and are not default-
evaluated; opening/closing an untouched defaulted row does not consume IDs or insert
an empty row. An explicit control literal overrides a known SQLite table default
when that control supplies the inserted field. General table-default fallback for
blank control settings and import of Jet defaults remain unsupported.

Computed expressions are deliberately not evaluated by this literal stage. A
failed/overflowing/default conflict records a numeric error (3251/6 or conversion
error), shows a field placeholder/tooltip and raises on Value access. It cannot
silently bind NULL during an attempted record save. User input or an explicit
valid Value assignment can override the failed default for that row. Updating
DefaultValue alone remains a metadata change. Original expression text is never
included in these diagnostics.

## Evidence

Actual Qt/VBA/SQLite tests verify template inheritance/clearing, metadata versus
existing Value, a native bound VBA button changing future defaults, numeric/text/
Unicode/empty-string/Null/Boolean values, mirror consistency, unbound persistence
across navigation, locked fields, exact SQL empty-versus-NULL storage and an
explicit control override of a SQLite column default. SQL traces prove no insert/
Dirty/Change events during initialization and normal events during later user
input. Defaulted untouched rows create no records or sequence advances. Actual
save generates the next ID and persists the entered/defaulted fields.

Unsupported computed values prevent a partial/defaulted record insert before SQL;
manual user input fixes the field and permits saving. Numeric overflow, Error
Variant override, UTF-16 length, scalar-once conversion, unsupported controls,
reports and conflicting mirror defaults are tested. Targeted layout/original-heavy
regressions pass (39.04 s).

Across hash-verified original forms, all 34 nonempty default metadata entries are
retained by native getters; 15 unbound literal initializations match a separate
native Access-expression-parser evaluation. No unsupported adapters were counted
for these fixture entries. These probes use an empty database and no CodeBehind
handlers or original table rows. Bound original new-record execution, original
field typing and business-handler coverage are not inferred from these counts.

Contract reference: [TextBox.DefaultValue](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.defaultvalue)
documents new-record initialization, the 255-character limit, control precedence
and earlier-tab-order references. A Windows Access 2003 runtime oracle remains
unavailable; the native parser cross-check is not that oracle.

## Remaining scope

Computed/date/field/Forms/UDF defaults, full tab-order dependency semantics,
conflicting-default priority, Jet table defaults, bound blank-setting fallback,
AutoNumber allocation/display timing, OLE/complex fields, exact Currency/Date/
Decimal and validation/locale fidelity, complete new-row OldValue/error ordering,
OnOpen/Load timing and durable design-property writing remain open. This literal
stage does not establish complete Access default or record-lifecycle parity.

Validation: host 21/21 (87.53 s), Debian 12 21/21 (67.46 s), Ubuntu 24.04
21/21 (62.39 s), GUI-disabled core 1/1 (1.05 s). Fresh host/distro DEBs pass
exact payload/backend/permissions/fixture-exclusion checks; isolated installed
Debian/Ubuntu packages pass backend/counter execution and GUI startup. All four
original fixture hashes pass. Original counts remain 34 metadata / 15 unbound
literal initializations / zero unsupported adapters for these entries.

## Bounded calendar and closed expressions

The native form designer and imported form initialization now also accept
`Date()`, `Now()`, `Time()` and `DateSerial`/`TimeSerial` with three
signed integer literals. Clock values are sampled at initialization using
local civil time; the stored expression is retained on reopen. The existing
isolated VBA constant-expression scanner/host supports additional scalar
literal arithmetic, concatenation and known constants with no runtime
variables, arbitrary functions, database access or side effects. A later bounded extension below supports nested calendar functions; form
references and user-defined functions still refuse. General calculated default dependencies and full Access locale
and timing behavior remain open.

Actual imported-layout and native designer tests exercise Date/Now, leap-day
DateSerial, Time/TimeSerial, numeric and string expressions, existing rows
remaining unchanged, no phantom insert from defaults, exact saved SQL values
and reopened typed controls. The authored dialog explicitly rejects an
unsupported expression before accepting the supported one. The prior negative
default regression continues to require a real unsupported expression; a failed
default still blocks an incomplete new record until manually corrected.

A bound option group with a computed scalar default chooses the matching
option without making the new record dirty. Undo reinitializes that default.
Native VBA can select a grouped child with True (or signed -1) by updating
its owning group through the ordinary bound-value path; it does not synthesize
a click. False for an already unselected child is a no-op; clearing a selected
child requires an explicit group Value until exact Access behavior is compared.
Grouped OptionValue is readable as Long; dynamic remapping is still open.
An unbound, non-calculated option group can Requery its presentation without
resetting the selected value or reloading/writing the surrounding record.
[Access 2003 Value](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173476(v=office.11)),
[OptionValue](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173173(v=office.11)),
[Requery](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221575(v=office.11)).

The unchanged original Kassa `frmArtikel.Form_Current` now completes on
the actual imported `tblArtikel` copy, including the unbound article-search
option group's Requery. The test verifies its retained chosen value,
the actual enabled/visible search controls and unchanged article row count.
It does not fabricate the missing linked child source, or claim the entire
article-editing workflow is complete. Original archive hashes remain verified.

OptionGroup.Controls now exposes the actual scoped child collection (ordinal
or named Item, Count, Parent and enumeration), rather than returning all form
controls. Runtime OptionValue remapping now supports a previously unselected
grouped child with a valid Long value that conflicts with neither another
option nor the current group value. It updates instance metadata without
editing a record or firing a synthetic click. A subsequent actual VBA
selection stores the remapped number through the normal owning-group
binding. The exact selected-child remapping behavior remains refused rather
than guessing. Native tests exercise scoped collection identity, out-of-scope
lookup refusal, actual VBA remapping and persistence of 7 as a new physical
record while the previous physical record retains 1.
[Access 2003 Controls collection](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa210660(v=office.11)).

### Closed calendar expressions

A separate explicitly allowlisted default-expression mode now evaluates nested
native calendar functions (DateAdd, DateDiff, DatePart, DateSerial, TimeSerial,
date/time conversions, calendar components, Weekday and the local clock).
It accepts only bounded scalar expressions without object/field/variable
references, arbitrary user functions or data access. Null calendar results
remain Null. Compile-time VBA Const, Enum and optional parameter defaults keep
their existing stricter scanner, with clock/function calls refused as before.
Native authored DateAdd over DateSerial on January 31 yields February 29 and
reopens with its expression intact. The imported bound default now samples
the next local date using DateAdd over Date; the actual saved dates are
checked independently. The native designer and imported invalid-default test
still reject DLookup, the core test rejects arbitrary functions, form and
database references, and the original pending-edit/error behavior is retained.
No reference-based, arbitrary user-defined or full locale-dependent
default-expression parity is claimed.


### Scalar functions and ordered same-form control references

The isolated native default-expression evaluator now admits a further
explicit list of already implemented scalar VBA operations: numeric
conversions/rounding, selected text functions, IsNull/IsNumeric, IIf and
Nz. These are form-default expressions, not new compile-time Const/Enum
grammar; the latter remains closed. The evaluator still refuses arbitrary
functions, domain/database access, object/member traversal and other
runtime services. Currency bindings retain their exact units without
interpolation as displayed strings.

A bracketed control reference such as `=[BaseInput]*2` may now read an
earlier top-level TextBox on the same form section and same bound/unbound
pass, with a strictly earlier TabIndex. The values are real typed control
values evaluated during initialization; a reference is not pasted into
the expression as executable source. Explicit default evaluation follows
tab order even when source declaration order differs. Unknown, forward,
ambiguous, cross-bound, calculated/nested and same-physical-field references
in this scope are refused. Brackets inside quoted literal text are not
references. Native authored additional TextBoxes accept this bounded
earlier-control syntax and retain the authored expression on save/reopen;
design validation uses a Null placeholder rather than reading a live
record. The actual scalar value is checked on form initialization.

Tests cover exact high-tick Currency and pure functions, rejection of
runtime/compile-time calls, reversed declaration order in a native
imported-layout fixture, real bound and unbound reference values, rejected
forward/unknown/cross-bound references and literal brackets, actual
intentional SQL insert, unchanged existing row, and native designer
rejection of a forward reference followed by successful save/reopen.
This is the bounded bracketed same-form TextBox scope, not full Access
expression/locale or cross-form support. Microsoft's [Access 2003
DefaultValue reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195837(v=office.11))
also documents qualified Forms references and default inheritance;
general form lookup and the Windows Access 11.0 execution oracle remain
open.


### Qualified same-form syntax and table-default precedence

The Access 2003 DefaultValue reference demonstrates a qualified Forms
expression. In the bounded earlier-control scope above, the author can
now also use `=Forms!frmInvoice!txtShipTo` or bracketed form/control
names such as `=Forms![Invoice form]![Shipping field]`. The qualifier
must identify the actual current form object by name, not its caption.
The expression resolves to the same typed earlier control value, not to
general Forms/object traversal. Wrong-form names, forward references and
unavailable controls are refused, including in the native design dialog.
Quoted literal text remains literal.

The actual native DAO table default is also checked against the documented
control precedence. A blank form control DefaultValue retains its blank
property while showing the inherited field default at the new-record
slot. An explicit control default expression supersedes the table
default for that bound new record. Runtime changes to the control property
do not modify an existing row or insert a record merely by displaying
the default. In the genuine fixture, the two DAO field defaults are 5
and 7; a form override referring to the earlier inherited 5 adds 4 and
saves 5/9, while an independent DAO insert still saves 5/7. The existing
row remains 40/50. Both UI values and SQL storage are verified.

The qualified syntax is tested in an imported-layout form and native
designer save/reopen, with wrong-caption/wrong-form and forward-reference
refusals. This extends only the supported same-form earlier TextBox
scope, not cross-form default lookup, arbitrary runtime expressions or
Windows Access 11.0 event/reference equivalence. See the [Access 2003
DefaultValue documentation](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195837(v=office.11)).

## Owned table scalar default expressions

Native field DefaultValue accepts an isolated, deterministic subset of
Access arithmetic, comparison, concatenation, numeric conversion, and
scalar string functions on numeric, Boolean, Currency, Text and Memo
fields. A deterministic expression is converted to the exact supported
field value, checked, and stored as a safe literal SQL default. The
original authored expression is retained in owned metadata, including
its original leading equals sign and spelling. Reading metadata proves
the stored literal agrees with the evaluated expression; it never
executes arbitrary SQL from the expression. Field editing, unrelated
property migration and table copies preserve that source. Clearing or
replacing the expression replaces its metadata; changing its field type
requires clearing the calculated default first.

The calculation cannot read other fields, user functions, tables, forms,
domain aggregates, random values, clock or implicit calendar functions.
Existing bounded Date/Now/Time/DateAdd and literal Date behavior remains
independent. New DAO Recordset.AddNew, SQL INSERT, datasheet and bound
form buffers inherit the same actual typed value. This is a bounded
native implementation, not a claim of all Access 11 expression or
locale parity.

[Access 2003 DefaultValue property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195837(v=office.11))
and [DAO Field.DefaultValue](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/field-defaultvalue-property-dao).

## Typed defaults across earlier scalar controls

The existing closed scalar evaluator now supports unambiguous earlier
TextBox, CheckBox, single ComboBox and OptionGroup values as default-expression
references in the same form/section. These four top-level control types can
also receive a supported default expression. Earlier tab order, matching
bound/unbound scope, distinct physical fields, no calculated controls, no
nested/option-child references and the exact same-form qualifier remain
required. No arbitrary live object evaluator or cross-form lookup is added.
The native designer recognizes and saves this same bounded shape; dynamic
OptionGroup values are checked at actual initialization, rather than treating
a Null design placeholder as a real selected value. A non-Null reference-based group default
must be an integral unique option value; invalid values are explicit error 5,
not an unrelated selected child or an inserted row.

The native authored case checks real existing and new-record buffers: a
checked earlier control selects an option, that group supplies a numeric
text field and bound ComboBox key, and a later text control reads the actual
accepted key. Displaying defaults leaves the record clean and does not insert;
an intentional edit/save persists the actual flag, group choice, derived
number, combo key and text. A dynamic invalid choice and forward reference
are separately refused. Complete cross-form/default-expression and Access 11
reference behavior remain open.

The exact user-provided Access 11 Kassa handoff also retains all 34 original
DefaultValue properties and verifies 15 unbound literal initializations with
zero unsupported control adapters, independently of original event handlers.
The focused `run-access2003-handoff.sh <build> --defaults-only` path verifies
all archive hashes and uses the existing real form default diagnostic; the
regular handoff workflow executes it separately from the query, report and
cash tests without skipping any of them.

## Qualified earlier open-form references

An explicit `Forms!FormName!ControlName` or localized `Formulare` reference
can now read the accepted typed scalar Value of a uniquely identified already
open, visible, non-modal Form in the same project connection. Bracketed root,
form and control names are supported. The referenced TextBox, CheckBox,
ComboBox or OptionGroup must be top-level and not calculated; a loading,
closing, unavailable, duplicate-name or other-project form is refused. The
current-form reference retains the earlier-control and same-boundness rules.
Only the isolated scalar evaluation receives the returned typed value; no
source focus, save, query, default evaluation, VBA or general object host is
invoked. An accepted unsaved source Value may supply the next target record,
without committing the source or modifying existing target rows.

Native authoring and the visual controls/layout editor validate qualified
references against unique saved native or imported form metadata within the
project. The named source control must be supported by that saved layout;
wrong or missing forms/controls and ambiguous saved definitions are refused.
The designer never instantiates the other form or evaluates its code. Runtime
still requires the actual open source; a saved definition is not a value.
Tests exercise actual native source/target forms, existing and new rows,
source Value changes without an implicit save, missing and cross-project
references, metadata-backed imported control lookup and ambiguous open-form
names. General subform/hidden/modal/cross-project references, arbitrary object
expressions and Windows Access 11.0 reference parity remain open.

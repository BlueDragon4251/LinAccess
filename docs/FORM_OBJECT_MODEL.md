# Imported form object model

This is an executable C++/Qt subset for imported AccessFormPreview dialogs, not a
complete Access class engine. Form/control references target actual widgets and
SQLite project records. Original MDBs are never opened for writing.

Supported paths:

- `Set frm = Me`, `Forms(name/index)`, `Forms!name`, `Forms.Item(...)`,
  `Forms.Count` and For Each over open imported forms in opening order.
- The Forms collection is restricted to the same QSqlDatabase connection. Other
  project dialogs are excluded. Closed/cancelled forms are excluded.
- Form `Name`, `RecordSource`, `Dirty`, `NewRecord`, `Requery`, `SetFocus` and
  named control-value reads/writes. Name/RecordSource/NewRecord setters currently
  fail explicitly; dynamic record-source changes remain open.
- `Me.Controls`, `Me.Controls(name/index)`, Controls.Item/Count and enumeration
  of instantiated named controls, including explicitly hidden controls.
- Control Name, ControlType, Caption for supported label/button controls, typed Value for supported data controls,
  Visible/Enabled, SetFocus and bounded ComboBox/ListBox Requery. The latter
  executes table/SQL/saved-query row sources through the shared query adapter,
  uses the native multicolumn model and configured BoundColumn, and blocks
  synthetic dirty signals during reload.
- Access acLabel/acTextBox/acCommandButton/acComboBox/acListBox/acCheckBox/
  acOptionButton/acToggleButton/acSubform/acRectangle/acLine constants.

Live wrapper identities are cached weakly so `Is` compares the same form/control
consistently without retaining the Qt dialog. QPointer guards destroyed targets;
closed or destroyed targets fail with error 2450. No stale raw widget pointer is
used after destruction. A Forms wrapper is currently anchored to its originating
form context; application-global/module-lived collection ownership remains open.

Bang and dot lookup are distinct: `Forms!example!Name` reads the control, while
`Forms!example.Name` reads the form property. `Me!Name` and `Me.Name` follow the
same separation in imported form hosts. DAO also separates `rs!EOF` from `rs.EOF`
and `rs!Fields` from `rs.Fields`. Assignment finds the final member separator
outside quoted arguments/bracket names, including controls named `Name.Field`.

## Evidence

The GUI regression clicks synthetic VBA handlers to enumerate controls with
Access constants, compares form/control identity, writes and saves a different
open form, verifies real SQLite changes, tests bang/property name collisions,
updates row-source data and requeries a real combo, and checks closed/deleted
references and separation between project connections.

All 47 original Kassa form artifacts are instantiated without their original VBA
executing during this structure test. The collection Count, names and control
types of their supported instantiated widgets are inspected. Original handler
execution remains separately measured as eleven keypad buttons/helpers and one
DAO insertion button; this does not demonstrate the complete application.

## Remaining limits

Reports is now a separate project-scoped collection, with bounded read-only
record binding and Open/Close/NoData event support (REPORT_EVENTS.md).

Only named controls with a supported widget implementation appear in Controls;
unsupported Access controls are not fabricated. Default control-object coercion
and `Set ctl = Me!control` are incomplete; use Controls(name) for explicit object
references. Full property/event namespaces, dynamic control creation, module/class
lifetimes, custom form methods, native-designed forms, complete report processing, embedded subforms,
combo bound columns/multicolumn rendering, control arrays, timers and Access
window-activation semantics remain open. Requery on unsupported control kinds
raises an explicit error. No COM/ActiveX implementation is implied.

Print/PDF and the scoped Application.CommandBars adapter are documented in
PRINT_PREVIEW_ADAPTER.md. They remain distinct from a complete Reports engine.

## Value versus object reference contexts

The evaluator distinguishes scalar reads from object-reference reads for Set and
property-assignment owners. `Me.control.Enabled = ...` must retain the control
object rather than try to assign through its current scalar Value. Both dot and
bang paths, parenthesized references and Forms collection paths are covered.
Reserved form properties such as Name/Caption keep their property meaning;
Set on a scalar raises error 13 and an unset assignment owner raises error 91.

`Me("control" & suffix)` resolves the actual Controls collection item; explicit
properties such as Caption/Visible/Value work on that reference. Implicit scalar
coercion of arbitrary objects and all default-member signatures remain open.
DAO bang references similarly retain a Field object for Set or a following
.Value, while ordinary `rs!field` reads keep their scalar behavior. Collisions
with Recordset EOF/Fields properties are exercised separately.

A hash-verified original Form_Load initializer now runs automatically and after
resetting actual Qt state: six Enabled/Visible assignments are checked. The
original module and form bytes are unchanged. This is control/event execution;
it does not claim that this form's complete record-source or business workflow
is compatible. The other two original Form_Load handlers remain separate work.

DoCmd.Requery ControlName resolves the supported control on the active native
form; Me.control.Requery resolves the caller's instance. A bound non-list data
control reloads the form record source after normal save/validation. Native
regressions check external SQL changes, separate caller/target combo models and
BeforeUpdate cancellation (2501). Unsupported control types still raise errors.

## Native text selection

SelStart, SelLength and SelText use the actual focused QLineEdit or editable
combo editor. Selection changes do not dirty records; SelText replaces the
selection (or inserts at the cursor), invokes the native Change path and can
be saved through normal form validation. No selection returns Null for SelText.
Unfocused access raises 2185, unsupported control types 438, negative positions
5, Null assignment 94 and Integer overflow 6. Large valid positions/lengths are
clamped to the native text bounds. UTF-16 selection is exercised with a surrogate
pair, replacement and independently read SQL values.

This native single-line selection adapter shares the bounded Text/Value buffer
in TEXT_VALUE_RUNTIME.md; formatted/multiline text, IME and rich-text parity
remain open. The original VBA
fixtures contain no selection-property calls, so evidence is the documented
Microsoft selection contract and native Qt/VBA/SQL tests, not original-handler
execution or a Windows Access reference comparison.

Focused Text and bounded Text/Value buffering are now implemented for native
text/ editable combo editors; see TEXT_VALUE_RUNTIME.md for update phases,
SQL/validation regressions and the remaining focus/input/reentrancy limits.

Bound OldValue, native text/combo Undo and BeforeUpdate self-change guards are
documented in TEXT_VALUE_RUNTIME.md. Original record values persist through the
form AfterUpdate callback; supported field conversion limits are inherited.

## Form control ControlSource readback and native TextBox rebinding

The supported native TextBox, ComboBox, ListBox, OptionGroup and standalone
CheckBox, OptionButton and ToggleButton now expose their actual saved
`ControlSource` as a VBA String. An unbound control returns the empty string;
no field is guessed from the control name. Group member buttons and other
unsupported controls remain outside the scope. Reading does not evaluate expressions,
change a record or change the form binding. Report group levels retain their
separate adapter. The existing native form-object test exercises VBA member
lookup, bound and unbound values, unsupported controls and unchanged binding
on a rejected setter.

For a native TextBox on a stable clean existing record of a flat, physically
verified writable-form source, VBA may assign ControlSource to a known direct
field name or an expression. The same widget and record are retained. The
field value/type, read-only calculation state, dependent calculations and
subsequent saved edits follow the new binding. The declared saved layout is
unchanged on reopening. Unknown fields fail before changing the binding;
non-TextBox writes, unbinding, dirty/new rows, linked forms, read-only query
sources and reentrant source changes remain outside the verified scope. In
particular no Access 11 dirty-on-rebind behavior is assumed. The regression
checks the actual VBA property assignment, typed field changes, calculation,
nulls, error-to-field restoration, unbound-to-field binding, navigation,
independent physical writes and unaffected other controls. The exact matched
Access 11 Kassa handoff also exercises the original frmBonParkplatz layout
with its original currency fields (business VBA disabled): rebind Preis to
Summe, verify exact currency ticks and both controls, save only Summe on a
disposable copy, compare the complete physical row and roll back. This is
not a claim that the original parking transaction handlers have been tested.

Access 2003 reference: [ControlSource Property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224120(v=office.11)).

## Original form ControlTipText

Explicit SaveAsText ControlTipText is retained as a String (up to 255 UTF-16
code units) on native form text boxes, command buttons, labels, list/combo
boxes, check/option/toggle buttons and option groups. The actual widget uses
the original text as its Qt tooltip; potential rich-text markup is escaped
for literal presentation. The native control getter returns the exact
original String, independent of temporary diagnostic tooltips. Runtime
assignment changes the session property and hover text immediately; an
empty String clears the tip, and the original source is unchanged. Existing
mask/default/list diagnostics remain visible and restore the changed
normal tip when their saved base value is released. Invalid length, Null
and invalid literal contents are refused. This is a bounded native Form
view implementation, not a claim about all Access controls, default-style
inheritance, imported design-time property editing, Page tabs, image/OLE/ActiveX
tips or the exact Windows mouse-hover timeout. Authored additional native
controls can store this property through the dedicated control designer;
see [FREE_FORM_CONTROLS.md](FREE_FORM_CONTROLS.md).
See [Access 2003 ControlTipText](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224131(v=office.11)).

The exact Access 11 handoff has nine explicit values in five original
forms. All nine are read from their independently hash-verified original
layouts; seven are checked against actual native widgets in frmArtikel,
frmKalender and VorfuehrFormular, without executing the original business
events. The native Form object tests also exercise a live runtime change,
empty value, 255-character bound and unchanged reopened source, including
an actual existing input-mask diagnostic which keeps its precedence.

## Form NavigationButtons and ScrollBars

Access 2003 defines form NavigationButtons as a read/write Boolean,
default True, and form ScrollBars as a read/write Byte (0 neither,
1 horizontal, 2 vertical, 3 both, default 3). The original Kassa
SaveAsText layouts contain both nondefault settings extensively.
See [NavigationButtons](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa172940(v=office.11))
and [ScrollBars](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223312(v=office.11)).

The native Form view hides its record selector and label when
NavigationButtons is False, retaining the actual bound record model and
programmatic navigation. ScrollBars controls which axes permit visible
scrollbars as needed; neither means neither axis displays a scrollbar.
Runtime setters update the live form chrome, not the stored source
definition or rows. Reports, text-box ScrollBars, datasheet presentation,
and full native Access chrome equivalence remain outside this scope. Existing separate editing commands are unchanged.

The exact handoff check independently verifies all 47 original form
definitions and the native chrome on five actual layouts without running
their business events. A separate bound synthetic form checks runtime
toggles, direct Recordset navigation while hidden, errors and unchanged rows.


## Current-record selector independent of navigation

Access 2003 [RecordSelectors](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173228(v=office.11))
is a form-view read/write Boolean, default True, separate from
NavigationButtons. Thirty original Kassa forms explicitly turn it off.

For the existing single-current-record native form preview, the small
current-record marker is visible only for a bound form with RecordSelectors
enabled. It marks the current record using the existing record-selection
command, and shows its unsaved/new-record state. Programmatic record
selection and keyboard copying continue working when the navigator or both
visual selectors are hidden; the focus target must not be a hidden control.
Existing record write and validation boundaries are unchanged.

The actual form test exercises marker click, unsaved/undo indicator,
runtime visibility, both-hidden keyboard copy, and unchanged source rows.
The existing exact Kassa appearance check now also verifies RecordSelectors
for all 47 layouts, with live marker visibility on two of those forms.
Continuous multi-record selectors, datasheet presentation, and pessimistic
record-lock indicators are not claimed.

The direct bound VBA `Me` scalar property dispatcher now uses the same native
getters and setters as explicit Form/Report object references for AutoCenter,
AutoResize, ControlBox, CloseButton, MinMaxButtons, BorderStyle, NavigationButtons,
RecordSelectors and ScrollBars. Previously the direct `Me` syntax could fall
through to a nonexistent control despite the object property being implemented.
Existing design-only restrictions and native navigation validation remain; real
VBA executes window reads/refusals and navigation changes against actual widgets
without changing the current record or saved data.

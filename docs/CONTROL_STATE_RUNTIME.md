# Imported control state and tab traversal

SaveAsText NotDefault means the opposite of the supported property's built-in
default: Visible/Enabled/TabStop/AllowAdditions/AllowDeletions become false;
Locked/Modal/KeyPreview/FilterOnLoad become true. Explicit Boolean words/numbers
are also parsed; invalid values fail. Control-default template blocks remain
separate from instantiated controls. TabIndex is validated as a nonnegative
Integer. Original source bytes are unchanged.

Native controls retain imported Enabled/Visible across record changes. VBA
assignments update the same instance model; the legacy Me.control.Visible path
now shares it instead of being overwritten by the next state update. A Null
visibility assignment raises 94. SetFocus uses the actual visible/enabled control
check (2110), including the legacy direct statement path.

TextBox Locked maps to QLineEdit read-only state while keeping focus/selection.
VBA Value assignments remain possible on writable sources and follow normal
SQL save rules. Native ordinary Form ComboBoxes, ListBoxes, CheckBoxes, standalone imported OptionButtons, and OptionGroups now also retain
the actual control when explicitly authored or imported as Locked, rather than
rendering a diagnostic placeholder. Supported explicitly locked linked subforms are described below. Other unsupported
Locked kinds remain explicit diagnostics (3251).

Read-only data sources preserve configured Enabled. Line/combo editors prevent
input; checkbox/radio/checkable-button transitions are suppressed without
pretending that Enabled was set false. Read-only combo dropdown attempts are
rejected (2448). Source writability and designer Locked/Enabled are distinct;
this does not implement every Access read-only-control interaction.

TabStop false removes native Tab focus while retaining click/programmatic focus.
Exported TabIndex orders controls within header/detail/footer scopes. Native
Tab/Shift-Tab skips hidden, disabled and TabStop-false controls. Dynamic TabStop
changes the live focus policy. Dynamic TabIndex in a flat section moves a real
control and renumbers other positions without dirtying SQL data; it validates
0..count-1 (5), Integer overflow (6) and Null (94). Nested groups, tabs, subforms
and custom controls reject dynamic reorder with 3251. Duplicate/default indices
retain stable source order; complete LoadFromText index normalization is open.

## Evidence and corrected original boundaries

Native Qt/VBA/SQL tests verify imported flags, both tab directions independent
of construction order, live reorder/renumber, error preflight, unchanged focus
and record data, locked-user input versus programmatic writes, persisted states
across navigation and read-only checkbox/combo/option-group input protection.
A hash-verified original flat layout is traversed in both directions with original
metadata and no original VBA execution. The unchanged original initializer still
performs its six actual Enabled/Visible assignments.

The 47 original forms retain 879 parsed controls; 81 command buttons are declared
visible before VBA, correcting the earlier count of 86 that ignored NotDefault.
Hidden controls remain instantiated for VBA. The original calendar's exported
Enabled flag now makes the native control disabled. Its selection regression
first verifies this state, then explicitly enables it through the actual property
adapter. CALENDAR_RUNTIME.md qualifies those original event tests accordingly.
Windows OCX activation/persistence has not been compared with an Access oracle.

## Remaining scope

This is not full Access keyboard or visual parity. General nested/page cycle behavior (bounded flat Cycle is now implemented in
FORM_CYCLE_RUNTIME.md), mouse focus validation, Enter/Shift-Enter behavior,
label access keys, container/subform tab scopes, disabling a focused control,
remaining Locked kinds, other default-property inheritance and exact Windows focus/rendering
traces remain open. Qt rendering is not an Access 2003 pixel reference.

References: [TabIndex](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.tabindex),
[TabStop](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.tabstop),
[Locked](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.locked).

## Locked list controls in ordinary forms

The Access 2003 [Locked property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213208(v=office.11))
distinguishes editable data from the Enabled state. A saved native ComboBox and
ListBox now retain their actual models, display values and enabled focus when
explicitly marked Locked. The native designer already stores this property
for both list kinds; the preview now honors that persisted definition. The
existing read-only input restrictions prevent a locked ComboBox editor from
accepting typed characters or arrow/wheel value changes and refuse opening its
popup. The ListBox uses its existing read-only mouse and keyboard restrictions.
Explicit Requery and allowed VBA Value assignments continue to work against
the genuine underlying data. Runtime Locked on a stable ordinary form combo
can be read and toggled without modifying the design or the record; a pending
edit or visible popup must be resolved first rather than discarded. Null
assignment is rejected. Navigation retains the current instance state and
reopening restores the saved design state.

A native designer interaction and actual SQL-backed form regression exercise
both list kinds, rejected keyboard and mouse edits, focus, programmatic
updates, navigation, unlock and actual user edits, undo and reopening.
Exact Access 11 popup/focus/event behavior for locked controls, dynamic lock
during active validation and report-specific behavior are not claimed.

## Locked Boolean controls and option groups

Native form authoring and the runtime now share the supported control-type
policy for CheckBox and OptionGroup Locked. Imported standalone OptionButtons
also use their native Boolean input path. An explicitly locked group retains
its real radio-button controls and selected value instead of a placeholder.
The group-level read-only state applies to its members; unsupported independent
member locks are not presented as implemented. The native read-only button
adapter suppresses arrow-key selection as well as value changes by mouse or
Space, because Qt exclusive-button focus movement could otherwise select a
different option. Tab navigation, Enabled and protected data are separate.
Programmatic Value assignment follows normal writable-source checks. A stable
choice control can be locked/unlocked through VBA; pending validation is not
silently discarded. Saved defaults apply on the clean new record without
automatically inserting it.

A real native designer and SQL-backed form test covers the stored Locked
flags, default values, keyboard and mouse rejection, unchanged data and update
events, permitted programmatic writes, runtime VBA unlock/relock, actual user
edits, navigation and reopened design. A separate imported standalone option
inherits the original NotDefault representation and verifies unchanged data then
a genuine unlocked edit. For the six supported ordinary form control kinds,
Locked is now read from the unnamed type template, while an explicit instance
setting overrides it. No independent group-member lock is inherited. Native
metadata tests exercise each type; real imported standalone input verifies the
behavior. These paths preserve the prior event policy; full Access 11 focus/click
timing, independently locked group members, ToggleButton and other unsupported
control kinds remain outside the verified scope.


## Explicit Locked on a linked subform

Access 2003 distinguishes the subform control's Locked property from the
contained form's editable recordset. Native authoring now accepts an explicit
Locked setting for a linked Subform with real master/child field definitions.
Imported SaveAsText Locked=NotDefault (including the unnamed Subform type
template unless explicitly overridden) uses the same bounded path. A locked
linked control resolves the actual source and validates the saved link and
write-policy proof; it then opens the existing native **read-only linked
snapshot**, with editing, additions and deletions disabled. It does not merely
disable a widget over a still-writable recordset. The effective snapshot
continues to show the matching rows, navigate children and follow master
navigation; the parent remains independently editable. The saved design
permissions are retained, so reopening a newly unlocked design may use its
formerly proven editable linked policy. Reading the control's Locked property
reports its actual saved flag; dynamically changing the flag on an already
open embedded object is explicitly refused rather than silently replacing a
live recordset or losing pending state.

Native designer, actual SQL, recordset and imported-form regressions verify
locked browsing, parent and child navigation, rejected input and direct
Value/DAO mutations, refusal to enable child edits or switch its recordset,
independent parent save, a fresh editable child after design unlock, and
preserved missing-source diagnostics. An imported locked subform whose source
does not exist still reports the actual unavailable source; no missing data or
object is synthesized. The original Kassa linked control
frmArtikel.ufrmÄnderungenArtikelstamm refers to a missing source form in the
supplied archive and is not certified as working. Direct independent database
VBA/SQL operations are not sandboxed by a control property. Unlinked locked
subforms, live toggle/reentrant recordset replacement and complete Windows
Access 11 event behavior remain outside this scope.

## Standalone CheckBox TripleState

Access 2003's [TripleState property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173460(v=office.11))
distinguishes the control's Null presentation from a False value.
Imported form checkboxes honor the saved control template and explicit
per-control override. A three-state standalone checkbox displays Null
as its partial state; a two-state checkbox displays the same underlying
Null as unchecked. Changing the live Boolean TripleState property
changes the presentation without changing the value or marking the
record dirty.

Actual user state changes pass through the existing control dirty,
validation and save path, including a partial-to-checked transition.
The regression verifies real mouse input, saved True/False/Null in
a nullable integer source, Undo, and property-only changes against
independent physical reads. It does not assert that a Jet Yes/No
column accepts Null. Grouped options, standalone option/toggle buttons,
report rendering and native designer property editing remain outside
this lane.

### Native checkbox design

The existing form-control designer also exposes TripleState for native
standalone CheckBox controls. Its Boolean definition is validated and
emitted as the ordinary Access property; other control types cannot
save that property through this lane. The test changes the real
designer checkbox, saves and reloads the exact native definition,
opens the resulting form and verifies Null presentation. Cancelling
the designer leaves the prior definition unchanged; switching the
property back to False preserves the physical Null.

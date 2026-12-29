# Native Access 2003 form and control Undo events

The native form retains imported OnUndo and can author a form or bound text
field event in the existing event-binding designer. Native authored TextBox
and ComboBox procedures are emitted, and focused controls read their current
instance binding. Actual VBA Form.Undo and the native second-stage Escape
path can dispatch Form_Undo(Cancel As Integer). A focused TextBox or ComboBox
with a pending control edit runs its own Undo event before restoring the
field value. Cancel or event failure preserves the pending edit; a cancelled
field Undo consumes Escape instead of falling through to whole-record Undo.
Clean forms are not treated as pending records.

The isolated record-operation guard prevents reentrant record navigation,
form save or draft edits during the cancellable event. Explicit VBA database
actions are not rolled back with the form draft. The guarded native behavior
does not claim exact COM cancellation error codes or all possible event
reentrancy. Calling form Undo from BeforeUpdate may clear Dirty; the save
pipeline then stops before INSERT/UPDATE or AfterUpdate rather than saving
an untouched new record and consuming an AutoNumber.

Form, TextBox and ComboBox OnUndo are readable/writable String properties in
the current instance. The existing bounded native binding validator accepts
empty (disabled), an event procedure, a macro name or a function expression;
Null raises 94. Runtime replacement is refused during record commands,
linked subform contexts or close. It changes event metadata without making
the record dirty and does not rewrite the persistent designer definition.

Actual native tests run a Form_Undo procedure that logs the edited value and
cancels or accepts; verify an existing row and an unsaved new record after
BeforeUpdate calls Me.Undo, with unchanged physical row/AutoNumber and no
AfterUpdate. A focused editable ComboBox runs its native procedure, refusal
keeps the typed draft and acceptance restores the previous value. Actual VBA
reads, disables and re-enables form and combo OnUndo; disabled bindings do
not cancel or log the operation. In the actual native designer, form and
bound-text Undo are persisted with a conditional named macro. The condition
reads the focused editor's Text (not the previous committed Value). Actual
Escape and explicit Undo preserve a blocked draft; a subsequent allowed
edit restores the prior data. Existing control BeforeUpdate, programmatic
and keyboard Undo regressions remain intact.

The original Access 2003 [Undo Event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211463(v=office.11)),
[Undo Method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221630(v=office.11))
and [OnUndo Property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213970(v=office.11))
document the cancellable event, form/control scope and valid binding types.
Exact Access 11.0 oracle, cancel-button coexistence, Undo Typing, nonfocused
control event timing and other control kinds remain open.

## Implicit form Undo statement and original article fields (29 December 2026)

A document's own form module now resolves a standalone, zero-argument
`Undo` or `Call Undo()` statement to its existing Form.Undo member, only
when there is no declared procedure of that name or shadowing local/control
identifier. The fallback is explicitly form-instance and statement scoped:
standard modules, reports and arbitrary implicit methods do not acquire
this API. Arguments are refused. Native tests verify both statement forms
clear a two-field draft without changing physical rows, bad arity and a
shadowing variable preserve the draft, and an actual declared Sub Undo
retains dispatch precedence instead of undoing the form.

The existing cancellable control Undo operation remains guarded against
recursive record commands. A bare Undo inside that event now resolves
without an unsupported-procedure error; the outer field restoration still
owns the isolated edit. This does not claim synchronous nested Form.Undo
semantics for multiple independently edited fields or full Access 11
event ordering.

In the exact user-provided Access 11 frmArtikel source, controls EAN and
GebEAN contain text, EKP and VKP expose numeric values, and the selected
record has a Null Adressen_ID. Native keyboard edits call each unchanged
Dirty procedure and preserve the previous accepted typed value in its
original temporary control. The original source includes dormant Undo
procedures for EAN and GebEAN, but no OnUndo binding there; Escape restores
those controls without binding dormant code. EKP and VKP explicitly bind
their unchanged Undo event procedures, each containing bare Undo. Actual
Escape runs both successfully and restores the prior numeric values.
Adressen_ID also restores its original Null after native Escape. The
complete article row digest is unchanged across each temporary edit and
rollback. This verifies the actual numeric types in that source, not a
claim that EKP and VKP are Currency fields.

These checks extend the existing pinned original cash/article corpus and
do not modify original source definitions or user data.

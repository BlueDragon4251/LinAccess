# Native control focus events (Access 2003)

A real focus transition between two different directly rendered controls in
one form now notifies the old control's declared LostFocus event, then the
new control's declared GotFocus event. The supported controls are TextBox,
editable/native ComboBox (including its line editor), ListBox, CommandButton,
CheckBox, ToggleButton and standalone OptionButton. The bindings are
preserved on import, emitted from the native stored-form authoring path and
readable/writable as OnLostFocus and OnGotFocus in the current form instance.
They accept the existing bounded event binding kinds, including disabling
the event with an empty string.

The Qt transition is observed after actual focus movement. The previous
editor must have completed its pending control update; a rejected update,
nonexistent new focus, or same logical control is not treated as a completed
control transfer. The ordinary formatted-value refresh remains intact. A
LostFocus handler that redirects focus or closes the form does not cause a
stale GotFocus notification for the originally proposed target. Nested focus
transitions during one handler are guarded, not reinterpreted as a complete
Access event queue. Cancelling focus transfer before it happens is separate
Enter/Exit work, not simulated through post-transition events.

The native tests use the real keyboard Tab route after a field edit and
independently verify BeforeUpdate, AfterUpdate, LostFocus, GotFocus ordering
within the form; the physical row remains unchanged until record save.
SetFocus, ComboBox focus proxy, native mouse click, repeated focus on the
same control, runtime disabling/enabling and reentrant redirection are also
exercised. An independently native-authored form preserves all declared
control focus bindings.

The exact original Access 11 frmRegistrierkasse has a visible calculated
GegebenDisp control with its declared unchanged GotFocus procedure. After
the original cash InputBox cancellation, the actual native focus is restored
to the existing Andere control. A synthetic unbound Gegeben Currency amount
is then cleared by the original GegebenDisp_GotFocus when the actual
calculated control receives focus, without altering the cash/invoice/basket
row digest. This does not authenticate against any original credentials.
The exact source cash and article regression workflows remain in place.

This scope deliberately excludes initial/cross-document focus, form-level
GotFocus/LostFocus, nested subform boundaries, Enter/Exit with cancellable
pre-transition semantics, and exact Access 11 reentrant event ordering. The
original frmBon has bound OnGotFocus metadata on MengeInterim and
PreisInterim but its VBA contains Menge_GotFocus and Preis_GotFocus without a
matching EventProcPrefix; no missing source procedure is invented.

References: [Access 2003 GotFocus](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211385(v=office.11)),
[LostFocus](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211410(v=office.11)),
[OnGotFocus](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213949(v=office.11))
and [OnLostFocus](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213955(v=office.11)).

## Controlled same-record Enter and cancellable Exit (29 December 2026)

The native Tab/Shift+Tab path and the explicit Control.SetFocus method now
read and apply the original OnExit binding before moving between two
different supported direct controls in the same form/record. The existing
pending control validation runs first. Exit can cancel through its
Cancel argument or DoCmd.CancelEvent. Rejection retains the current focus,
does not save the record and does not dispatch the destination's Enter or
GotFocus. A refused VBA SetFocus returns native error 2110. Recursive
controlled transfers during the cancellable event do not bypass the result.

For these same explicit paths, if the destination has an OnEnter binding,
the native handoff releases the previous editor's real Qt focus, dispatches
its LostFocus binding, then runs the destination Enter before that control
actually receives focus. The destination is focused only after the event
completes, and its GotFocus binding then runs. A scoped guard suppresses the
ordinary focusChanged pair during this explicit handoff. If the required
neutral focus state or target is unavailable, the bounded operation stops
rather than inventing event order. Enter is not a cancellable event; actual
handler failure prevents the target transfer; the old focus is restored only if no other widget has actually acquired focus. Nested explicit redirects
during this controlled sequence remain outside the supported scope.

OnExit and OnEnter both survive original import and native authoring, with
readable/writable current-instance bindings and an empty-string disable.
The native GUI tests verify control BeforeUpdate/AfterUpdate followed by
Exit while its old editor can still read Text, then LostFocus, Enter and
GotFocus in order. The Enter handler independently verifies that reading
the destination's Text before its focus raises 2185; GotFocus reads the
actual focused editor. Tests cover forward/backward Tab cancellation,
DoCmd.CancelEvent on VBA SetFocus, guard against recursive SetFocus,
same-control no-op, failed Enter with safe old-focus restoration and retry, re-enabled/disabled bindings and preserved physical
record rows.

Raw mouse transfers, initial focus, switching forms/subforms, tab cycling
that actually changes the current record, arbitrary reentrant redirects
and general Access 11 event ordering are not claimed here. The exact Kassa
and Keks handoff form exports do not contain bound Enter/Exit events;
independent native GUI tests exercise the supported routes while existing
exact original cash/article tests are retained.

Reference: [Access 2003 Enter](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211374(v=office.11)),
[Exit](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211378(v=office.11)),
[OnEnter](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213742(v=office.11))
and [OnExit](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213842(v=office.11)).

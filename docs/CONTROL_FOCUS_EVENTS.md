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

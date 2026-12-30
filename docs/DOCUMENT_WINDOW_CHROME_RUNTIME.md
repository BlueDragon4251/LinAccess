# Original Access 2003 document window chrome

Original root ControlBox, CloseButton, separate SaveAsText MinButton
and MaxButton, MinMaxButtons and form BorderStyle values are retained.
The Access defaults are control box and close enabled, both minimize and
maximize enabled, and sizable border. Independent native document windows
request the corresponding Qt window-decoration flags; embedded forms
do not acquire independent window chrome. A borderless window has no title
or control box, and the Dialog border and disabled ControlBox suppress
minimize/maximize. The saved MinMaxButtons value is still separately readable.

Form and report object getters expose those saved properties; live
assignment is rejected because they are Design-view settings.
Programmatic document Close, existing close cancellation, activation,
and geometric commands remain separate from title-bar flags.
Actual window-manager decorations vary by Linux desktop: Qt may omit
rather than dim a disabled close button. The Access thin/dialog border
resizing restrictions and MDI-specific decoration/keyboard behavior
are not claimed by this package.

References:
[ControlBox](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224117(v=office.11)),
[CloseButton](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224028(v=office.11)),
[MinMaxButtons](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa172733(v=office.11)),
[BorderStyle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223974(v=office.11)).

Native form design can retain ControlBox, CloseButton and MinMaxButtons
in the existing opening-options dialog. The settings are independent:
a hidden control box suppresses the title-bar buttons without losing
the user's separately selected minimize/maximize choice. Restoring
defaults re-enables all three settings. Nondefault window decorations
write form options version 7 with explicit chrome and AutoCenter;
versions 1–6 still load with their original shape and default window
settings. Clearing the nondefault decorations returns the appropriate
older canonical version. Report design and authored BorderStyle remain
outside this package; imported BorderStyle metadata and its decoration
rules remain supported. A saved version 7 form requires this or a later
LinAccess build.

The integrated authored-application GUI regression contains many
independent table, query, form, report and linked-record scenarios. Its
existing 20-second watchdog is restarted only after verified logical
subscenarios, not from modal event loops. A stuck dialog still expires
with the last completed substep and modal identity; the individual
assertions and timeout length remain intact.

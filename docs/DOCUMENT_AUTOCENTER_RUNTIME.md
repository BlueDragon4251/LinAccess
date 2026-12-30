# Access 2003 opening AutoCenter

Original form and report SaveAsText AutoCenter is parsed as a Boolean,
default false. An independent native form or report with AutoCenter
enabled is initially positioned relative to its known project window
before any original Open, Load or Current code executes. This is opening
placement, not a persistent geometry lock; subsequent user movement,
original MoveSize commands and reopening an already loaded instance are
not recentered. An embedded form does not get top-level geometry.
Without a known project window, the native implementation leaves
ordinary Qt placement intact rather than guessing an application window.

The existing Form/Report runtime object exposes the saved AutoCenter
value; assignment in the live view is explicitly refused because Access
2003 requires Design view. The default false case retains the existing
native behavior; last-saved position, AutoResize, design-time editing,
MDI frame decorations and exact Windows window-manager equivalence are
not claimed here.

Reference: [Access 2003 AutoCenter](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223904(v=office.11)).

Native form design now offers an explicit AutoCenter checkbox in the
opening/record options dialog, with the default unchecked. Cancelling
does not commit changes; restoring defaults clears it. Choosing
AutoCenter writes version 6 of form options, with explicit recordset and
chrome values. Previously saved version 1–5 options retain their exact
shape and default AutoCenter false. Turning off AutoCenter returns to
the appropriate previous canonical version. A malformed version 6
without its true Boolean marker is rejected rather than silently
discarding the user's setting.

The new design option is currently form-only. Original report AutoCenter
continues to be supported as imported opening metadata. The newer form
options format requires this or a later LinAccess build.

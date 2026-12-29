# ComboBox AutoExpand (Access 2003)

AutoExpand defaults to Yes for imported and native ComboBox controls,
including the imported default-control template; an explicit No is
preserved. The native form designer's Listeneigenschaften dialog includes
the property and persists the selection. In a stable native form combo,
VBA can read and write AutoExpand without changing the accepted bound
value. Null is rejected with error 94. Turning expansion off removes the
inline completer, including across RowSource requery; turning it on
recreates a case-insensitive starts-with inline completer using the actual
display column, not a hidden bound key.

For a real printable keyboard input in a closed editable combo with an
unloaded nonempty RowSource, enabled AutoExpand prepares the actual list
once before the character reaches the native editor. This fixes the
previous failure in which a combo did not have its choices until its
popup was opened. Loading preserves the user text/selection or the
whole-field replacement selection when the raw key becomes a display
caption. The existing bounded row loading, cancellation, typed binding
and NotInList paths are retained. The currently accepted Value stays
separate from the completed pending Text; accepting the control through
the ordinary validation pipeline stores the actual bound key, not the
display caption.

Actual native GUI tests start with an unloaded numeric-key combo and
visible labels Alpha, Beta and Alpine. Typing a prefix fills the first
matching label and selects its suffix; the old accepted key remains until
Save. Explicit disable preserves literal typed text across Requery,
re-enable selects the new matching suffix, and genuine Save persists the
numeric key of Alpine. A real Listeneigenschaften dialog toggles the
checkbox and returns a native authored combo that remains disabled after
loading its list. The original exact-source frmArtikel uses the actual
cmboArtikelname values to locate a unique ASCII prefix of another real
article. Native typing completes its real label and the unchanged original
AfterUpdate navigates to the independently identified key, with the
complete original article-row digest unchanged. No original label or
data value is printed in the diagnostic.

This is bounded closed-popup prefix filling. Exact Access 11 locale
collation, duplicate-caption ambiguities, open-popup matching when
LimitToList is active but AutoExpand is No, full programmatic Text
completion behavior and all NotInList/event-order corner cases are not
claimed. Existing explicit unique-caption validation and native popup
selection continue to apply; a displayed completion is not proof of a
successful committed lookup.

References: [Access 2003 AutoExpand](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223909(v=office.11)),
[LimitToList](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196277(v=office.11))
and [BoundColumn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223987(v=office.11)).

The portable layout regression for opening a popup with a literal typed
partial draft now explicitly sets AutoExpand=No, as required for that
literal-text scenario under the Access 2003 default of Yes. Its original
assertions (unloaded list, literal pending text retained when popup loads,
actual selected key and saved row) remain in place. A separate default-Yes
scenario verifies the completed label and selected suffix, real popup
opening with the completed draft, unchanged bound key before selection,
and actual selection/save. The native dynamic-combo suite exercises both
rather than requiring default-enabled expansion to behave as disabled.

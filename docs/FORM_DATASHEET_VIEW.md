# Access 2003 form datasheet metadata

The source decoder keeps DefaultView (0–4) and ViewsAllowed (0–2)
as distinct form-level settings with the original default values of zero.
The open native form object reads the saved properties as Byte values;
changing them on this open preview is outside the supported scope.
These are saved view settings, not a claim that the current presentation
is a datasheet. Form and report layout geometry is unchanged.

The decoder independently retains explicitly saved ColumnOrder,
ColumnWidth and ColumnHidden on controls, including zero and omitted
values. Form Visible and Width remain independent. It also retains the
form's explicit datasheet font name, point height, weight, italic/underline
when present, row height, and gridline behavior/color. Missing optional
appearance settings are not filled with a guessed Windows preference.
The source definitions themselves remain unmodified.

This is the foundation for rendering actual form datasheets, especially
the original Kassa subforms. It does not yet change the native form view,
implement CurrentView or the full datasheet editing and focus/event model.

Access 2003 references:
- [DefaultView](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195838(v=office.11))
- [ViewsAllowed](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa663048(v=office.11))
- [ColumnOrder](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224067(v=office.11))
- [ColumnWidth](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224081(v=office.11))
- [ColumnHidden](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224064(v=office.11))
- [DatasheetFontHeight](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224215(v=office.11))
- [DatasheetGridlinesBehavior](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224235(v=office.11))

## Exact Access 11 source check

The verified Kassa handoff supplies 47 unchanged form layouts. The native
decoder matched 13 saved datasheet opening views, 33 explicit column
positions, 180 explicit widths, 20 explicitly hidden columns, 40 font
heights, and all 47 saved font names and gridline settings against the
original source. A source font name can be explicitly empty; that
remains distinct from an omitted property. In the actual read-only
ufrmJournal definition five direct bound text boxes are retained,
of which two are not hidden by the datasheet settings.

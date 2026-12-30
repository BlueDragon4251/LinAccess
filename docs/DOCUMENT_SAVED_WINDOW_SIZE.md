# Original AutoResize=False opening size

Access 2003 defines AutoResize as a design-time Boolean (default true).
When false, an ordinary form/report opens at its previously saved size.
The native source decoder now retains that Boolean and explicit signed
root SaveAsText Left/Top/Right/Bottom window coordinates.

An independent native document with AutoResize off and all four explicit
coordinates defining a positive width and height (each at most 32767
twips) requests that opening size using the existing 96dpi twip mapping.
AutoCenter applies to the resulting size before original event code.
Subsequent user movement/resizing or original geometric commands are not
overridden. Embedded forms keep their parent-defined geometry. Missing,
invalid, zero-sized or out-of-range rectangles keep the ordinary native
opening size; no omitted coordinate is inferred as zero.

The Form/Report runtime property returns the saved Boolean; writes in
the live view are refused. The default true case retains the existing
native sizing behavior, and exact Windows frame sizes, saved desktop
position, saving a newly resized window, full automatic sizing and
display-mode transitions remain outside this bounded implementation.

Reference: [Access 2003 AutoResize](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223923(v=office.11)).

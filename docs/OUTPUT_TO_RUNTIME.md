# Native Access 2003 HTML output

`DoCmd.OutputTo acOutputTable` or `acOutputQuery` with `acFormatHTML`
now exports an explicitly named real table or saved parameter-free
SELECT query to an explicit local .htm/.html file. Both the actual form
VBA and standard-module DoCmd paths, including named arguments, and the
native macro OutputTo action execute the same native implementation.
`DoCmd.TransferText acExportHTML` also exports the same bounded HTML
data table, with explicit field-name and UTF-8/Windows-1252 options.

The output preserves actual query projection/order and supported scalar
values, including exact Currency units, Date text, Unicode, numeric and
Boolean values. Column headings, object titles and cell data are escaped
as HTML, never treated as executable markup. Null cells use a native
`data-null` attribute; zero-length text remains an ordinary empty cell.
OutputTo uses the native default UTF-8 encoding and includes headings.
The file is an ordinary standalone data table, not a reconstruction of
Access's Windows export styling.

All output is generated and validated before the atomic QSaveFile
replacement. One million cells and 16 MiB bound the export; binary and
unproven exact Decimal fields still refuse. A different object kind,
parameter/action query, inappropriate file extension, symlink, same
database file, other output format, nonempty template, AutoStart or
explicit OutputTo encoding is refused in this scope. No external
application is launched. The previous delimited TransferText path
retains its existing formatting, encoding and import behavior.

Actual native DAO tests verify table and query output, alias headings,
escaped text, exact Currency, Unicode, NULL/empty, Windows-1252 and
failed output preserving an existing file. Actual form and standard
module VBA and the native macro output the genuine project rows in
disposable files; prior delimited CSV tests remain in the suite. No
newer Access formats, report pagination/export parity or Access 11.0
Windows output comparison is claimed.

Access 2003 references:
[OutputTo](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220433(v=office.11))
and [TransferText](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220768(v=office.11)).

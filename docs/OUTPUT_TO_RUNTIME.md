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
database file, nonempty template, AutoStart or explicit OutputTo encoding is refused in
this scope; the Rich Text extension below adds the second supported format. No external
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


## Native Rich Text output

`DoCmd.OutputTo acOutputTable` or `acOutputQuery` with
`acFormatRTF` (Rich Text Format) now writes an explicit ordinary .rtf
file through the same actual data source, object-kind, bounded scalar
conversion and atomic destination checks as HTML. The result is a
standalone RTF data table with header cells and a title. It encodes
Unicode as signed UTF-16 RTF escape sequences, including surrogate pairs;
braces, backslashes, tabs and line breaks are escaped as literal document
content. Other control characters refuse instead of silently corrupting
the output. RTF is limited to 32 columns and the existing cell/byte limits.
Null and zero-length cells are visually blank in this presentation
format; native HTML retains the explicit Null distinction.

Tests verify actual table and query RTF, exact high-range Currency, Date
text, Unicode/emoji and literal escaped characters, incorrect extension
and unsupported-format refusal, preservation of an existing output on
invalid text, and genuine form VBA and native macro RTF output. The
optional local synthetic test-output probe produced an exact byte-identical
RTF in two test runs. Opening that generated file in the available
LibreOffice Writer reader and converting it to PDF completed; independent
PDF text extraction recovered the title/headings, exact Currency
900719925474.0993, date, euro/accented text, emoji and escaped braces/
backslash. This is native reader interoperability evidence, not an
Access 2003 Windows visual-output comparison.

AutoStart, templates, unspecified destination, report/form/module RTF
exports and other Access formats remain outside this bounded scope. The
Access 2003 OutputTo documentation contains the RTF table example:
[OutputTo](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220433(v=office.11)).

## Application.ExportXML: native data-only export

Access 2003's application method accepts named tables and saved
parameter-free SELECT queries, with a local absolute .xml DataTarget.
Optional Encoding supports acUTF8 (default) or BOM-marked little-endian
acUTF16. Actual form and standard-module VBA use the same implementation,
including positional and named arguments. The native XML contains a
dataroot with one element per row and child elements per non-Null field.
Empty text is an empty element, omitted fields are Null. Date/time uses an
ISO date-time separator, Boolean values 0/1, and Currency preserves
fixed-point precision. Literal XML markup and carriage returns are safely
escaped. The conservative ASCII name subset uses the reversible Microsoft
_xHHHH_ name convention for other UTF-16 units and escapes literal
escape-like prefixes; this is not a claim of identical Access 11 name
encoding for every Unicode identifier.

XML output uses the existing bounded native scalar export and atomic
replacement restrictions (one million cells, 16 MiB, no binary or
unproven Decimal fields). Invalid XML text, unsupported query/object types,
parameters, inappropriate destinations, schema/presentation/image outputs,
nonzero flags, filters, and related data are explicitly refused. This scope
does not yet implement XML schema or ImportXML, report presentation, or
byte-identical Access 2003 output.

References: [Access 2003 ExportXML](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221224(v=office.11)),
[object types](https://learn.microsoft.com/en-us/office/vba/api/access.acexportxmlobjecttype),
[encoding values](https://learn.microsoft.com/en-us/office/vba/api/access.acexportxmlencoding),
[Microsoft reversible name encoding](https://learn.microsoft.com/en-us/dotnet/api/system.xml.xmlconvert.encodename).

## Application.ImportXML: explicit append to an existing table

The native data-only companion accepts an ordinary absolute local .xml
file and explicit `acAppendData` (2). Access 2003's actual default is
structure-and-data; omitting the option, selecting structure-only or
structure-and-data is refused rather than silently appending. The
supported shape is a flat, single-table dataroot using the same exact
encoded table/field names as ExportXML. Names are matched against the
existing catalog, not decoded into SQL. Empty elements are empty text;
omitted fields bind explicit SQL Null, including when a nullable field
has a nonempty default. Missing required or primary-key values refuse.
This is the native sparse-row policy, not a claim about all external or
Access 11 XML. The file contains no origin marker.

Owned scalar native declarations and explicitly declared physical
Currency ticks are supported (exact fixed-point conversion; no lost
digits). Generated-key tables, unsupported fields, unknown/duplicate
names, multiple tables, nested data, attributes/namespaces, DTDs,
declared entities and processing instructions refuse. File size and
projected cell count are bounded. The full XML is parsed and converted
before insertion; all rows are appended in one savepoint, preserving
existing rows and rolling back on a later constraint failure. No new
table, schema or external destination is created.

Reference: [Access 2003 ImportXML](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221346(v=office.11))
and [AcImportXMLOption](https://learn.microsoft.com/en-us/office/vba/api/access.acimportxmloption).

## Native desktop import and export

The database navigator's table/query context menu and File menu expose
HTML, RTF and XML data export with an explicit format, XML encoding
choice, and destination file dialog. The selected object and project
generation are rechecked after dialogs, and the same native bounded VBA
output helpers write the actual project rows. The import action is
available on tables only: it shows the selected target, accepts an
existing XML file, uses explicit append mode, refuses an XML row name
that belongs to any other table, and requires open forms/reports and
datasheets to be closed. The GUI introduces no implicit structure
creation or overwrite of a database. CSV retains its independent
existing workflow. The UI tests operate the dialogs, inspect generated
files and verify committed rows, including refusal of a valid XML file
for the wrong selected table.


## Exact Jet Decimal data exchange

The existing CSV/HTML/RTF/XML scalar output path now carries proven
Decimal values as exact invariant fixed-point text, including typed
query projections and computed results. Encoded storage keys and
canonical Decimal query text use the existing exact decoder, not a
Double conversion. Binary values of other types remain unsupported;
malformed Decimal storage refuses rather than replacing an existing
output file. Null and numeric zero remain distinct in data output.

Delimited import and explicit XML append also support existing Decimal
fields with the exact source precision/scale and matching enforced
physical CHECK constraint used by Jet Numeric import and the native
SELECT INTO implementation. A Decimal declaration without this storage
proof, a shadow table/catalog or disabled constraints cannot authorize
the write. All other fields retain their existing import restrictions;
this is not general mixed imported-table support. The parser accepts
bounded invariant fixed-point text, normalizes redundant zeroes before
Decimal conversion, rejects exponents and values exceeding 28 precision
or target scale without rounding. Missing XML values and unquoted
empty CSV fields remain Null; failed rows retain the existing atomic
append rollback behavior.

The native tests create exact physical destination tables with the
real SELECT INTO runtime, import and export positive/negative 28-digit
values, a 28-place fractional value, zero and Null, and round-trip CSV
and both XML encodings through separate databases. They verify typed
aliases and computed Decimal output, HTML/RTF text, rejection of
overflow, excess scale, malformed values, disabled constraints and
shadow sources, and unchanged output on invalid storage or binary
content. This is native Linux Decimal data exchange, not byte-identical
Access 11 or arbitrary schema import.

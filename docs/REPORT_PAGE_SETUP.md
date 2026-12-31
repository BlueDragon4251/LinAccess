# Native report page setup

The report toolbar and preview S key open a functional Qt page-geometry dialog.
It edits a real QPageLayout: Qt standard paper sizes, positive custom dimensions
up to 5000 mm, portrait/landscape and four margins in millimeters. Invalid paper
or margins leaving no printable area are refused. Existing minimum margins are
retained; UI precision is 0.01 mm. Cancel leaves document geometry unchanged.

Accepted geometry updates the native paginated report view. Report PDF export,
the separate report preview and the print dialog copy that same document layout
into their actual QPrinter. Unsupported printer-layout transfer fails explicitly.
The one-page current-layout tools remain separate. Rendering still applies its
width, band/control and source-availability guards to the chosen printable area.

The first implementation used QPageSetupDialog, but Qt refused geometry changes
for the PDF printer used when no physical printer is installed. The application
now provides its own native Qt dialog backed by QPageLayout, without a fabricated
printer or dummy print job. It works with the actual PDF backend. Physical printer
capabilities/output remain unvalidated; the print dialog remains the user's job
selection and confirmation path.

By default settings belong to the open report session. For an existing owned
native report, **Im Berichtsentwurf speichern** explicitly stores versioned mm
geometry in its main._la_objects definition. SQL, VBA, archived original-code
fields and other keys are preserved. A conditional single-row update rejects a
concurrently changed definition and does not commit a caller's transaction.
Main-qualified queries reject TEMP catalog shadows and ambiguous report names.
The report editor reloads current stored extra properties before saving, so a
page-setup save made during nested preview is not overwritten by its older draft.

Reopening loads and validates stored geometry before rendering. Invalid settings
block report output with an explicit layout fallback; page setup can repair/save
them. A failed saved-setting load is never reported as successful default output.
Imported/unsaved reports retain session-only setup. Full Access printer properties,
original PrtMip/PrtDevMode/PrtDevNames decoding, imported design round trips,
column layouts and Windows print equivalence remain open. No source MDB is edited.

The existing report case opens setup via an actual S key event, accepts landscape
and a 25-mm left margin through real controls, and independently checks PDF
MediaBox orientation and extracted glyph x-position. Reopening exposes the saved
session values; changing orientation then cancelling retains landscape in another
actual PDF. No additional CTest target or catalog point.

The mainwindow case explicitly saves/reopens native setup, verifies unchanged
SQL/VBA and TEMP-shadow immunity, changes it in nested designer preview, and
checks a later editor save retains the newer geometry. A malformed orientation
disables report output without replacing an existing PDF, then actual dialog
repair restores it. Five balanced Open/Close effects cover these document cycles.

## Saved printer selection

Access 11 report-root `PrtDevNames` contains the Win32 ANSI DEVNAMES
device identifiers. LinAccess now classifies that saved selection:
system default or an exact named queue. It validates distinct bounded
offsets and terminated strings and refuses unknown flags, conflicting
explicit settings and malformed or ambiguous definitions. Unused bytes
after a string terminator are not interpreted as part of the name.
A named queue must match the installed queue name exactly; an absent or
ambiguous match does not fall back to the default. Unproven device-name
encoding remains unsupported.

The pinned Access 11 Kassa handoff has seven default selections and two
explicitly named BON report selections; no device names are emitted by
the test. This is target identity metadata only, not a claim that the
original driver, port, page settings, actual printing or reprint
semantics are implemented. The direct `OpenReport` normal-output path consumes the checked selection
without an added dialog. Saved Access driver/page settings remain an
explicit refusal until they can be mapped to the native printer.

References: [Access 2003 PrtDevNames](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173221(v=office.11)),
[UseDefaultPrinter](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173470(v=office.11)),
[DEVNAMES](https://learn.microsoft.com/en-us/windows/win32/api/commdlg/ns-commdlg-devnames).

### Portable parts of the Access 11 driver and page metadata

The 56-byte saved PrtMip block decodes the fourteen VBA Long values in
the order documented by the Access 2003 example, including margins in
twips, data-only, default detail size, explicit item size, column count
and spacing. Reserved numbers are retained without assigning behavior.
The checked Access 11 ANSI DEVMODE shape has a 156-byte public section
followed by a length-checked private payload. Only the public numeric
fields selected by dmFields are exposed; driver-private bytes are not
interpreted. A known standard paper code or explicitly supplied,
consistent two-dimensional physical size can establish portable media
dimensions. An unknown code with no explicit length/width cannot.

The pinned source checks decode all nine original report blocks. Seven
have a portable A4 size and default detail dimensions. The two BON
reports have explicit item sizes and named printer targets but a paper
code 141 without valid public width and length fields. Their media
dimensions remain unknown; they must not be inferred from the detail
width and margins. The direct-output legacy-settings guard remains in
place until the portable page settings and any required device-specific
mapping can be verified. No actual driver-private data, printer names,
physical jobs, or Windows output parity are claimed by these regressions.

References: [Access 2003 PrtMip](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173223(v=office.11)),
[Win32 DEVMODEA](https://learn.microsoft.com/en-us/windows/win32/api/wingdi/ns-wingdi-devmodea).

### Portable original page geometry in the report view and PDF

A report with a proven portable paper size, portrait/landscape setting,
margins and supported single-column default detail size now opens its
actual page view using those original physical dimensions. A separately
saved native report page setup still takes precedence; changing Page
Setup manually remains a deliberate override for the open view. The
existing report renderer uses that page geometry for the preview and PDF.
Nonzero row spacing, data-only, explicitly different detail dimensions,
unproved scaling or unknown media do not enter this bounded lane. Neither
a driver's private configuration nor actual original printer spool parity
is implied.

Tests capture the actual preview printer page layout, check PDF physical
page size and marker position against independent twip/millimeter/point
conversion, and recheck the original Münzliste saved margins along with
its existing report-source, footer and pagination assertions. The two
named receipt reports still have no proven physical medium. Their page
size is not inferred or silently sent to a different printer.

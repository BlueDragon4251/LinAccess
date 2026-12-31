# Native report page ranges, ordering and copies

The real report print dialog now offers page ranges bounded by the current
preview page count. The renderer accepts AllPages or an explicit valid PageRange,
clamps the last requested page to the actual report and refuses an empty range
before opening the output device. Selection/current-page modes remain disabled.
Original report page numbers and total pages are retained in selected output.

First/last page order, 1-100 copies and collation use the recorded source-page
pictures. Calculations and events are not rerun per copy. Native drivers that
support copies retain their driver copy count; otherwise LinAccess renders the
copies and temporarily disables driver duplication. PDF copies are rendered
explicitly. Multiple-copy output is bounded to10000 pages. Printer failures are
propagated through the existing document-print failure dialog.

PDF output chosen in the print dialog now uses the existing temporary-render /
QSaveFile commit path and transfers the actual chosen page layout, range, order,
copy count and collation. A failed range/render leaves a previous PDF untouched.
Symbolic-link destinations, NUL names and the current database path are refused.
The direct PDF export action still uses all source pages and the saved report
page setup. Unsupported grouped/formatting/event report contracts remain guarded.

The existing report/layout bundle verifies actual PDF page count and text order
through the real print dialog, both collation modes in reverse order, second-page
only output retaining2/2, restored current record and a failed-range prior-file
retention case. App and report/layout targets built. The existing access_2003_layouts bundle
passed1/1 in10.79s. Initial fixture failures were a missing reactivation before
the guarded print command and PDF text ligature normalization; only this existing
check was repeated after those fixture corrections. Rendering safeguards and
actual assertions remain active. No new CTest or
catalog identity and no printer hardware/Windows/original grouped-output claim.

### Programmatic PrintOut

The [Access 2003 PrintOut method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220516(v=office.11))
uses the active object and explicit range, quality, copy and collation
arguments. In the supported native report scope, PrintOut now uses the
same direct printer route as normal OpenReport. It retains the printer
selection of the current open report, refuses unavailable named queues
instead of falling back, and applies the validated default/all-pages or
selected page range, copies and collation to the actual print job. A
failed output leaves the current report open. The interactive Print
action is unchanged and still has its ordinary print dialog.

Real standard-module VBA and classic macro tests submit a selected
second page twice to a synthetic PDF target with no added dialog.
A named report test checks exact queue identity, invalid range, absent
and mismatched target refusal, two real PDF pages with the expected
source marker, and current report/record preservation on simulated
output failure. Legacy driver/page settings continue to refuse direct
output until compatible settings are proven. No real paper output,
other PrintOut object types or additional print quality modes are
claimed by this lane.

### Printer choice in the native report design

Access 2003's [UseDefaultPrinter property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173470(v=office.11))
distinguishes system-default and specifically selected printers at
design time. The existing native report Page Setup dialog now allows
that choice when saving an authored report's design. The named
selection is taken from the installed printer inventory; a previously
saved unavailable name remains distinguishable from the default.
Saving updates the captured native design revision, not a similarly
named imported report or a stale edited design.

The opened report retains its exact saved queue selection and page
geometry. Programmatic output refuses an unavailable or mismatched
named queue and a driver that cannot retain the saved geometry.
Cancellation makes no design change. A synthetic output regression
saves a named queue and custom 200 x 250 mm paper, reopens the report,
refuses a differently cased queue, and renders two real PDF pages
without a print dialog. No physical printing or conversion of imported
legacy driver/paper settings is claimed; those guards remain intact.

### Explicit imported report detail size

The original Access 2003 [DefaultSize property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195836(v=office.11))
selects the design detail size or the explicit printed ItemSizeWidth
and ItemSizeHeight. In the fixed single-column, same-width scope,
LinAccess now uses the saved explicit detail height for pagination
without altering the original design coordinates or current data.
Portable page dimensions still come only from supported DEVMODE
media; a named driver's unknown media code is not inferred.

The regression renders real data in three details at explicit 2-inch
increments, verifies the PDF text positions against the ordinary
design-height output, and refuses item bounds that would clip a
visible control or an unproven different item width. Dynamic detail
events, growth/shrink and multi-column layouts are outside this scope.
No direct legacy output is enabled by this change. Original BON
paper/driver settings and missing report source data remain separate.

### Explicit local page setup for an imported report

A portable imported layout and its original printer metadata are retained
separately. When the report's physical item geometry is supported, the
ordinary Page Setup dialog can save an explicitly selected native default
or named printer and paper geometry for that imported design. An unknown
legacy media code starts with no selected paper format; it does not become
A4 or an inferred receipt roll. The original source remains unchanged.

The local preference is scoped to the exact report name, original MDB
SHA-256, layout SHA-256 and code SHA-256. A changed or ambiguous source,
missing provenance or a same-named native design cannot inherit it.
Saving also checks the previous preference revision. Only a fixed
single-column, non-data-only layout at its original scale qualifies;
explicit detail dimensions must meet the existing item bounds. Grouping,
binding, event, pagination and other output checks are independent and
are not bypassed by selecting a printer.

A synthetic unknown-media report was configured with a real Page Setup
dialog and custom 85 x 150 mm paper. Cancel left the design unchanged.
After reopen, the exact chosen named queue emitted a one-page test PDF
with both source markers, while a differently cased queue and a changed
source revision refused direct output. No actual paper was printed.
A read-only check of the exact nine original Kassa report artifacts
established eight eligible source geometries, including
`Druck ltzte Re Bon`; the other BON has visible controls outside its saved
item height and remains guarded. No actual original receipt output has
been established. Missing lookup tables and incomplete group evidence
remain separate original-source dependencies.

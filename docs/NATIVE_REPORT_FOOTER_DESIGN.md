# Native owned report footer calculation

The owned-report editor now saves an optional calculated report footer and its
ForceNewPage choice in the existing main._la_objects definition:
footer_expression (a single-line expression beginning with =) and
footer_force_new_page (integer 0..3). Invalid property types/ranges, embedded
control characters and a nonzero break without a footer expression are refused.
The existing report definition, VBA, SQL and separately saved page geometry are
preserved by the editor's current-definition merge.

The native layout generator emits an actual FormFooter with a calculated textbox
using a collision-safe name based on native_report_summary. Loaded SQL records,
report aggregates, runtime validation and section pagination execute through the
normal native report host. Footer output is fixed height; this is not a general
report designer, grouping/CanShrink/CanGrow footer implementation or original MDB
round trip. Full Access expression/error/page-break oracle equivalence remains
open. An empty expression with break zero preserves the previous no-footer layout.

An existing real main-window flow saves a report using Sum([id]) over three SQL
records, opens it through the object explorer, observes native Value=6 and two
actual preview pages with a break before the footer, exports PDF, then reopens the
editor and checks that both properties persisted. Previous report SQL/VBA/page
settings and event-lifetime cases still run. No new CTest target or catalog item.

## Typed aggregate display formats

Owned report and group footer controls can retain an explicit Format for a
proven, unambiguous direct-field aggregate. Count(*) and Count([field]) produce
numeric counts; the latter omits Null observations. Sum, Min/Max and First/Last
retain the existing supported native result types. Avg, Var/VarP and StDev/StDevP
accept native Number inputs here; Currency and exact Decimal statistics remain
outside this runtime scope. Date extrema and supported scalar First/Last
formats use their actual value type. The cumulative group footer remains
strictly restricted to the existing proven numeric Sum([field]) path. Missing
or ambiguous output columns and unsupported aggregate/input combinations are
refused; arbitrary compound expression type inference is not claimed.

This extends the stored form of the existing Access report textbox Format
property, rather than changing the arithmetic or the source query. See the
[Access 2003 Format property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195902(v=office.11)).
The actual report designer regression authors grouped Currency Max and a report
Count([note]), saves, reopens and exports their PDF. The report-event suite
checks nullable real source rows, formatted counts, average, sample/population
statistics, exact Currency, ordered selectors, dates, text and Boolean output.
A separate exact Decimal source verifies Min/Last at 26 decimal places. This
is not an Access 11.0 render or aggregate coercion oracle.

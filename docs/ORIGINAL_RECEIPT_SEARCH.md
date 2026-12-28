# Original Kassa receipt-search form and larger native ListBox results

The original `frm_mehrereKriterienReDruck` form, not a reconstructed form,
uses an ordinary Table/Query ListBox. Its unchanged DataSearch procedure
sets RowSource from `qryRechnungenSearchPrint` and then ColumnCount and
ColumnWidths. The original imported source has 14,363 matching physical
detail tuples before grouping; the query groups equal detail tuples, leaving
14,131 results. The former 10,000-row cap prevented the complete initial
list from loading.

The native table/query ListBox now accepts up to 65,534 data rows, subject to
a separate 500,000-cell bound based on the greater of source and visible
column counts. It refuses above either limit without truncating, replacing
an existing model or silently changing source metadata. These are bounded
native resource limits, not a claim about the exact historical Access
maximum. ComboBox, Field List, Value List and custom callback limits remain
unchanged. The existing typed row values, hidden column data and header-aware
ListCount are preserved. The synthetic native test verifies 15,000 data rows,
last-row ItemData, refusal of a 65,535-row candidate and a 600,000-cell
ColumnCount candidate, including the previous live model and original source.

A focused test imports the six genuine Jet 4 tables required by the original
search and selected-receipt queries into a new disposable project. All original source bytes are verified
against the exported manifest. It runs the original form's actual Form_Open
and DataSearch code, obtains 14,131 visible data rows plus the header, matches
an independently counted physical grouped SQL join (including the proven
unique-address dependency), verifies the original four columns and widths,
both print-choice visibility states through unchanged Form_Current, and a
real keyboard edit of Feld3 followed by focus transfer to Feld4. Its original
AfterUpdate handler runs the search and returns one matching receipt row,
matching the separate physical grouped count. No original data is modified,
no missing button, row or query is invented and no receipt is printed.
The actual focus test completes with zero dialogs. The existing full original
Kassa corpus invokes the same check after its normal full import; the
additional `--receipt-search-only` developer mode runs only this exact
subset for rapid diagnosis without removing any normal CTest coverage.

Archived Access 2003 reference:
[ListCount](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196327(v=office.11))
and [ItemData](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196159(v=office.11)).
Original receipt print output, exact Access 11.0 filtering/locale comparison,
and remaining original workflow dependencies are separate acceptance work.

The actual original search test also selects a genuine returned receipt row
through the visible ListBox. The original Feld1 AfterUpdate adds a second
criterion with independently verified zero matches. A successful requery
that excludes the selected key now clears an unbound single-select list's
Value to Null; it cannot expose the old receipt number to a later original
open/print handler. Clearing the criterion through the original keyboard
edit and AfterUpdate restores the prior search results without implicitly
restoring the previous selection. A separate native bound/unbound test
verifies the corresponding bound list keeps its stored field value and
never makes the record dirty merely because the available choices change.

The archived Access 2003 [Value](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173476(v=office.11))
property associates list Value with the selected bound-column item. Exact
Windows selection retention for every source type remains to be compared.

The actual original DataSearch makes three consecutive property assignments.
The loaded query-backed ListBox now changes ColumnCount, ColumnWidths and
ColumnHeads in presentation only, retaining the actual typed cached result
instead of reevaluating the source. The existing matching-source execution
journal verifies exactly one initial query execution for the unchanged
original form; prior native setters all reloaded. The genuine search and
no-match/selection-reset tests still pass. This is measured query count,
not a wall-clock benchmark.

The focused original test now also imports the genuine `tblPersonal` and
saved `qryReNrSearchPrint` source. The actual hidden calculated ReNr control
uses the selected ListBox column. With a real selected receipt, the unchanged
saved query returns one row, agreeing with the independent physical join;
the genuine `DruckBonReSearch` report's Open and Activate handlers complete,
and fourteen read-only bound cells match the selected source row, including
the receipt identifier and exact Currency amount. No invoice or session is
created by this check. Output remains explicitly refused because the original
report export lacks required grouping metadata (including GroupInterval).
The PDF path now reports that missing metadata before output, as does the
native print preflight/render path; the test verifies no PDF is created.
This is evidence of original receipt selection and data binding, not successful
original printing or complete original workflow execution.

When a successful list requery loses the previous unbound selection, cached
calculated control values are invalidated and initialized ordinary forms
refresh their calculated controls without a synthetic data-change event.
The genuine hidden ReNr becomes Null and the original saved receipt query
returns no rows on the no-match criterion; clearing the criterion does not
implicitly reselect the old invoice. All original source hashes remain fixed.

## Original A4 selection and normal-output action

The focused existing actual Kassa fixture now also includes the genuine
qryReAuswahl query, Druck A4 Auswahl report and Report_Druck A4 Auswahl
module, with their original Bridge SHA-256 checks. No report metadata,
query, VBA or original database rows are changed.

The A4 path uses its own original INNER JOIN query and direct reference to
the selected list row, rather than the BON receipt query. The test selects
a real invoice from the qualifying physical intersection, preferentially a
non-4 booking so the genuine Report_Activate conditional branch is exercised.
The existing actual Feld3 input and list selection are used. An independent
physical grouped count and exact Currency tick total match the original
query result (one observed record), and all selected rows carry the same
invoice identity. The actual original A4 preview binds 23 cells; its
Report_Activate completes and hides the two intended total controls. The
original control containing spaces is addressed by its real VBA-generated
underscore name, not a synthetic control.

The actual SF_ReNrSearchPrintout2 button invokes DoCmd.OpenReport
"Druck A4 Auswahl", acNormal. Both a selected invoice and a genuine
independently proven no-match result execute the original A4 source once
(including the named-query wrapper observation). The original handler has
no error trap; its actual native event returns 3251 for the missing group
properties and the form status displays the GroupInterval diagnostic.
Unlike the BON handler, it does not open a MsgBox. No printer dialog or
print occurs, no disposable PDF is created, and invoice header/detail
counts stay unchanged. The empty selection remains empty.

The final focused original six-table MDB/Bridge test passed on the local
Release build; its BON baseline still displays the original 14,131 grouped
rows and passes positive/no-match reprint paths. All four original MDB/
Bridge archive checksums match. The full existing CI matrix will exercise
this fixture as part of the existing corpus. This is native execution and
binding evidence for the original A4 path, not successful A4 output:
the same absent group metadata still prevents accurate receipt rendering.
F085/F087/F098/F129 and independent Access 11.0 output comparison remain
open. No fixture, CTest or catalogue count is changed.

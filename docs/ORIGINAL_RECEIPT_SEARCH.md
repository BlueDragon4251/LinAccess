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

A focused test imports the five genuine Jet 4 tables required by the original
query into a new disposable project. All original source bytes are verified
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

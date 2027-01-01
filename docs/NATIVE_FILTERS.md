# Native form/report filtering

Filter and FilterOn are real document properties, reachable through Me and the
Forms/Reports object wrappers. The native filter editor and toggle use the same
controller. SaveAsText Filter/FilterOnLoad values are retained and applied when
opening a source with a nonempty saved filter. An empty saved expression does
not activate filtering.

Direct table sources filter actual SQLite records while retaining row identity,
typed field conversion and editability. Query sources remain read-only and the
filter is applied to their result. Named ranked TOP views retain their original
TOP result before filtering; a proven stable inline TOP 1 boundary also works.
General inline ranked TOP filtering is explicitly unsupported (3251).

Conditions use the shared Jet compiler: the regressions cover numeric predicates,
Is Null, date literals and ANSI-89 LIKE. Simple calculated record aggregates use
the filtered loaded rows. DSum/DCount retain their separate domain semantics.
Pending edits save through normal validation before a filter change; cancellation
returns 2501 and preserves the edits. Invalid filters restore the previous filter
state, selected record and available data. Disabling a broken saved filter can
restore the source. Syntax/incomplete-input failures report 3075.

Me.Requery and DoCmd.Requery reload actual data and dispatch bound Current after
successful refresh. An unbound form has no record source to requery, so that path
refreshes its layout/calculations without manufacturing another Current. This
distinction prevents the original unbound Kassa Current handler's two Requery
calls from recursively triggering itself. Native explicit SetFocus is also
recognized on Me. Full focus-specific DoCmd target selection remains incomplete.

## Evidence and limits

Native VBA/Qt tests check real record changes after Requery, event records,
filtered sums, UI controls, save cancellation, invalid-filter recovery, readonly
queries, saved/empty/broken filters and TOP result ordering. A hash-checked original
Kassa form additionally filters the actual imported table, compares twelve bound
textbox values with independent source records, then restores its full dataset.
That original-form check measures layout/data binding with CodeBehind absent;
VBA dispatch is tested separately and original startup procedures retain their
own unchanged-module regression. Original MDB/Bridge fixtures are not modified.

This is not full Access filtering/event equivalence. Sorting, advanced query
provenance/qualified criteria, implicit parameters, every criteria function,
all focus/reentrant/nested event sequences, report NoData/requery ordering and
persisting runtime filter changes through the designer remain open. There is
no Microsoft Access UI/event/result oracle. Existing row/budget limits still
apply; this package does not establish complete Kassa workflows.


Native ApplyFilter/ShowAllRecords and actual datasheet filter dialogs now share
the checked document controller. See [DATASHEET_FILTER_RUNTIME.md](DATASHEET_FILTER_RUNTIME.md).
Existing mainwindow_documents8.62s and access_2003_layouts11.77s pass; saved named
filters, complete events/locale/persistence and the Access oracle remain open.

## Native design-time start filter and sort

The native form and report designer's **Startfilter und Sortierung** dialog
stores the filter expression and sort fields with independent on-load flags.
The dialog validates the chosen source schema using existing prepare-only
query adapters; invalid criteria do not close the editor or mutate stored
objects. Active settings cannot be empty, and an unbound or parameterized
source is refused for this bounded feature. Native stored layouts emit Filter,
FilterOnLoad, OrderBy and OrderByOnLoad. Saved criteria are applied on each new
open; changing them at runtime does not overwrite the saved design. Inactive
criteria are preserved for later activation. Form design Undo/Redo includes
these settings.

The actual authored-project GUI test verifies invalid sort refusal, a bound
form filtered and sorted to its first matching row, runtime changes and fresh
reopen restoring saved flags, and a real filtered/sorted report counting two
matching rows. Original data is unchanged after scratch objects are removed.
Local mainwindow_documents (27.82 s), access_2003_layouts (22.98 s), and an
independent persisted-project check passed. Full Access 2003 property/event
parity, advanced parameterized filtering and arbitrary saved criteria remain
open.

## Access 2003 opening behavior and named ApplyFilter

Access 11's [Filter property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195885(v=office.11))
loads saved form criteria without applying them automatically. Its
[FilterOn property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195884(v=office.11))
documents explicit activation through an opening event. The separate
[OrderByOn property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173174(v=office.11))
can apply the saved sort on open. The existing LinAccess-native designer
startup filter is an explicit native convenience, not an Access 2003
saved Filter behavior. No filter activation is inferred from imported
Filter text alone. Actual form tests verify three initially visible rows
with the saved sort active, then `Form_Open` ApplyFilter, Load and
Current in order with the one filtered record.

The Access 2003 [DoCmd.ApplyFilter](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212248(v=office.11))
FilterName argument now accepts a scoped existing saved SELECT query for
a direct form's same physical keyed table. The original source must be
a complete `SELECT *` or qualified `table.*` projection with a WHERE,
without original sorting, aliases, joins, parameters or actions. The
raw Jet predicate is recovered by the existing tokenizer; only proven
physical field qualifiers are removed, and the original and rebuilt
compiled predicates must match. Date literals retain their Jet meaning.
WhereCondition, when supplied, is combined as a parenthesized AND with
the named condition. The checked named source and target are verified
again after record saving, before the filter is applied.

Actual form VBA uses a saved imported query during OnOpen and a native
DAO QueryDef through named-only and combined calls. The tested date
predicate, qualifiers and independent sort retain the real rows.
Partial, sorted, unrelated, action and missing named sources refuse
without changing the active filter. Real BeforeUpdate changing the
named QueryDef refuses the stale filter with error 3420 after the
approved record save, preserving the previous filter. Direct physical table datasheets now share this checked path (see
[DATASHEET_FILTER_RUNTIME.md](DATASHEET_FILTER_RUNTIME.md)). Named filters
on broader query datasheets and unsupported query-form source shapes, and broader saved-query
grammar remain separate; no Access 11 oracle claim.

## Named filters in the actual report Open event

A direct physical keyed table report, or a complete unaliased unsorted inline
SELECT from such a table, also accepts the checked FilterName
predicate during its actual bound Report_Open, with optional WhereCondition.
Because reports load records after Open, the controller retains the exact
saved-query SQL, physical source, recovered raw predicate and schema
generation until the final record-source load. The source and query are
reconfirmed after Open and any manual parameter validation. If Open changes
the table or saved query after the named filter was selected, the report
refuses the stale selection. An explicit replacement predicate supersedes
the pending named filter; toggling identical filter text off and on does
not remove the proof. Report_Open cancellation and NoData remain distinct
from successful output, and a rejected opening does not overwrite prior
output. This is limited to direct physical sources and does not implement
arbitrary report query projections or ApplyFilter outside the actual Open
event.

The native report regression uses a saved imported qualifier and native
DAO QueryDef with Jet date criteria, named-only and combined calls, actual
PDF text, a real cancelled NoData event, a changed source and changed
QueryDef, and explicit replacement after source change. No Windows Access
11 output equivalence is inferred. Caller-supplied OpenReport FilterName now
uses the checked opening proof; see [OPEN_REPORT_RUNTIME.md](OPEN_REPORT_RUNTIME.md).
Caller-supplied OpenForm FilterName for direct keyed physical forms now uses
the same opening proof, with its earlier record-load boundary. See
[OPEN_FORM_RUNTIME.md](OPEN_FORM_RUNTIME.md).

## Named filters on complete native query forms

An explicitly authored native query-edit form can use ApplyFilter
FilterName on the verified full unaliased physical projection of its
original saved or inline selection. The original query's WHERE/order
are retained; the named predicate intersects its selected records rather
than switching the RecordSource. Parameterized, partial, aliased,
linked or arbitrary read-only result sources still refuse this bounded
path. The live form's actual loaded original SQL, table, schema and
field mapping are checked, including after normal pending-record saving.
A changed named filter or original query must not replace the previous
selection. Accepted unrelated record edits are not silently undone.

Caller-supplied OpenForm FilterName now uses the same physical proof
for complete native query forms. The exact original saved SQL (not just
its name) is retained until successful Form_Open and reconfirmed before
source load and after the opening event. An original unfiltered complete
query with full write permissions can also open in the filtered
DataEntry mode: the independent native entry-start and session membership
proofs remain mandatory. Existing base query predicates prohibit this
entry mode. Actual native Qt/DAO tests verify original WHERE and sort,
named criteria with hidden rows, a changed named query during
BeforeUpdate, approved physical edit, stale original saved query,
caller OpenForm and Form_Open source change, and live query DataEntry
AddNew/rollback. This does not claim complete Access 11 parity.

## Form AllowFilters

The Access 2003 form property defaults to True and is read/write at runtime.
An imported False disables both native user filter controls and prevents delayed
editor signals from applying an uncommitted predicate. Changing the policy does
not remove an existing filter or modify records. VBA Filter/FilterOn,
ApplyFilter, ShowAllRecords and saved opening filters continue to work under the
existing source and linked-form restrictions. This is the documented Access 2003
distinction; it is not an access-control permission.
Reference: https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223293(v=office.11).
The native editor and actual applied rowset are checked together; full Access
filter-menu, filter events, and native design authoring remain separate.

Native form design can also save AllowFilters=False. The custom setting uses
canonical form-options version 8 with the existing window/navigation settings
and one explicit false Boolean. Versions 1–7 retain the default True, and
restoring True serializes the same previous canonical version rather than
upgrading untouched forms. Older LinAccess builds do not understand metadata
version 8; use the corresponding newer build for forms saved with this option.
The actual designer checkbox, restoring defaults, saved layout and reopened
native form are exercised; the existing VBA filter path remains available.

## Selection filter in form datasheets

The Records menu now routes selection filtering, applying a saved runtime
criteria string again, and removing an active filter to the same checked
form Filter/FilterOn controller. The Access 2003 commands (208, 93 and 144)
use the actual active form datasheet, including a focused supported read-only
embedded sheet. The bounded lane works with one whole, visible bound text
control in navigation mode on clean event-free forms, without a separate
active sort. It constructs equality or Is Null from actual source field
names and stored values, not the displayed caption or number formatting.
Text escapes literal apostrophes. Exact Currency ticks use an explicit
CCur from their exact decimal text, not an untyped fractional SQL literal;
integral values remain integral. Active criteria combine with AND; removing
a filter retains its property for reapplication. The original OnFilter and
OnApplyFilter bindings are retained so the bounded command cannot silently
skip them. No source rows are rewritten.

The Access 2003 [RunCommand reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221579(v=office.11)),
[Filter event reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211380(v=office.11))
and [FilterOn reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195884(v=office.11))
describe the commands and filter criteria. Partial text/range selection,
editable-query projections and the complete event/persistence oracle
remain open.

Whole-field selection and excluding selection now share the checked typed
predicate construction used by physical table and read-only query views
(see [DATASHEET_FILTER_RUNTIME.md](DATASHEET_FILTER_RUNTIME.md)). Actual
original journal tests verify both the Null and exact Currency exclusion
counts without touching the parent or physical rows. Date, Boolean, Decimal,
legacy Currency and finite roundtrip numeric representations remain typed.

## Combined clean form filter and sort

Selection filters can now be applied while a supported direct or read-only
form datasheet is sorted. Sorted read-only results re-prove the selected
single physical key even when already filtered. Equality retains the
selected physical row, and exclusion may remove it. Remove Filter/Sort
clears both active flags in one controlled reload; Apply Filter/Sort
restores the previously active pair of retained criteria. Reapply can
exclude the then-current row. Failed reloads restore the prior overlay and
known selected identity. The actual original journal and native authored
form exercises compare the complete result and selected key.

Direct physical-form DoCmd.ApplyFilter now validates the predicate with
the actual proven typed fields before the existing save boundary. An
untyped preflight no longer rejects otherwise valid Decimal criteria in
that specific context. Other named/query/report contexts and the full
Access event/reference sequence are not expanded by this change.

## Ordinary Form View whole-field filter commands

Access 2003's [Filter property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195885(v=office.11)) documents the Records menu in both Form and Datasheet View. A clean single-record direct physical form now supports the same whole-field selection, exclusion, remove and reapply commands through its actually focused bound TextBox, including when a saved datasheet form is opened explicitly in Form View. Exact physical values, not the formatted display, determine the checked predicate. Combined active filter/sort removal and reapply use the same atomic overlay controller. A stale focus is refused; partial text selection is not treated as whole-field equality. Actual authored menu and typed physical form tests check row identity, the recordset count, and unchanged physical rows. Unbound command-button Click bindings (including the native New/Save buttons) are not invoked by these field commands; other bound callbacks stay outside this scope. Masked input, continuous forms, query forms, dirty edits and the full event sequence are not expanded.

Related ordinary Form View Records menu commands now use the same validated active bound TextBox context: sorting the physical field, first/previous/next/last, New Record, Save Record and Delete Record. These commands delegate to the existing native record controller and its normal validation and deletion warning; no extra prompt is introduced. An actual native authored form opened in Form View verifies physical row identity across sorting/navigation, an unsaved draft, generated key after Save, normal confirmation and deletion, disabled permissions, and unchanged original rows after deleting the disposable new record. The clean-only filter scope is unchanged.

Ordinary Form View **Edit → Find, Find Next and Replace** now use the same validated active field and document as their existing keyboard/VBA commands. The exact selected text and bound field are passed to the existing modeless dialogs even when a menu owns focus; a stale focus cannot direct the search or write to another editor. Replace remains limited to proven writable unformatted plain-text fields. The actual native authored normal-form test verifies initial selected text and field, repeat search through different records, permission refusal, and a real replacement in a disposable newly saved physical row. The subsequent existing delete removes the disposable row and confirms that the two original rows are unchanged.

The ordinary Form View Find/Replace menu now also permits the existing eventful direct-table controller. It rechecks the exact editor, active document, physical source, field, record identity and schema after committing the current control before opening a dialog, so a callback cannot silently retarget the menu operation. The original keyboard/VBA event tests are retained. The same event-bound source opened through the project's real menu verifies Dirty → Change → BeforeUpdate → AfterUpdate on a persisted replacement, failure of a constrained write with its dirty buffer intact, and Undo restoring the physical value. Eventful selection filters, sorting and general record-menu callbacks are not widened by this change.

The ordinary Form View Records menu's navigation, New, Save and Delete commands now also delegate to the existing eventful direct-form lifecycle. Native menu navigation saves the actual dirty current record and dispatches its control events; the explicit Save takes the same route. A native authored deletion test preserves both cancellable Delete and BeforeDelConfirm callbacks and the corresponding AfterDelConfirm status on cancellation/success. No extra confirmation is added, and the original rows are unchanged after the disposable record is deleted. Selection filter and sort event behavior are not expanded here.

For ordinary direct Form View, clean user selection/exclusion and apply/remove commands now also admit other bound form callbacks when **OnApplyFilter is absent**. The Access 2003 [Filter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211380(v=office.11)) belongs to opening a filter window, rather than a whole-field selection; the separate [ApplyFilter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211230(v=office.11)) belongs to the user apply/remove actions. A real direct form with OnCurrent and OnFilter verifies that each successful reload dispatches Current, does not open a filter window or dispatch Filter, retains the combined sort/physical key and leaves rows unchanged. Direct VBA ApplyFilter and ShowAllRecords continue to reload without the user ApplyFilter event as documented.

For a clean direct normal Form View with a concrete VBA OnApplyFilter procedure, user whole-field selection/exclusion, apply and remove now dispatch that event before reloading. The proposed Filter text is visible to the callback, assignment can replace that pending text, and cancellation leaves the prior displayed records and overlay intact. The tested named constants are `acApplyFilter` (1) and `acShowAllRecords` (0). The synthetic actual form test verifies these values, Cancel and CancelEvent, modification of the pending criterion, exact row results and the direct DoCmd non-event path. The current bounded scope does not support macros, nested application of FilterOn/DoCmd or sort changes inside the callback, or claim Access 11 oracle parity of retained cancelled criteria and any additional callback sequence.

The native form designer now exposes OnApplyFilter in its event selector for VBA event procedures. Automatic `Form_ApplyFilter` discovery and explicit `[Event Procedure]` are serialized into the real stored layout; explicit no-binding suppresses automatic discovery. Macro/function bindings stay refused in this scoped runtime. The actual designer create/reopen/edit test verifies an automatically discoverable procedure, explicit binding and cancellation/application on real rows, then explicitly disables the binding and confirms the same form filters without invoking it.

Direct physical Form Datasheet View can now render a proven column projection with only the Form_Current, Form_Filter and Form_ApplyFilter procedure bindings (ordinary control-column restrictions still apply). Clean user filter commands use the same pending ApplyFilter proposal and exact physical source/selected-grid-cell proof; cancellation, adjusted criteria, remove/reapply and the direct DoCmd non-event path are shared with Form View. A direct read-only datasheet tests Current without Filter-window callbacks. The actual native authored form is also explicitly reopened in Datasheet View and tested against the same VBA callback. A declared ApplyFilter binding without an actual procedure stays unavailable rather than bypassing the callback. Unrelated form/control events, linked/query contexts, and eventful live view switches remain outside this extension.

A bound user ApplyFilter procedure now also participates in the existing combined Filter/Sort commands for these proven direct forms. It sees the proposed Filter before applying a selection while sorted; user Remove clears both active flags in one reload after the callback, and Apply restores the retained active pair. Cancelling leaves the displayed records and original active flags unchanged. For sort-only reapply, changing an otherwise inactive Filter in the callback is deliberately outside this scoped implementation (its activation semantics still need reference evidence); other nested filter/sort changes remain unsupported. Actual normal and authored Datasheet View tests verify the combined pair and selected physical identity, including cancellation and the sort-only retained mask.

For proven direct normal Form View text controls with unchanged, unmasked text identical to the stored value, a partial selection now creates a Jet `LIKE` prefix pattern when it starts at position zero, or a contains pattern otherwise (including a selection ending at the last character). Exclusion uses `NOT LIKE`; a bound ApplyFilter procedure can inspect or cancel the pending criterion. This follows the original [Access 2003 MDB help](https://documentation.help/MS-Office-Access-2003/acdecDecideMethodUseFilterRecordsS.htm). The scoped implementation declines selected wildcard metacharacters, formatted non-text types, and ambiguous display values; grid edit selections are not yet extended. Actual tests exercise prefix, interior/suffix, case-insensitive results, exclusion and cancellation without modifying stored rows.

The bounded native Access 2003 [Application.BuildCriteria method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221155(v=office.11)) now builds executable Jet predicates for text values/Jet wildcard patterns, Boolean equality, byte/integer/long comparisons, exact Currency comparisons, ISO or proven regional numeric dates, Null tests, and bounded same-field numeric/date/Boolean AND/OR expressions. Actual standard-module and form VBA tests exercise qualified/unqualified calls, named arguments, real typed result sets and rejection of raw composite SQL. The returned string is a semantically equivalent scoped Jet predicate (not a claim of exact Access 11 string serialization). Arbitrary expressions, text Boolean-expression grammar, unproven date formats and unsupported field types remain unavailable.
The bound-form witness also exposed and fixes direct `Me.RecordsetClone` being mistaken for a control in chained VBA expressions. The actual clone is now retained for `Set` and member access, as documented by the [Access 2003 property reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173229(v=office.11)). This does not change clone navigation or claim untested Access record-count fetch timing.

The clean direct normal Form View bound-field shortcut menu now provides the Access 2003 **Filter For** input (plus the selection/exclusion/remove actions). Enter applies a checked typed BuildCriteria predicate and closes the menu; Tab applies it and keeps the entry available to add further criteria. The action uses the actual focused field/source identity and original overlay controller; with OnApplyFilter it exposes the pending expression and respects cancellation. No separate write or confirmation is added. Only supported typed direct fields are enabled; arbitrary expressions, masked/draft/linked/query contexts and grid editor shortcut behavior are not inferred. This implements the bounded behavior described in the original [Access 2003 MDB help](https://documentation.help/MS-Office-Access-2003/acdecDecideMethodUseFilterRecordsS.htm) and [ApplyFilter reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211230(v=office.11)).
The same scoped Filter For context input is also available on the current proven bound cell in a direct physical Form Datasheet View, outside transient cell editing or multi-selection. It preserves the exact selected grid column after reload, verifies the captured field/row/source before accepting the entry, and uses the same user ApplyFilter procedure path. Actual bound text popup and native authored exact Currency grid popup tests include cancellation, Tab/Enter, stale-cell refusal and unchanged physical data. No linked/query or arbitrary grid context is widened.

The bounded native **Filter By Form** command (Records → Filter, `acCmdFilterByForm`) opens a separate criteria view arranged from the actual original normal form control positions. Supported visible unmasked direct bound fields are blank on the initial view; Look For and dynamically added Or tabs combine terms with AND and alternatives with OR using the typed BuildCriteria path. The exact native criteria are retained for re-opening/editing if the physical source and saved Filter are unchanged. Applying changes only the overlay; closing this initial implementation leaves the previous overlay untouched. A form with a blank or previously native-generated filter is admitted; a bound Filter procedure can explicitly clear a prior unparsed filter before opening. Arbitrary imported criteria reconstruction, lookup lists, linked/query versions and full Access UI parity remain open. Actual native form tests verify layout position differences, compound text/Currency predicates, re-open/edit, close without apply, named command path and unchanged physical records.
The native Filter By Form view now invokes a concrete `OnFilter` procedure with `acFilterByForm` (0) before opening, respects cancellation, and copies a callback-disabled field as disabled rather than allowing criteria for it. A callback can clear previous criteria; unparsed nonempty defaults are not silently replaced. Actual user Apply and Close invoke the separate `OnApplyFilter` procedure with the pending typed criteria (`acApplyFilter` 1, empty apply 0, `acCloseFilterWindow` 2). Closing does not reload or change the prior active overlay in this bounded lane; exact Access 11 persistence of newly edited-but-unapplied criteria and nested callback actions are not claimed. `OnFilter` can be authored with an explicit or automatic VBA event binding (macro/function bindings remain outside this scope). Actual tests cover cancelled open/application, disabled field, restored field, user-close callback and unchanged physical rows. See Access 2003 [Filter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211380(v=office.11)) and [ApplyFilter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211230(v=office.11)); the close-window enum value is also present in Microsoft's [constants enumeration](https://github.com/OfficeDev/VBA-content/blob/master/VBA/Access-VBA/articles/constants-enumeration-access.md).
The native Filter By Form view also works in a proven direct physical Form Datasheet View: it uses the visible selected datasheet's actual column order, captions and widths, with a blank criterion row for each Look For/Or tab, rather than a separate generic field list. The same field/type and clean-source checks, saved native criteria and user Filter/ApplyFilter events apply. A real native designer test now stores both Filter and ApplyFilter procedure bindings, verifies automatic discovery, then runs the actual authored datasheet window with prior criteria cleared by Form_Filter, its original column geometry, applied records and retained selected column.
The same geometry-preserving typed criteria view is shared with native physical table datasheets via the Records → Filter command and VBA `RunCommand acCmdFilterByForm`. A current clean physical source with unchanged generation/schema is required; the actual displayed table columns and types supply the blank Look For/Or rows. Reopening retains exact native-created criteria; arbitrary unrelated prior filters remain refused. The table path invokes its existing typed overlay controller without inventing form VBA events. The actual native table tests exercise Currency and Boolean AND plus an alternative physical ID, saved criteria editing, close without apply, VBA command route, non-native prior filter refusal and unchanged original rows. Writable saved-query Filter By Form windows require separate proofs and are not broadened here.
The actual native physical table datasheet shortcut menu now provides Filter For input and the selection/exclusion/remove actions alongside its existing editing menu. It shares the Access-style Enter/Tab control with forms, builds a typed criterion for the exact captured field, and revalidates the active page/model, selected persistent cell, stored row values and database/schema generation before applying. Tab retains the input for another criterion with the newly confirmed selected cell; Enter closes. The actual physical table test exercises consecutive exact Currency criteria, column retention, stale-cell refusal and unchanged rows. Transient grid text selection remains outside this extension.
The shared Filter By Form surface also supports a genuinely read-only saved query whose unchanged SQL is a proven unparameterized, unaliased physical single-table projection. It uses actual result column order and widths, physical field types rather than inferred result display types, and the query-result filtering controller (not a writable table substitution). The saved native criteria retain the exact query, base table, source schema and generation; these are reconfirmed after the window. A native read-only partial projection test applies exact date/integer AND and Null alternatives, reopens/edits through VBA, declines unsupported Decimal criteria fields and verifies the unchanged underlying physical data. Joined/parameterized/aliased and writable query contexts are not widened.
The read-only query result shortcut menu also offers Filter For input and the native selection/exclusion/remove actions for the same proven unaliased physical saved-query projection. Tab confirms the *new* query result model, persistent cell and physical source before accepting another typed criterion; it does not reuse an invalid old query model/index. The actual readonly result test exercises consecutive integer criteria through real context-menu focus, new model replacement, retained column, stale-field refusal and the unchanged base table. Results outside this projection proof retain the copy menu without a speculative Filter For input.
The native Filter By Form command also accepts an actual editable saved single-table query with a complete unaliased physical projection. It retains the original saved SQL and compiled base predicate, checks the writable model's physical fields, types and schema generation, and uses the physical typed criteria compiler rather than comparing raw formatted Currency values. The native test checks the actual editable result, exact typed filter, original base WHERE when clearing the overlay, saved criteria and cancellation, and refusal if the saved query changes while the criteria window is open. Projected/aliased query edits, editable-query shortcut menu changes and query sorting changes are not broadened here.
The same proven editable saved-query result now supports native Filter For and selection/exclusion criteria. The real writable grid retains its model, exact physical source and original WHERE, reconfirms the saved query and schema before a shortcut-menu input, and keeps or closes the input on Tab/Enter. Tests exercise Currency criteria, stale field refusal, selection/exclusion, unchanged base rows, and clearing the overlay through ShowAllRecords without widening the editable query's sort-removal semantics.
The native table Records → Filter → Advanced Filter/Sort command (VBA RunCommand 99) provides a bounded Field/Sort/Criteria/Or design grid. It compiles typed criteria as conjunctions within each row and alternatives between rows, and initially applied a single physical sort key with the existing atomic filter/sort controller. Reopening retains native-authored grid entries and sort, cancellation leaves the live data untouched, and removing/reapplying restores the proven filter/sort pair. The actual GUI test exercises Currency and Boolean AND plus an alternative physical ID, descending order, initially bounded sort-key behavior, menu and VBA routes, reopening and unchanged rows. Arbitrary pre-existing predicate reconstruction, computed grid expressions, and form/query Advanced Filter/Sort events remain outside this table scope. See the [Access 2003 Filter event reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211380(v=office.11)), [Microsoft's filter design grid description](https://support.microsoft.com/en-us/access/apply-a-filter-to-view-select-records-in-an-access-database), and [sort design grid description](https://support.microsoft.com/en-us/access/save-a-sort-order-with-a-table-query-form-or-report).
The table advanced-sort grid now supports distinct multiple physical sort keys in left-to-right design-grid order. All keys are validated before the atomic reload; a failed reload restores the entire prior ordering, and removing/reapplying restores all keys rather than only the first. The model keeps its native table ordering separate from query source ORDER BY. A second real table fixture has tied values and verifies actual ascending/descending two-field order, reopening, cancellation, combined filter, remove/reapply, and replacement by a normal single-field sort. Duplicate sort fields are refused. This does not widen editable/read-only query sort semantics.
The shared advanced design grid and RunCommand acCmdAdvancedFilterSort now also have a bounded lane for direct physical normal Form View and Form Datasheet View without Filter/ApplyFilter bindings. The grid uses verified source fields, including physical fields not placed in the form layout; its typed filter and full ordered list are applied through a single form reload. The original form's record source, field identity, schema, current row and clean state are checked before/after the dialog. Tests use actual normal and datasheet form documents with typed Currency and alternative ID criteria, descending OrderBy, cancellation/reopening, and remove/reapply with unchanged underlying rows. Event-bound, linked, nonphysical and truncated forms are not widened here.
The direct physical form advanced grid now runs verified VBA event procedures: Form_Filter receives acFilterAdvanced (1) before opening, may cancel or explicitly clear an unrelated prior filter, and Form_ApplyFilter receives acApplyFilter (1) for the application including sorting, or acCloseFilterWindow (2) when the user closes the design window. The draft Filter predicate is available to the callback, which may change or cancel it; the chosen order and accepted predicate are applied together only after source identity is reconfirmed. Closing without applying leaves the previous live overlay unchanged in this bounded lane. The actual normal and datasheet form tests check open/close/apply cancellation, prior clearing, callback-modified criteria, and Remove Filter/Sort's existing event route. Disabling a form control affects Filter By Form rather than the advanced source-field list as documented in [Access 2003 Filter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211380(v=office.11)); [ApplyFilter event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211230(v=office.11)) documents the draft Filter and close event. Switching between two already-open criteria windows, arbitrary callback-generated criteria reconstruction, and unknown proposed OrderBy getter semantics remain outside this scope.
A read-only saved query with a proven unaliased physical single-table projection now also uses the advanced design grid and multi-column ordering. The actual result model is replaced with a typed filtered/sorted query-plan result; both source and output field identity are verified. The full ordering is retained on Requery only while its exact saved source and field/schema proof remain valid. The user's order is an overlay, not a rewrite of the saved SQL: clearing filter/sort restores its original WHERE and ORDER BY, and ShowAllRecords clears the predicate without discarding the active order. A real query with tied groups, reversed secondary order, base WHERE and explicit source ORDER BY verifies filtering, Requery, cancellation/reopening, removal/reapply and unchanged physical rows. Aliased, joined, parameterized and writable query advanced ordering remain separate scopes.
The proven complete writable saved-query projection now also uses the advanced filter/sort grid. Its model keeps the checked original ORDER BY separately from the transient user ordering; applying, removing or reapplying a filter/sort never changes the original WHERE or source SQL. Actual Requery retains the already-proven user order, while a changed source, schema or unproven separately manipulated sort state is refused rather than silently remapped. ShowAllRecords removes the predicate only. The actual writable query with tied groups and a distinct base ORDER BY verifies both multi-column sorting and restoration of the original order, without data writes. Aliased/projected writable query sorting and unrelated unsupported sort state are not widened.
For the physical table advanced grid, the Access 2003 Save As Query and Load From Query operations are now available. Saving prompts for a name and creates an actual native QueryDef with all physical fields, the typed WHERE and ordered keys, together with a separately verified native grid record. It does not apply the draft to the live table. Loading supports the matching native-generated design, reconfirms the stored SQL, source table, schema and exact grid before updating the draft, and refuses duplicate names or mismatched metadata. The GUI test saves and executes a real Currency/Boolean query with descending order, refuses a duplicate, reloads the original criteria after an unsaved change, and verifies unchanged source rows. Arbitrary external SQL-to-grid reconstruction and saving from other filter contexts remain open. The [Access 2003 help](https://documentation.help/MS-Office-Access-2003/achowCreateFormReportFromFilteredRecordsS.htm) describes saving a filter as a query including all source fields; [Microsoft filter documentation](https://support.microsoft.com/en-us/access/apply-a-filter-to-view-select-records-in-an-access-database) also describes Load From Query and Save As Query.
Direct physical normal and datasheet forms now share the same saved-query store as tables. The actual original RecordSource and complete physical field projection are verified, so saving from a form includes underlying fields not placed in the form layout. Saving/verifying the query does not apply the draft, and the same query can be loaded in the other view. The actual form test saves from normal Form View, loads in Datasheet View and executes the stored query with all seven physical fields, correct typed criteria/order and unchanged rows; the project object catalog refreshes without switching active documents. Nonphysical record sources and arbitrary legacy query reconstruction remain separate.
Physical-table Filter By Form now also offers Save As Query and Load From Query. Typed Look For/Or rows convert to the common checked advanced grid, preserving the current or loaded sort; loading a native advanced query restores only criteria that have a unique available physical editor, and refuses duplicate same-field criteria or rows/columns beyond the representable grid rather than dropping them. Saving creates an actual full-field QueryDef without applying the draft. The GUI test saves and executes a real Filter By Form query, reloads it after an unsaved edit, then loads an independently saved Advanced Filter/Sort query into the form-shaped criteria view and applies its descending order with unchanged original rows.
Direct physical normal and datasheet Filter By Form views now share the same saved-query criteria conversion. They validate the original complete RecordSource and only load conditions that have a unique enabled editor in the actual form layout. Saving uses the active proven sort (or the loaded draft order); loading keeps that order pending until application, through the existing form filter/sort controller and Filter/ApplyFilter event route. The real normal and datasheet form test loads a saved advanced query into the form-shaped window, saves the new draft as a real query without changing the open form, reloads it in the other view and executes the saved query with all physical fields and descending order. Existing callback tests remain in the suite.
For native form Design View, inactive Filter text is now retained without compiling it against the current source, consistent with the [Access 2003 Filter property reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195885(v=office.11)). An active start filter remains validated before saving. The actual designer test enters a missing-field predicate, verifies it is refused when marked active, saves it inactive with a valid active descending order, opens/reopens the actual form with all rows and the exact predicate retained, and verifies an explicit attempted application fails without changing the prior rows or sort. Existing report validation and active start-view behavior are unchanged.

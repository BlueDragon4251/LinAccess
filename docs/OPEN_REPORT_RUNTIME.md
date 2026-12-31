# Native OpenReport preview and output

DoCmd.OpenReport and Application.DoCmd.OpenReport now open imported reports in
acViewPreview/acPreview (2), using their original report layouts, Report_ code
modules, real record sources, native read-only controls and the existing Qt
print-preview toolbar. WhereCondition uses the shared filter/query adapter.
Omitted arguments and acViewNormal/acViewPreview/acViewDesign/acWindowNormal
constants are recognized by the VBA expression runtime.

The report uses the same independent project-owned document lifetime as forms.
It remains open when its caller closes. Reopening a live same-name instance
reuses it; a nonempty condition updates the native filter. This is a bounded
behavior, not a claim of identical Access existing-instance/window scheduling.
Open/Load/Activate/Current/NoData failures propagate and temporary failed
windows are disposed; activation happens during showing. Open/NoData
cancellation returns 2501. Missing report/wrong layout kinds return
2103 and missing record sources retain 3078, rather than pretending to be empty
reports. Handler errors retain their actual runtime code.

Native tests check direct and Application calls, omitted arguments, real filtered
values, read-only state, Report_Open/Close/NoData SQL effects, instance reuse,
caller-independent lifetime, stale wrappers, unavailable sources, handler errors
and validation before any opening effects. Existing form-opening regressions
remain mandatory because creation/lifetime code is shared.

The unchanged original module
6e8e0a0e41e1a1768cff4a0b79a07205c7b0f799eb8b465af5397843ce048ed8
executes its original preview handler directly and through its bound button. Its
original target report layout
30f1ebe8559d44c1ca9f965948b55e556460d560286f669cac8f43a298741a6f
opens against an isolated actual MDB import. Displayed first-row fields/Nulls
are compared with a separate prepared SQL reader. Layout/module bytes are hash
checked; the test enables/shows the caller button to exercise its binding. No
authentication/full-startup or Windows report-result equivalence is claimed.
The report corpus setup now includes report artifacts in its project catalog,
matching the real import path instead of relying only on direct constructors.

## Normal output

With an omitted View argument, `acNormal` or `acViewNormal` (0), Access
2003 [prints immediately](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220304(v=office.11)).
LinAccess now loads a temporary report, checks the source, startup events and
saved printer selection, then sends supported output directly to the exact
installed named queue or configured default. A missing named target never
falls back to the default. There is no added application print dialog.
Legacy driver or page settings, unsupported group/layout metadata, missing
or ambiguous printer identity and failed native output are explicit
refusals (native 3251; precise Access printer error parity remains open).
The caller continues only after successful output. The temporary report
closes as the call unwinds. A pre-existing preview stays open and blocks
normal output of that report with error 3251.

Normal output requires normal window mode. Imported driver/page settings,
actual physical printer equivalence, Design view and full Access output
error semantics are outside this bounded implementation. Interactive
printing from a displayed report continues to use the standard print
dialog. Tests use an internal synthetic printer inventory and explicit
temporary PDF targets, never a physical host printer. They check a
deliberate output failure, missing specific printer refusal, exact
filtered output, two separate original-style VBA loop jobs, the report
close event, document count and VBA continuation. No physical print is
claimed.

For imported group layouts, missing group properties are listed in the
preview notice. Normal output refuses before sending a job when those
properties cannot be established. The exact Kassa BON has a saved named
printer and legacy printer/page metadata; its direct output refuses
rather than choosing an unrelated printer. The original handler has
already posted its rows at that point. All observed transaction deltas
are checked and rolled back on the disposable test copy. A failed
report does not undo earlier VBA statements in an ordinary project.

## In-document pages for the fixed-band subset

A successful native report now builds its paginated QPrintPreviewWidget after
initial report events, with actual page navigation and zoom. Supported fixed-band
reports therefore expose the report pages directly when opened, as well as through
the separate preview/PDF/print actions. Requery rebuilds the page view. The retained
native controls live in the current-layout inspector tab and remain the runtime
binding source. Unsupported report rules produce an explicit incomplete-output
notice and layout fallback. This does not add grouping, CanGrow, full print-event
scheduling, Access page setup or writable Page/Pages.
See PRINT_PREVIEW_ADAPTER.md for the bounded renderer and evidence.


Owned reports saved in the native project now resolve through the same runtime,
including actual Report CodeBehind, page view, independent project lifetime and
bounded WhereCondition. Their generated fixed-band layout retains raw multiline
RecordSource separately. See [owned reports](NATIVE_STORED_REPORTS.md); automatic
column layout is not complete Access report design or a TOP-filter compatibility
claim.

### RecordSource assignment during Report_Open

The bound Report_Open event can now set Report.RecordSource (also the
unqualified property) to a table, saved query or read-only SELECT before the
report's rows are loaded. The candidate is prepared, not executed during
assignment, and direct bound controls must retain unique valid source fields.
Rejected assignments do not replace the previous source; row/aggregate/group
validation still occurs in the actual report load/render. For a manually opened
native report (navigator, designer preview or PDF), the source chosen by Open
can require a different parameter signature or none. Only the final source is
prompted, and a cancelled Open triggers neither a query nor a prompt. Successful
empty and failed sources are distinct. Programmatic opens needing undelivered
parameters, changes to an explicitly pre-bound low-level document, and source
mutation after opening remain unsupported.
This implements the documented opening-time use of RecordSource in
[Access 2003](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173233(v=office.11))
and [Report.Open](https://learn.microsoft.com/en-us/office/vba/api/access.report.open);
it is not evidence of full form or report runtime requery equivalence.

The Access 2003 [Open Event reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211439(v=office.11))
distinguishes form query-before-Open from report query-after-Open. The native
implementation follows that ordering; exact Access 11.0 system parameter
dialog timing and complete event/output parity still need reference testing.

### Original Kassa selected-receipt button

The native fixture now presses the unchanged original
`SF_ReNrSearchPrintout` button on `frm_mehrereKriterienReDruck`, through an
ordinary project window, both for a selected receipt and after a no-match
search. The exact original `Report_DruckBonReSearch.Report_Open` execution
is observed by source digest. The original handler catches the missing
GroupInterval output error; no printer dialog opens and invoice header/detail
counts are unchanged. The existing independent receipt-source and 14 bound
cell assertions remain in place. Clearing the search does not restore a
stale receipt selection. This is safe output refusal, not successful physical
printing or complete report metadata reconstruction.

The focused original fixture completed with both button paths in a local
optimized Release build with temporary phase timing (no budget change).
On the same slower local environment the existing 14,131-row initial query
sometimes reaches the unchanged five-second execution budget before the
button is reached; one complete execution measured 4.59 s total, of which
4.52 s was SQL execution. This remains a performance issue to investigate;
no test or execution limit was relaxed.

## Bounded actual detail-section Print event

The imported report detail section can now bind its actual named
`OnPrint = "[Event Procedure]"` handler. For an ordinary fixed,
ungrouped detail band that fits on one page, the native renderer loads
the current typed record before calling the real VBA interpreter with
ByRef Cancel and PrintCount=1. The event also has read access to
unambiguous source fields, directly bound detail-control names,
CurrentRecord, Page and Pages. A true Cancel suppresses the recorded
section drawing without reducing its reserved vertical space.

Access 2003 documents this ordering, the current record, the repeated
PrintCount on split sections and blank-space cancellation in its
[Print event reference](https://learn.microsoft.com/en-us/previous-versions/office/aa211447(v=office.11)).
The native first scope requires the actual named event procedure(s), with
optional module Option/Attribute declarations and no shared module
state, general external calls or vocabulary outside the bounded
read-only Cancel-control grammar. Conditions and Cancel assignments
are executed by the real engine, not simulated by the syntax gate.
No database/application, object mutation, arbitrary expression
binding, macro, other report-section event, layout mutation, grouped
detail, unsupported split detail layouts or unsupported Format/Retreat/Page events are silently ignored.
Unsupported handlers or layouts refuse actual output.

The output validates the requested printer page range before executing
any included Print callback. Each included detail band is evaluated
once per explicit render generation; recorded page pictures are reused
for physical copies and page order. A skipped band stays blank in
its original position. Prior PDF output is preserved on failure.

The native tests export a real three-row report and a matched
no-event baseline, verify the current record remains unchanged,
extract the PDF's visible text and compare the vertical positions
of the retained first/last rows independently with the baseline.
They also regenerate output and verify a rejected macro, missing Format procedure,
Retreat, split detail with appearance changes or HideDuplicates and a handler attempting an SQL
action leave the previous PDF and source rows intact. These are
native Linux output and actual VBA cancellation checks, not complete
Access 11 report event sequencing or Windows output equivalence.


## Bounded actual detail-section Format and combined Print events

Access 2003 distinguishes the [Format event](https://learn.microsoft.com/en-us/previous-versions/office/aa211384(v=office.11))
from Print: Format Cancel excludes the section from layout rather than
leaving its reserved space blank. LinAccess now retains the detail
section's exact OnFormat binding and runs the actual named VBA handler
against the typed record before pagination, with ByRef Cancel and
FormatCount=1. It shares the closed read-only grammar above, excluding
Page, Pages and PrintCount from the pre-pagination context. If both
handlers are bound, the Print procedure runs only for retained detail
bands in the requested output range. Each handler receives the original
source record number, not a renumbered result.

The initial Format scope proves that all original fixed detail bands and
headers/footers fit on one page before any cancellation; grouped,
page-breaking, dynamic-height or calculated layouts remain unsupported.
This deliberately avoids claiming FormatCount repeat/Retreat behavior
without implementing the corresponding pagination passes. No changes to
the stored source rows or report controls are permitted.

The native tests export a four-record baseline, Format-only and combined
Format/Print PDFs. Independent PDF text/position extraction checks that
the Format-canceled band disappears entirely, while the Print-canceled
band still occupies space. A deliberately failing Print path for the
Format-canceled record is never reached. Repeat output preserves the
current record and source count. Multi-page Format, page-state use during
Format, page breaks and Retreat refuse output without replacing the
previous PDF. These are native Linux checks, not a complete Access 11
report-event oracle.

## Fixed detail Format/Print control visibility

The Access 2003 [Format event reference](https://learn.microsoft.com/en-us/previous-versions/office/aa211384(v=office.11))
describes choosing control visibility from the current record before layout.
The [IsVisible property reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196157(v=office.11))
describes a Print event using the visibility of a HideDuplicates text box to
determine whether a companion decoration should appear.

The native renderer executes actual `Me!Control.Visible` assignments for
unique detail labels, lines and rectangles in either Format or Print.
The assignment must be unconditional in the appearance prefix, or a full
If/Else with a proven assignment to the same control in both branches.
The real VBA interpreter chooses the value. Format stores the decision per
original detail record, without altering section height. Print sees the
effective visibility of uniquely bound detail text boxes, including the
already-computed HideDuplicates state, through `Me!Control.IsVisible`.
The event can use this value to assign a companion decoration; it cannot
change the duplicate-source text box or enable screen-only controls. Only
Print without Format can combine with HideDuplicates for now. Read-only
typed records, fixed unsplit layout and the previous event restrictions
remain; no real control object or persistent design state is exposed.

Independent PDF tests compare a four-record baseline, Format visibility
on records two and four, and duplicate-aware Print visibility on the
first record of each category. A combined callback verifies that the explicit Print decision overrides a prior Format decision. They verify the exact vertical placement
of both companion notices and each unaffected row marker, duplicate
suppression, repeated rendering and restoration of widget visibility.
Incomplete conditional assignment, a screen-only target, a write to the
duplicate source and an IsVisible read during Format refuse output and
preserve an existing PDF. This is native Linux event/rendering evidence,
not a complete Access 11 report object model or reformat/Retreat oracle.


## Fixed split detail PrintCount continuation

The [Access 2003 Print event reference](https://learn.microsoft.com/en-us/previous-versions/office/aa211447(v=office.11))
describes the incremented PrintCount when one record's section spans more
than one page. For fixed ungrouped detail, the native renderer now validates
all already-planned contiguous slices of each source record and assigns
their individual 1-based PrintCount before calling the real VBA handler.
Each new source record starts at 1 even if its first slice starts partway
through a page. Cancel skips only that recorded slice's drawing, preserving
its exact reserved page region and all other page placements. Physical
copies reuse the recorded output rather than repeating the callbacks.

Split Print callbacks initially support all-pages output, typed read-only
Cancel decisions, and no dynamic layout, Format, HideDuplicates, IsVisible
reads or detached appearance writes. Page-range PrintCount continuation
and repeated Format/Retreat state are not inferred. Unsupported combinations
refuse before output begins.

The native tests export a fixed two-record report with each record split
across a real page boundary. An independent no-event baseline contains
both top/bottom markers per record; PrintCount=2 cancellation removes the
bottom markers, keeps each first-slice marker in its original position,
and preserves the real three-page layout. Repeated output restores the
current record, source count and layout. Split appearance and duplicate
suppression combinations continue to refuse without replacing the prior
PDF. The real print dialog refuses a selected-page slice run without
replacing the existing PDF and accepts two collated copies (six pages,
exactly two copies of each retained marker). This is native Linux output
evidence, not a complete Access 11 pagination or page-range oracle.

## Bounded actual grouped header/footer Print callbacks

Access 2003's [Print event reference](https://learn.microsoft.com/en-us/previous-versions/office/aa211447(v=office.11))
specifies that the group header receives the group's first detail record
and the footer receives its last detail record. Imported named group
sections now retain their actual OnPrint event binding. The renderer
validates each event section against explicit group-level metadata, actual
sorted half-open group ranges and the already-planned fixed band.
The real named VBA handler executes with the appropriate typed source row,
PrintCount=1, Page and Pages; a true Cancel suppresses that band's recorded
drawing without reclaiming its reserved space. Group callbacks only run
for included output pages. The original source rows and active record are
restored after rendering.

The first group scope, extended below to include detail callbacks, admits the
actual named group Print procedures in the original module, uniquely
bound source-field names, and the closed Cancel grammar; no calculated
control aliases, CurrentRecord inference, dynamic appearance, layout
growth/shrink, running sums, HideDuplicates, repeated headers or split
detail sections. Missing grouping metadata, unbound/malformed section
names and other unsupported events refuse before output. Existing
ungrouped detail callback behavior is unchanged.

A real two-group report with interleaved original data independently
verifies the sorted first/last rows: the first group header and the
second group footer are canceled by conditions involving their actual
source row. Baseline and actual PDF text/positions prove that all detail
markers and retained bands stay at the same vertical positions. Repeat
render preserves the source and current row. Missing grouping interval,
repeated header, appearance mutation, unproven control alias, unnamed
section and macro binding all preserve previous PDF output on refusal.
Native Linux evidence does not establish full Windows Access 11
group-event ordering or recover missing original grouping metadata.

## Bounded grouped Format and combined Print events

Access 2003's [Format event reference](https://learn.microsoft.com/en-us/previous-versions/office/aa211384(v=office.11))
describes group header/footer access to the first/last detail record and
cancellation before layout. The renderer retains exact group OnFormat
event bindings and accepts the actual named Format/Print handlers together.
It first proves the entire original fixed grouped report, including each
group's header/footer and every detail record, fits on one page. No repeated
header, forced page breaks, separately paged footer, calculated control,
growth/shrink or other dynamic section behavior is inferred. Hidden Format
sections and multiple formatting passes/Retreat remain expressly unsupported.

The native renderer executes the actual named Format handlers in sorted
group traversal order against the typed first/last source record with
FormatCount=1, before pagination. A true Cancel omits the corresponding
group band entirely, without removing that group's records. Print runs
only for the retained group bands in the requested output; a Print
cancellation still leaves the original reserved space. Group scope
coverage is revalidated against the Format cancellation decisions.
The user-visible design, original data and active record are unchanged.

The native two-group PDF tests compare a full no-event baseline against
Format-only and combined Format/Print. Both omit the first header and
second footer, but the report-end marker moves two band heights when
both are Format-canceled and only one when the footer is Print-canceled.
All unaffected record and group markers shift exactly one header height.
A deliberately failing Print path for the Format-canceled header is
never reached. Repeat output, original source integrity, and rejection
of multi-page layout, forced group break, Retreat, hidden Format section
and pre-pagination Page access are verified. No complete Windows
Access 11 reformatting or group-event parity is claimed.


## Combined group and detail section callbacks

Fixed grouped reports can now bind real detail Format/Print procedures
alongside the group header/footer events. The original source module
contains all actual named handlers; they share the closed typed source-
field Cancel context. For grouped reports, no control alias, layout or
appearance mutation, CurrentRecord inference, dynamic sections,
HideDuplicates, repeated header or split detail is inferred.

Whenever a Format handler is present, the entire original uncanceled
report must fit one page with no forced breaks. The native traversal
executes each group's opening Format events, the current detail Format
event, and the closing Format events against their actual records before
pagination. Cancellation omits only the corresponding band, never the
source record or group scope. Included retained bands then execute their
Print handlers; a Print cancellation preserves the reserved space.
The resulting complete group and detail band coverage is validated
before any drawing is published.

The independent PDF regression uses the same interleaved two-group
dataset and matched no-event baseline as above. Header A and detail
A-last are Format-canceled; detail B-first and footer B are Print-
canceled. The original last/first source data remain available to A's
footer and B's header even though those detail bands are not drawn.
A deliberately failing Print path for the Format-canceled detail is
never reached. The retained markers and report end shift exactly the
two omitted band heights, while the two Print cancellations stay blank.
A second actual report binds only grouped detail Format/Print and
shows both group headers and footers; its end moves only one height.
Repeat output and failure preservation are checked. This is native
Linux behavior for the bounded scope, not full Access 11 event parity.

## Caller-supplied Access 2003 FilterName

The third argument of the versioned Access 2003
[OpenReport method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa220304(v=office.11))
can now name a stored selection query. Both the form-bound DoCmd and native
standard-module host use the same target report opening path, including
classic macro dispatch. The named query is checked against the actual target
report's physical source, never the caller's RecordSource. A complete
unaliased, unfiltered inline SELECT of the same keyed table also qualifies
for a native authored report. The saved query must use the same verified
physical table and complete unsorted selection predicate as ApplyFilter.
An additional WhereCondition is applied to the named selection, using a
parenthesized intersection of raw Jet predicates. The
[OpenReport action documentation](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/openreport-macro-action)
also describes this relationship; this is a bounded implementation of the
2003 argument, not newer Access compatibility.

The checked filter is visible during actual Report_Open before records
are loaded. Query text, source, table and schema generation are reconfirmed
at the final load boundary. A conflicting filter mutation in Report_Open,
changed source, or changed saved query refuses rather than selecting
different records. Existing preview instances must be closed before
a caller-named selection is applied. Plain WhereCondition behavior is
unchanged. Normal output uses the same checked direct printer selection without an added dialog.
This does not resolve the original Kassa grouping metadata dependency.

The regression uses imported and native stored QueryDefs, an imported
direct-table report and an owned report with complete inline SELECT, the
real standard module and form DoCmd hosts, a native OpenReport macro with
an explicit test PDF target, and independently extracted PDF text.
Invalid or unrelated query names, partial projections, existing-instance
reuse, and changes or conflicting filters during the Open event are refused.
Broader original query sources, parameterized filters, unsupported sorting
and the Windows Access 11 oracle remain open.

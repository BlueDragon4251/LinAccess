# Native report groups, sorting and scoped totals

The actual report designer offers a grouping/sorting dialog for up to ten unique
source fields. Users can add/remove/reorder levels, select ascending/descending,
choose a group header and enter an optional group-footer calculation. Fields
come from the prepared real SELECT source; no rows are sampled to invent types.
The persisted groups array generates explicit BreakLevel metadata and separate
BreakHeader/BreakFooter sections. Reopening edits the real saved definition.

The layout decoder retains distinct group sections and controls with their actual
level association. Printing requires explicit/proven level links and all seven
source group properties. Supported GroupOn is EachValue0, GroupInterval1 and
KeepTogether0. Unknown/missing/advanced source properties remain guarded. Native
authoring emits that complete supported contract; absent imported properties are
not replaced with guessed Access defaults. Existing grouped-source limitations
are waived only after that complete plan is validated; unrelated limits remain.

Printing stably sorts actual source rows by the configured key hierarchy, keeps
original source order within equal groups and emits outer-to-inner headers /
inner-to-outer footers. NULL is a real group key. Keys use native scalar semantics
(including exact Currency units and chronological native Date interpretation);
text follows the existing native case-insensitive comparison, not a claimed full
Jet/locale collation. Binary/mixed/unsupported keys and bounded memory excesses
refuse output. Group sections remain intact; advanced grouping intervals,
repeated headers, whole-group KeepTogether and growing group bands are outside
this scope. Existing growing/split detail and report page-band/output settings
continue to apply.

Each group band carries its actual half-open row scope. Count(*), field and
compound aggregates use that scope with distinct cache keys; report bands use
the entire report. Actual Currency sums retain scaled units. Sorting is temporary:
source rows/identities, recordset reference, aggregate scope, current record and
control layout are restored after every render/failure. Direct report navigation,
runtime GroupLevel mutation, every Access event and a Windows/original grouped
print comparison remain broader open requirements.

The existing GUI/report bundle checks real grouped authoring/reopen/PDF, nested
mixed-direction keys, NULL, stable row markers, exact group/report Currency sums,
Count scopes, First/Last print order and restoration of the original source order,
a chronological Date boundary, advanced/missing metadata refusal and retained
prior PDF. App/GUI/report targets built. The existing GUI check passed in12.68s for real
group creation/reopen. The targeted report/layout check passed1/1 in9.99s after
its fixture used supported SQL concatenation and supplied the actual packet
record source, just as the application does. Ungrouped aggregate restore caching
retains its previous behavior. Existing original toolbar-handler cases now read
the previously omitted group controls: without a database, all three correctly
refuse layout PDF because calculated Text values carry numeric format13. Their
source-unavailable context, exact known mask hash, type/error and prior-file
retention are explicitly checked. This replaces a formerly incomplete positive
layout observation; it is not evidence of working original report output. No new
private VBA invocation or business fixture replacement was added. No new CTest/catalog identity; F050/F080/F085/F087/F105/F130
remain broad requirements. Latest checked DEB/Original/inventory is code299b946f,
before StrConv/RNG/page-band/group changes. No new Windows parity assertion.

Bounded native repeated group headers and live Section access are now documented in [NATIVE_REPORT_REPEAT_HEADER.md](NATIVE_REPORT_REPEAT_HEADER.md); broader grouping/Windows bounds remain.

Text-prefix and calendar grouping with actual designer/PDF evidence is covered in [REPORT_GROUP_INTERVALS.md](REPORT_GROUP_INTERVALS.md). The broader original-output and metadata limits remain.

Native group KeepTogether pagination and its current bounds are documented in [REPORT_KEEP_TOGETHER.md](REPORT_KEEP_TOGETHER.md).

## Explicit US weekly grouping

The native report designer now offers DateGrouping separately from each
GroupLevel. A native saved report may explicitly select the US setting (0),
select system settings (1), or leave the setting unspecified. Imported
DateGrouping is retained only if it is actually present in source. The
actual Report.DateGrouping property exposes Byte metadata, and may be set
only during the bound Report_Open procedure. Missing source metadata is
not guessed as a particular locale.

For a Date/Time source, GroupOn=5 with GroupInterval=1 and explicit
DateGrouping=0 supports a Sunday-to-Saturday grouping scope within a calendar
year. NULL keys remain separate. The native planner deliberately refuses
weeks spanning adjacent calendar years, multiweek intervals, unspecified or
system-locale grouping, and unproven field types. No existing imported report
is upgraded to an inferred US setting. The boundary of a week across years
and locale-defined week numbering still need an Access execution oracle.

Property evidence: [Access 2003 GroupOn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195916(v=office.11)),
[Access 2003 GroupInterval](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195914(v=office.11)) and
[Microsoft DateGrouping](https://learn.microsoft.com/en-us/office/vba/api/access.report.dategrouping).
These specify the property contract, not an observed original-report output.

Native report tests verify actual PDF group totals across two within-year
weeks plus a NULL group, the real DateGrouping Byte property set from
Report_Open, guarded mutation after Open, and refusal of system-locale and
cross-year modes without replacing an earlier PDF. The actual group designer
accepts the explicit mode. On this exact local build access_2003_layouts
passed (22.69 seconds) and mainwindow_documents passed (29.94 seconds).

## Exact numeric intervals (bounded native behavior)

The numeric interval mode (GroupOn 9) is now offered in the native report
grouping designer and honored by the actual report renderer. Whole positive
interval widths define nonnegative ranges starting at zero. Integer, scaled
Currency and exact Decimal group keys use integer division, not a floating
conversion of money or a rounded Decimal division. Decimal binary keys are
accepted only for explicitly proven DECIMAL_EXACT projections; ordinary BLOB
keys remain unsupported. NULL is its own group. The raw group header/control
value is still the representative row, not the numerical bucket identifier.

The [Access 2003 GroupOn reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195916(v=office.11))
defines numeric interval mode 9 but does not establish all range-boundary
details. Negative values, approximate Single/Double values, and unproven
types are therefore not treated as verified Access-compatible ranges.
Original Access output and grouping-origin parity remain open. Failed output
does not overwrite an existing PDF.

## Proven imported sort-only levels

When a report has an explicit SortOrder on a field and no group header or
footer at that level, and every existing group band has an explicit valid
level association, the renderer can use that field as a raw sort key.
Access 2003 requires a group header or footer before nondefault
[GroupOn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195916(v=office.11)),
[GroupInterval](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195914(v=office.11))
or group [KeepTogether](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196190(v=office.11))
settings can be assigned. Missing group settings are therefore not needed
to render the proven sort-only level. Contradictory explicit settings,
unproven band associations and missing SortOrder remain refused. The
imported metadata is not populated or altered; missing GroupLevel VBA
properties still raise the existing explicit unavailable error.

The actual report PDF test verifies two imported sort levels with
descending and ascending raw keys, stable ties, physical source rows
unchanged, unavailable source metadata still unavailable to VBA, and
refusal of ambiguous partial groups without replacing the earlier PDF.
The exact three original day reports each have three proven sort-only
levels (Jahr, Monat, Tag) with explicit descending order and no group band.
Their three actual grouped levels still lack required original evidence;
this is not a successful output of the original reports.

## Empty original report footer and page break after sort-only levels

The original three daily reports contain visible label and textbox
controls with zero height in a zero-height report footer. For exactly
contained, non-growing text/label controls and the static report path,
the native printer now retains their real source metadata and calculated
bindings but never paints an interactive minimum-size widget in a
nonexistent output area. Zero-area geometry is not replaced with a
fabricated printable height. Existing unsupported overrun, growth,
event-dependent and page-break cases remain guarded. The actual PDF
test verifies correct detail output, absent footer marker, and restored
original widget geometry/visibility; negative cases preserve the earlier
PDF unchanged.

A visible static PageBreak at the exact end of a proven group footer can
now be used after earlier levels proven to be sort-only. It is the first
actual banded group, not an arbitrary nested group. The same
[Access 2003 PageBreak and group-page guidance](https://documentation.help/MS-Office-Access-2003/achowAddPageBreakReportS.htm)
and existing source geometry, event and pagination checks apply. The
actual two-page report test proves three preceding sort-only levels, no
extra final blank page, unchanged ForceNewPage source metadata and refusal
when a true enclosing band is present.

The static guard also recognizes the exact closed native
Application.CommandBars traversal used by the original reports to change
toolbar button visibility. Only that specific loop shape and direct
toolbar visibility/enable assignments are accepted; any remaining
Controls or Application reference retains the conservative refusal.
The original VBA is not rewritten. A genuine report Open event and
actual two-page PDF test verifies the toolbar-only case and refuses
indirect report Controls access.

All three original day reports have exactly two of these zero-height
footer controls and one explicitly linked PageBreak at the end of the
first actual banded group (level 3). The source evidence has been
verified; original active group metadata remains incomplete. A
disposable diagnostic report copy with explicitly hypothesized default
group settings progresses past the earlier geometry and PageBreak
refusals but still refuses output at another native boundary. It is
not an original-source success or recovered group metadata.

## Original conditional-format rule streams

Access 2003 exposes conditional formatting for text boxes and combo boxes
through the [FormatConditions collection](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa210663(v=office.11)).
The SaveAsText source contains opaque ConditionalFormat byte blocks; their
format is not established by that object-model documentation. The layout
reader retains each actual instantiated control's bounded byte stream,
explicitly separates malformed/duplicate blocks from valid byte transport
and does not invent an expression, color or condition. The original source
artifact is unchanged. The renderer refuses report output when an opaque
rule would otherwise be silently dropped, keeping the previous destination
PDF intact; earlier source/lookup/geometry boundaries remain visible.

The pinned original corpus contains 16 such form controls and 16 report
controls. Byte-for-byte source verification and a real PDF refusal test
cover the preservation policy. Neither the native evaluation of these
rules nor their visual parity with Access 2003 is established. In the
three daily reports, the prior isolated test-only group/default and
format-mask hypotheses are still not original compatibility evidence.

### Optional Access 11 reference for original formatting

`bridge/Export-LinAccessConditionalReference.ps1` is a targeted, read-only
design metadata probe for the exact synthetic handoff ZIP. It checks the
archive/MDB fingerprints, opens only a temporary extracted MDB with
AutomationSecurity confirmed ForceDisable, verifies every selected
SaveAsText source hash against the original manifest, and reads only the
32 already identified controls in the twelve corresponding forms or
reports. It never opens the source database in ordinary form or print
view, executes record queries, reads control values, requests VBA,
creates a database, saves design changes, or uploads anything. Close
normal Access windows first to avoid interfering with the user's session.
The script stops on an object-close failure and reports each unavailable
property/collection separately rather than fabricating a rule.

The output JSON contains ordered rule properties and managed Variant
types, not database records. Access 2003 supports at most three rules;
first-true condition priority and the default formatting are documented
in [the original Access 2003 Help](https://documentation.help/MS-Office-Access-2003/acdecConditionalFormattingInTextBoxOrOtherControlOnForm.htm).
This metadata collector does not implement conditional evaluation or
recover a failed GroupLevel read. Its synthetic self-test runs without
Access; a genuine Access 11 result is still required before inferring
the original binary rule semantics. Keep the output private until
reviewed.

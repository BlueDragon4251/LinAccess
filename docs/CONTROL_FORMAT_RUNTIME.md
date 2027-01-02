# Native calculated/report TextBox Format

SaveAsText TextBox Format strings are retained separately from input masks.
Form textboxes and report textboxes render supported masks through the
shared native formatter. A separate owned value cache retains the actual typed
Variant; a formatted string is never parsed back into Currency/Decimal/Date or
used as a SQL input. Calculated caches and domain/aggregate consumers retain their
original values. Bound report row changes replace their display leases; unbound
report assignments preserve the assigned type and use a separate display pass.

The native TextBox Format getter exposes the actual stored mask. Checked runtime
Format assignment is supported for form/report textboxes,
including clear-to-raw display. Null94, non-String13, invalid masks5, length/Unicode,
closed owners and mutation during report rendering are checked. Failed validation
retains the previous mask. Formatter errors affect presentation separately from
calculation errors, so Value remains the actual typed value; PDF/print refuse
format-error controls instead of printing the visible error placeholder.

Native report creation captures proven direct-source field Format metadata beside
captions, retaining existing saved overrides and recapturing on source changes.
The saved report emits real Format properties for its bound controls. Native table
formats can therefore reach actual report previews and paginated PDF output.
Complex query/view/alias lineage and complete Access rendering/events are open.

Writable form textboxes now show canonical raw editing text on focus and their
supported mask outside focus. Formatting uses blocked native text signals and
does not trigger Change or write SQL. The original typed value stays owned until
an actual edit invalidates it. Numeric editing uses enough invariant digits for
binary64 round trips; date/time editing retains the complete canonical timestamp.
Masks are never inverted to parse user input. Existing control validation, accepted
Value versus pending Text, Undo and SQL save rules remain authoritative.

Duplicate bindings copy actual unformatted values and apply their own masks.
Different values hidden by the same rounded display still dirty/save the record.
Native form creation captures proven direct field formats, preserving saved
independent overrides. Malformed format catalogs and metadata-read failures fail
explicitly. Changing Format during a pending edit/BeforeUpdate refuses3251; normal
accepted AfterUpdate formatting is supported. Scalar default values are resolved
once, with owner/writability rechecks before widget mutation; a callback-closing
form refuses2450. Calendar assignment uses the same resolved scalar.

Regional edit-mask parsing, arbitrary reentrant focus/IME behavior, combo/list/
other control formats, DecimalPlaces and full Windows compatibility remain open.
Form layout output still renders the actual current widgets, which can include a
focused editor's raw text; it is not an Access form-record printing oracle.
Unsupported formats refuse output. No new catalog ID or full requirement closure.


Validation: existing window target passed5.70s, including real report-designer
inheritance, Value types, actual report PDF extraction, failed-output preservation,
calculated masks, checked runtime mutation and unbound report Long/Currency masks.
The existing layout target then passed separately11.56s after replacing its
obsolete Currency-loop unsupported expectation with actual SQL iteration effects.
App built. These are separate passing invocations, not a fresh combined/full-suite
or Windows oracle claim. Four hundred fifty-six catalog IDs remain unchanged.


Writable-format validation: existing window/layout targets passed together2/2
(17.22s), application built. Real native DAO table/form/SQL and Qt input verify
focus changes without Change/Dirty/SQL effects, full-precision Double editing,
cancelled negative input, retained draft/accepted Value, pending-mask refusal,
Undo, accepted AfterUpdate masks, differently formatted duplicate bindings,
masked-equal changes persisted exactly, uppercase display with lowercase stored
text, and a hidden time component retained through saves. A scalar default is
read exactly once and a closing callback cannot write a stale form. Native form
wizard format inheritance and existing report/layout regressions are included.

## Bounded Access 2003 live conditional-format collection

A single-form, form-view-only numeric textbox with an opaque-rule-free
source now has the native `FormatConditions` collection and typed
`Access.FormatCondition` objects. The Access 2003 Help documents
[up to three conditions and first-true ordering](https://documentation.help/MS-Office-Access-2003/acdecConditionalFormattingInTextBoxOrOtherControlOnForm.htm).
The implemented field-value lane accepts the eight documented comparison
operators, explicit numeric literals and exact Integer/Long/Currency/Decimal
values; it does not execute condition strings as arbitrary expressions.
The first applicable rule supplies bold/italic/underline and foreground/
background color; when none matches, the existing independent control
format applies again. Accepted form values and navigation drive the style
pass, without changing record data, committing edits or executing events.

Native collection Count, Item, enumeration, Add, Delete and individual
Modify/Delete keep checked live ownership. A deleted rule cannot mutate
another slot, and original opaque source rules cannot be replaced by an
empty native collection. The runtime changes are scoped to the live
single-form instance; persistence, the design dialog, focus conditions,
general Expression conditions, control Enabled changes, combos, datasheet,
continuous/report conditional rendering, Windows-specific property readback
and conversion semantics are not yet established. No claim is made that
original Access binary rules are recovered by this lane.

The regression uses typed Access VBA declarations to add overlapping
conditions, exercises the actual form and colors/fonts on record changes
and Undo, checks exact numeric boundary comparisons, and retains the
original data and opaque-rule refusal.

### Explicit same-form conditional expressions

The Access 2003 Help also documents the Expression Is alternative:
[conditional formatting on a control](https://documentation.help/MS-Office-Access-2003/acdecConditionalFormattingInTextBoxOrOtherControlOnForm.htm).
The bounded `acExpression` lane now supports one explicitly bracketed,
directly bound numeric textbox in the same single form, a comparison
against an exact numeric literal, or a direct `IsNull([Control])` /
`Not IsNull([Control])` test. The textbox being styled can be textual:
the condition reads the other proven numeric control's accepted Value,
not its display string. Named and omitted arguments follow the documented
Add/Modify shape; Operator/Expression2 are ignored for acExpression.
The original expression string and condition Type remain distinct from
the validated comparison and operand.

The style pass does not execute general expressions, callbacks, VBA
functions, or dynamically resolve names; absent, nonnumeric or calculated
references and compound expressions are refused. Failed Add/Modify
retains the existing conditions and record. The native regression uses
actual Access VBA, three database rows, numeric edits, Undo, overlapping
conditions and nulls, and verifies the unchanged underlying text/number
values. Original imported binary rules, design persistence, broader
expressions, report/continuous/datasheet styles and Windows-specific
readback are still outside this bounded implementation.

### Cached and unbound text references

The bounded same-form Expression Is adapter also accepts direct equality
and inequality against a quoted printable ASCII text literal, including
doubled quote escaping and the empty string. Text comparison follows the
native case-insensitive ASCII database-text convention; Null never matches
a comparison and numeric data is not coerced into a string. Complete
Windows locale collation is not established.

The referenced textbox may be directly bound text, an unbound textbox
with an actual text value, or a calculated textbox with an already
evaluated text value. A conditional style pass consumes the calculated
value cache only after the normal complete calculation pass; it never
executes a calculated expression or repeats its VBA side effects. Ordinary
text changes and accepted numeric edits recalculate and refresh as
appropriate. The native regression uses a hidden IIf text control, an
unbound textbox, actual typed record edits, Undo, rule priority and
unchanged database rows.

This is relevant to the pinned original forms' hidden calculated and
unbound controls. The original ConditionalFormat byte streams are
preserved, not decoded or inferred from embedded expression-like bytes.
Original rule metadata and visual equivalence still require verification.

### Matching original design-reference evidence

The read-only conditional reference format now has a bounded native
evidence reader. It matches the actual imported origin hash and exact
original SaveAsText bytes, document kind/name, Access 11 design-view
format, and every control name containing an original nonmalformed
opaque stream. The reader rejects missing or duplicate identities,
malformed rules and nonmatching origins. It separates fully supported
per-control rule collections from unavailable or unsupported controls;
an incomplete collection is never returned as an empty replacement
for original formatting. Unknown enable/disable, colors, expression
types or unsupported managed operand variants are kept unresolved.
Numeric and text expressions reuse the existing bounded native rule
model, never the arbitrary VBA evaluator.

The test uses a synthetic source and reference, deliberately not a
claim of Access 2003 observations for the original database. It covers
exact source/origin identity, a complete pair of rule collections,
unavailable and empty results, partial and malformed metadata,
duplicate controls/documents, and an unsupported rule within an
otherwise valid collection. This reader does not automatically attach recovered rules to original forms
or reports. Genuine Access 11 output remains required.

The same reader supports a checked, metadata-only SQLite sidecar operation
for an existing imported project. Every referenced original object must
already exist unambiguously with the exact source hash/bytes and origin;
a savepoint preserves an enclosing transaction. One current packet is
stored per exact source origin and repeat imports of the exact bytes are
idempotent. A retry may add only previously unavailable observations,
with the same handoff, object source hashes, control names and every
previously read rule unchanged. That strict supplement archives the
previous packet byte-for-byte before inserting the new active packet.
Conflicting observations, different handoff identities and downgrades
remain refused. The synthetic SQL regression verifies rollback, the
original source bytes, archived prior metadata, idempotency, conflicts
and matching readback. The design-only exporter reads the Controls COM
property via its explicit property getter to avoid PowerShell adapter
ambiguities observed on Access 11 reports. The File menu exposes a guarded Access-formatting-reference JSON import,
with explicit confirmation and current-project identity recheck. The
metadata is retained locally in the project; runtime attachment remains
separate.

### Matched design reference in single-form view

For an exact original-source match, the runtime can attach a complete
supported per-textbox list from the separately imported Access 11
design-reference file. It evaluates only the existing bounded conditions
against ordinary accepted/cached form values. An unavailable or incompatible
control still has no replacement collection. For the supported single form,
the imported rule order, style, first match and session-local collection
updates are used; reopening reads the immutable reference again. The
alternate datasheet renderer is not a conditional-format renderer and
cannot be explicitly requested or switched into with a matched reference.
No original rule binary, imported design, record or reference is altered
by applying styles. A synthetic exact-source integration fixture tests both
the field-value and cross-control reference, record changes, Undo, re-open,
and the byte-exact source guard. It is not a real Kassa reference export.

### Referenced numeric detail rules in a fixed report

The report output path still refuses opaque or incomplete conditional
metadata. An exact imported report source with a complete matching design
reference may use its supported numeric conditions on fixed visible
detail textboxes, including bounded direct same-detail numeric control
references. Each recorded detail uses its actual typed row; the first
matching rule supplies the style and the original font and palette are
restored before the next band. No growth/shrink, duplicate hiding,
section events, page drawing, group-band conditions or unsupported
control/operand types are accepted in this lane. The original source,
reference, report data and existing output file remain unchanged on
refusal. Synthetic PDF and color checks are not a real Kassa report
reference or proof of its group settings.

### Referenced fixed group-footer totals

An exact matching complete report design-reference may also format a
fixed group footer when the native grouping plan proves that band's
level and range, and its numeric operand is the ordinary calculated
`=Sum([field])` textbox in that same footer. The renderer uses the
already evaluated typed group value immediately after loading the
band, not the last detail value, rendered text, a second arbitrary
expression evaluation or a prior group's value. Only a fixed numeric
source, non-running total and supported matching rule set are accepted.
Group headers, calculated expressions other than this direct Sum,
unproven group ranges and unsupported metadata still refuse output.
The synthetic Long and Currency fixtures check distinct group totals (including
Currency values one unit above and below the threshold) and a
Null-only group, exact PDF colors, restore and source/data preservation.
The four original receipt totals remain subject to actual Access 11
rule reference and their independent missing-source/printer limitations.

### Cached calculated numeric form operands

The ordinary form calculation can also supply an already evaluated
exact numeric (Integer/Long, Currency or Decimal) textbox to a
field-value or direct same-form expression rule. The style pass never
re-evaluates the source formula, coerces displayed text or consumes a
previous record's cached value before the calculation pass completes.
The actual form test uses two Currency rows on opposite sides of the
comparison, a Null row, typed VBA rule creation, navigation and Undo.
Original calculated controls, including register totals, still need
their matching Access 11 condition metadata; arbitrary condition
expressions and unsupported calculation types remain guarded.

### Explicit text field-value equality

Access 2003's [control troubleshooting help](https://documentation.help/MS-Office-Access-2003/actrbTroubleshootControls.htm)
also describes formatting based on text in the selected control using
Field Value Is. The bounded native field-value lane now accepts an
explicit double-quoted printable ASCII string literal for Equal and
Not Equal. Doubled quotation marks are decoded, and the original
expression text is retained for collection readback. The existing
case-insensitive bounded text comparison applies to both field-value
and expression rules; Empty/zero-length text are distinct from Null.
No unquoted identifier, numeric-to-text coercion or unproved locale
ordering is inferred. The actual typed VBA form checks Add/Modify,
navigation, first-match order and Undo. This is not a claim of full
Access 2003 collation or original binary-format interpretation.

### Referenced text conditions in report details

The fixed detail-band renderer also accepts the existing bounded
explicit text-literal Equal/Not Equal rule against an independently
typed Text or Memo source in the same detail, without coercing a
numeric value or a painted caption. This is the same ASCII
case-insensitive comparison and Null exclusion as in the form lane.
The synthetic report verifies numeric cross-control precedence followed
by text equality and inequality, distinct actual PDF colors and an
uncolored Null band. Calculated text operands, text group footers and
unknown original rule metadata remain unsupported.

### Conditional-reference archive preflight

The read-only bridge uses a separate manifest-entry variable (PowerShell's
automatic `$Matches` changes after a successful regex comparison). Its
preflight hashes the existing exact handoff, the extracted disposable MDB,
and the twelve matching source-file entries before Access COM is started.
`-SelfTest -HandoffZip ...` exercises that same preflight without opening
Access, in addition to the pure metadata reader tests. CI runs the pinned
synthetic handoff check in Windows PowerShell 5.1. This is separate from
actual Access 11 COM property observation.

## Native authored form condition definitions

A saved native single-form design can now retain its own bounded
conditional-format definition (up to three rules per standalone
textbox) separately from imported Access evidence. The generated
internal layout carries a revision digest, not a fictional Access
ConditionalFormat stream. The runtime verifies the exact catalog
definition, generated layout and code before installing the rules;
nonmatching or alternate-view sources are refused. Conditions live
in the real form, use the same checked value/expression/style engine,
and ordinary runtime Add/Modify/Delete remain session-local.
Reopening restores the saved authoring definition. This core native
metadata path is tested with actual stored revisions; the graphical
condition editor is a separate step, and no imported source is
modified or inferred from it.

### Proven invariant group-header operands

A fixed group-footer Expression Is condition can reference a
directly bound numeric textbox in the same proven group's header
when every actual row of that exact group has the same typed field
value (including a consistently Null group). This does not guess
whether Access would otherwise use the header's first record or the
footer's last record. Mixed or unsupported group values refuse output
before replacing an existing PDF. The synthetic grouped report tests
a constant value, nonmatch, Null group and subsequently changed
mixed group with unchanged prior output.

### Native graphical condition editor

The native form designer's **Bedingte Formatierung…** dialog offers eligible
standalone detail textboxes, up to three ordered conditions, the supported
field-value comparison operators or expression predicates, and explicit
font/color styles. The Add and Delete actions expose the Access 2003 three-rule limit and permit deleting any subset while preserving the order of the remaining conditions. Adding after deletion creates a fresh draft rule.
Switching between targets edits the same unsaved draft; Cancel leaves that
draft unchanged. The native designer's Undo, Redo and saved-revision revert
include these rule edits. The complete generated layout and current design
are validated again before saving; unsupported expressions or targets are
not silently translated into a different rule. Imported Access metadata is
not modified. Focus and enabled/disabled-condition behavior, other control
types and unsupported views remain outside this authoring scope.

### Focus conditions

Access 2003 documents a field-has-focus condition and first-true ordering
in its conditional formatting help, and lists acFieldHasFocus in the
[Access 2003 FormatCondition Type reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173461(v=office.11)).
Native single-form textboxes now accept that condition with no operands,
including VBA Add/Modify and the saved-rule design. The renderer listens to
actual Qt focus transitions, not a cursor guess or a recalculated value;
losing focus restores the next matching rule or the base appearance.
No physical record writes or extra VBA executions are performed by the
style pass. Unsupported imported focus evidence, report focus conditions,
and focus-rule operand property reads remain guarded.

### Unbound forms

A genuinely unbound single form (empty RecordSource) may use a complete
matched conditional reference or native saved rules for supported standalone
textboxes. Ordinary cached calculations such as DSum do not depend on the
form having a recordset. A nonempty unavailable RecordSource remains
guarded, and numeric inputs still need the existing exact numeric proof.
The form continues to report that it has no record source; conditional
appearance does not create one or write records.

### Disabled, locked display textboxes

The [Access 2003 help for read-only controls](https://documentation.help/MS-Office-Access-2003/achowDisableEnableControlInFormViewS.htm)
specifies that Enabled=No together with Locked=Yes should not dim a control,
while it cannot receive focus. Native Form textboxes now use ordinary
foreground/background colors in the disabled palette for that combination,
including matched supported conditional styles. They remain disabled and
read-only; removing Locked restores the dimmed palette, and removing the
condition restores the base colors. This is the ordinary control-state
appearance rule, not an implementation of conditional Enabled property
semantics. Report controls are unchanged.

### Fractional values compared with zero

The sign of a finite binary Number (Single or Double) relative to zero
can be checked without approximate decimal conversion, including signed
zero and very small nonzero values. Conditions whose threshold is exactly
zero can therefore use an ordinarily cached fractional calculation such
as DSum. Both endpoints must be zero for Between/Not Between. Arbitrary
nonzero fractional comparisons still require the existing exact-number
proof; non-finite values and unsupported conversions remain refused.

### Exact control-lookup fallback in the Access 11 reference exporter

If Access 11 refuses the ordinary named Controls.Item lookup in a design
object, the existing read-only exporter now tries a bounded complete
numeric enumeration (at most 4096 controls) using names only. It accepts
exactly one case-exact source control name; missing, duplicate or
incompletely observed controls remain unavailable, never guessed by
position. The normal named lookup path, pinned archive and source hashes,
design-only rule metadata, macro-disabled temporary copy, and no automatic
upload remain unchanged. The non-COM self-test covers all fallback
boundaries and the actual pinned handoff preflight. This is not a claim
that Access 11 will return any of the previously unavailable report rules.

### Preserve matched style across state-only repaints

A form can refresh its ordinary control state after conditional calculation
has finished. The native document-local collection retains the last
actually matched appearance until the ordinary calculation/condition pass
runs again. State-only palette updates use this appearance with the
current Enabled/Locked state instead of accidentally restoring the base
background or disabled text color. A nonmatch, condition error or rule
deletion clears the matched appearance. No expression is evaluated by the
state-only repaint and no data or VBA behavior changes.

### Bound lookup expression operands

A supported textbox's conditional expression may refer to a directly
bound ComboBox in the same single form. A loaded matching row supplies
its actual typed bound value, not its caption. Where the list is still
lazy/unloaded, an unchanged bound record supplies its existing typed
value without fetching the row source. Unsupported or unmatched pending
editor input is refused. Null, numeric key/caption separation, navigation
and Undo are exercised; the target remains a supported textbox.

### Bound lookup targets

A directly bound standalone ComboBox in a supported single Form View can
also own native or completely matched imported rules. Field-value rules
consume the actual typed bound key, not the displayed caption, and can
use the stable lazy-bound value without loading the list. Focus conditions
accept actual focus of the combo or its editor. The closed displayed
control and editor receive the matched font and palette; no per-row
dropdown formatting is claimed. Native stored design and runtime
creation, selection, Null, navigation, Undo and real focus transitions
are exercised. Unbound and unsupported lookup targets remain guarded.

### Saved native report conditional design

Native saved reports can author up to three ordered field-value or
expression rules on fixed detail textboxes, using the same bounded typed
numeric/text evaluator as complete matched Access references. A separate
native revision marker binds the generated report layout to its exact
saved definition, VBA and RecordSource; a changed revision or SQL override
is refused. No fabricated Access binary is written. Focus rules and
unsupported group/control layouts remain outside this native authoring
lane. The actual generated PDF is tested for per-row colors and unchanged
data; existing imported reference and group footer tests remain intact.

### Fixed group headers, report totals and Null tests

The native report designer and the exact-match reference renderer now
support fixed group header textboxes on proven typed fields, including
an expression in the associated footer referencing a header whose raw
value is invariant across that exact group. A varying value (even
case-only variation) is not evidence for the Access-selected group row.
Repeated group header styles follow the actual repeated band.

An overall report footer can also format its ordinary calculated
`=Sum([field])`, `=Count([field])` or `=Count(*)` value; group footers
accept the same aggregate forms at their proven scope. The sum retains
its supported exact numeric type. Count reads Null presence, not the
field's display or numeric conversion. Only an already evaluated
aggregate in the fixed footer is consumed; a count uses the full
report/group range, including the zero-row report. No arbitrary
aggregate expression, running value or cross-band detail reference is
inferred. The unsaved designer preview and saved PDF use the same
verified rule path, without implicitly saving the draft.

`IsNull` and `Not IsNull` distinguish an actual Null from a zero-length
string, nonempty Unicode text, zero and supported finite floating-point
and Date values. Direct typed floating-point and Date fields are
supported by these predicates in native forms and fixed report details,
not by arbitrary numeric comparisons or group-header comparisons. Error,
Missing and unavailable operands remain guarded. The original source
bytes or the normal typed field value are never replaced with the
painted text.

The existing GUI and report-layout regression bundles exercise the
native designer's saved and unsaved report footer, original row
navigation and Undo for synthetic typed values, exact Currency sum,
count of non-Null text (including empty strings), count of all rows,
zero-row count, group and overall footer colors, repeated header colors
on three pages and unchanged source rows. These are native tests, not
Windows Access 11.0 render or grouping oracles. Incomplete imported
rule metadata, conditional Enabled semantics, unsupported band geometry
or events, and the original missing receipt and daily-report reference
dependencies remain explicitly unresolved.

### Transparent detail textboxes with a matched reference

For a fixed imported report detail textbox with original BackStyle=0,
the verified rule can change foreground and font without painting the
conditional background over the underlying section. This deliberately
preserves the original BackStyle rather than inferring a new opacity.
The Access 2003
[BackStyle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223934(v=office.11))
and [BackColor](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223931(v=office.11))
properties document that the report behind a transparent control remains
visible, and the latter also applies to FormatCondition.
The real PDF regression uses a calculated text expression with a
separate typed Currency operand, matched foreground in separated rows,
no conditional background fill, preserved section color, and restoration
of the original palette, font and source rows. Arbitrary calculated
condition operands, other transparent bands, incompatible original
display masks and incomplete group metadata remain guarded.

### Observed Access 11 report Text display with nonmatching formats

An Access 2003 RTF export of the exact original Kassenbericht design with two
fixed artificial rows (the original report query was replaced only in a
temporary copy) directly showed `LottoEIN` and `LottoAus` unchanged despite
their custom numeric currency Format property. On the second row, both
calculated labels were empty. The page footer retained its supplied long
German date string despite `Short Date`. It also displayed `SEITE 1 VON 1`.
The original-data export separately failed in Access on its `Format$` query.
This reference is not an original-data report or a pixel-level print oracle.

The native report TextBox now preserves valid bounded Text if its existing
formatter reports type mismatch 13 for the observed currency mask
`#,##0.00 €;-#,##0.00 €` or `Short Date`. Other masks, non-Text values,
invalid text, forms, datasheets, and explicit VBA/SQL Format calls use their
existing paths. The actual RTF also represents negative currency with a
leading currency symbol; the physical PDF/print layout and additional
numeric display conventions are not established by this text export.

The same reference established that the directly bound `LottoAus` Currency
control has no explicit Format property, but displays `-€ 5,67` and `€ 0,00`
under the Austrian currency settings. The native report now supplies the
existing regional Currency formatter for an ordinary directly bound, proven Currency
value with no explicit report Format and automatic DecimalPlaces. RunningSum
controls retain their existing exact display (the reference did not include one). Explicit
masks retain priority, non-Currency values and other document kinds are not
changed, and the typed value is retained. Additional inherited source-field
custom formats and pixel-level printer parity are separate work.

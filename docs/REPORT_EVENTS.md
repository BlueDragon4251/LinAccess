# Report records and bound opening/closing events

The shared SaveAsText visual decoder now preserves Report versus Form kind,
report RecordSource/Caption and event bindings. Opening an imported report from
the navigator loads its actual Report_ module. Only [Event Procedure] bindings
run; the presence of a named procedure alone does not cause execution.

Implemented sequence in this bounded preview engine:

1. Report_Open(Cancel) runs before reading records. Cancel suppresses display.
2. The actual table, saved query or SELECT source is read through the bounded
   adapter. Report sources are read-only, including direct tables.
3. A successfully executed, empty bound source raises Report_NoData(Cancel),
   which can suppress display. A failed/unavailable query does not masquerade
   as an empty result and does not raise NoData.
4. Closing the actual Qt dialog invokes the bound Report_Close.

Explicit OnLoad/OnCurrent metadata uses the report procedure prefix. Report
format/print/page/group/subreport processing and complete Access event ordering
are not implemented. Close callbacks after opening/NoData cancellation are not
claimed equivalent to Access. The last result per bound event is available for
runtime diagnostics, including procedure-missing/unsupported/error outcomes.

Forms and Reports collections are separated by decoded document kind and scoped
to the project connection. Reports supports name/index lookup, Count and actual
object enumeration. Dirty/NewRecord and adding records are rejected for reports.
Bound read-only or calculated controls reject VBA value assignment before changing
the widget. Unbound values and captions can still be set by VBA. SQL data changes
through CurrentDb remain allowed against the project copy.

## Original artifact evidence

All three previously explicit original Report_Open regressions now also assert
automatic bound OnOpen and OnClose execution. Thus three original Open and three
original Close procedures complete through the native Qt host. The actual toolbar
actions are inspected, and temporary one-page PDFs remain covered separately.

A separate nine-report corpus test imports all 29 original Kassa tables and all
100 query artifacts into a temporary SQLite copy. It loads the original report
layouts without their VBA modules to measure record binding independently of
procedure execution. Current result: six report sources execute and bind 54
non-NULL textbox values. Values and NULL flags are compared directly with a
prepared SQLite reference reader. All reports stay read-only.

Three remaining sources reference controls on other forms. Localized SQL
Formulare!form!control lookup is now implemented, but these forms must be open
with valid inputs; the isolated report inventory does not invent those inputs.
They are explicitly failed
sources, not empty reports. The ignored private-report-inventory.json contains
artifact hashes, status and counts only; vba_executed=false is explicit for this
separate data inventory. Neither query execution nor binding proves agreement
with a Microsoft Access reference result.

Synthetic tests cover stored ranked TOP sources, direct-table read-only mode,
Forms/Reports separation, typed cross-object lookup, Open/NoData cancellation,
missing-source versus empty-source behavior, actual SQL event writes and guarded
bound-control assignment. Full report pagination and formatting remain open.

Supported section metadata and detail page-break writes now use an actual weakly
cached [Section object](NATIVE_SECTION_OBJECT.md), including typed Report_Open
execution and rebuilding an existing native preview. This does not add section
Format/Print/Page callbacks or complete report event ordering.

## Report-level Page graphics

A root report `OnPage = "[Event Procedure]"` now recognizes the documented
Access 2003 parameterless `Report_Page` procedure containing the following
stateless page-border statement:

    Me.Line(0, 0)-(Me.ScaleWidth, Me.ScaleHeight), , B

The closed graphics compiler supports the default twip coordinate system and
draws an unfilled black border in the native printable page interior. It
preserves the independent section Format/Print validators and does not execute
the Page procedure as unrestricted VBA. Each requested source page records
its overlay in preflight after its section Print processing, including an
entirely cancelled last band. The cached overlay replays after the bands for
each printed page; copies and reverse order do not dispatch the event again.
Unsupported bindings, bodies, custom graphics state, duplicate handlers and
other unsupported event combinations refuse output before replacing a PDF.

Actual three-page split-section PDFs preserve text and show four full edges
including the last cancelled page. A reverse collated two-copy PDF reproduces
the same six raster pages, including when a blank source page is printed first.
The initial cosmetic-pen discrepancy on that blank first page is eliminated
by recording four continuous filled edge strips, not a cosmetic stroke.
Page-only output and actual section Print plus Page output are both exercised.
This is a bounded native implementation, not general report drawing/VBA,
custom scale/color/fill/method support, or Windows Access 11 visual parity.

See [Access 2003 Page event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211441(v=office.11))
and [Line method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221362(v=office.11)).

### Closed absolute Line drawing commands

The same Page compiler also accepts up to 32 sequential, fully specified
absolute horizontal/vertical Line commands, transparent rectangular borders
(`B`) and explicitly colored solid rectangles (`BF`). Coordinates are
nonnegative integer twips or the matching `Me.ScaleWidth` /
`Me.ScaleHeight` minus an integer twip inset. Colors are a literal ordinary
24-bit Access RGB Long or `RGB(r,g,b)` with three 0–255 literals; omitted
color is black, except filled rectangles must name a color. For example:

    Me.Line(150,150)-(Me.ScaleWidth - 150,Me.ScaleHeight - 150), RGB(255,0,0), B
    Me.Line(300,300)-(1800,300), 65280
    Me.Line(600,600)-(1200,1200), RGB(16,32,64), BF

The compiler uses the proven default twip origin, solid one-pixel drawing
style and transparent fill style; the latter default is documented in
[Access 2003 FillStyle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195882(v=office.11)).
The native printable rectangle is the bound; no guessed initial graphics position, arbitrary expressions, variables, relative Step syntax, unsupported
graphics properties or other code is silently accepted. The initial border
still uses the identical edge-strip recording path, and the actual PDF
test exercises red inset frame, numeric green and blue lines, explicit
filled RGB rectangle, unchanged text and blank transparent interiors;
invalid coordinates/colors/style preserve the prior output.

### Source Page conditions

Page graphics can use a closed numeric `If Page [Mod n] comparison value Then`
condition, with `Me.Page` also accepted, literal nonnegative Integer operands,
and comparisons =, <>, <, <=, >, >=. One-line If followed by a Line command
and one-level multiline If/Else/End If with complete drawing commands are
supported. The condition uses the original source page, never the physical
print-copy ordinal. Unselected branches do not produce graphics; selected
geometry must still be valid before output starts.

For a total `Pages` reference the initial supported prerequisite is a real
visible printable PageFooter TextBox with ControlSource `=Pages`, present
on all pages. This follows the documented [Access 2003 Pages property
prerequisite](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173184(v=office.11));
the current [Page property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173185(v=office.11))
does not require that field. The initial renderer refuses other total-Pages
layouts rather than guessing the missing-control result in Access.

Actual three-page PDFs with the final detail slice cancelled verify odd/even
source-page colors, a later-page marker, exact reverse-collated raster
replay, and a distinct last-page rectangle only when a real =Pages footer
displays the independently verified total 3. Missing total field, invalid
Mod, unsupported source references, malformed blocks and selected invalid
drawing preserve prior output. This does not claim general VBA branching,
nested conditions, manual page-number changes, or Access 11 visual parity.

### Absolute diagonal Line, PSet and complete Circle

The bounded Page graphics compiler now accepts complete absolute diagonal lines,
PSet of one point, and Circle with a positive literal twip radius and optional
RGB color. Default solid width and transparent interior are maintained. The
renderer records filled vector shapes rather than a cosmetic pen: diagonal
strokes are clipped at the validated printable bounds, a point is a one-unit
rectangle, and a complete circle is a transparent one-unit outline. Non-default aspect, variable expressions, custom drawing state,
zero-radius and circles crossing the page remain unsupported. The previous
horizontal/vertical lines and filled rectangles retain their rendering.

The PDF raster regression checks actual diagonal samples, the point, circle
edge and transparent interior on the blank final source page, and rejects
outside, unproven-relative or unsupported graphics without replacing an earlier PDF. This
is a native output proof, not a Windows Access 2003 pixel comparison.

Access 2003 reference: [Line](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221362(v=office.11)), [PSet](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221546(v=office.11)), and [Circle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221156(v=office.11)).

### Relative page drawing after a known cursor

The bounded Page program now follows explicitly established graphics positions.
A complete absolute drawing establishes the cursor on that source page. After
that, Line may omit its start, use Step at the start relative to the cursor,
or use Step at the endpoint relative to the resolved line start. PSet and
Circle accept Step with signed literal twip offsets relative to the current
point. Line advances the cursor to its endpoint; PSet sets the point; Circle
sets its center. Only an executed conditional drawing changes the cursor.
The initial incoming Page position is not assumed, so an initial Step or
omitted Line start is refused instead of inventing section state. Edge
expressions as offsets, out-of-bounds geometry, arbitrary variables and
custom coordinate scales remain refused.

The genuine PDF raster test checks chained omitted-start and relative lines,
positive and negative offsets, a relative point and a relative circle
against independently calculated absolute locations. A relative-first,
omitted-first and out-of-bounds offset preserve the prior output. These
are bounded native cursor semantics, not an unrestricted VBA drawing engine.
See Access 2003 [Line](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221362(v=office.11)), [CurrentX](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224170(v=office.11)), [PSet](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221546(v=office.11)), and [Circle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221156(v=office.11)).

### Standard ScaleMode units within the Page program

Closed literal ScaleMode assignments 1–7 now select twips, points, pixels,
character units, inches, millimeters or centimeters for subsequent Page
graphics. Coordinates and circle radii accept bounded fractional literals;
ScaleWidth/Height edge offsets and Step use the selected unit. The proven
96-logical-pixel report canvas converts physical units accordingly (the
character mode uses separate 120/240 twip axes), while the established
physical cursor remains in place across changes. Circle is refused in
nonuniform character mode until radius semantics are established. Custom
mode 0, invalid values, arbitrary expressions, custom origin and nondefault
saved graphics state remain outside this bounded Page program.

Actual PDF raster samples cover chained pixel/point cursor movement, exact
inches, millimeters, centimeters and distinct character axes, and a return
to twips. Custom/invalid scale and character-mode Circle preserve prior
output. Source: [Access 2003 ScaleMode](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196565(v=office.11)).

### Explicit CurrentX and CurrentY and conditional cursor replay

Closed CurrentX/CurrentY assignments with literal positions or the matching
ScaleWidth/Height offset now establish each physical axis independently.
An omitted Line start or Step still requires both known axes or a preceding
absolute drawing; missing initial state is never assumed to be zero. The
source-page cursor and current scale are local to the selected Page program.
A genuine three-page raster test assigns both axes, shifts the starting
point only on even source pages, then draws a relative line and point. It
checks expected and opposite positions for both parities, and exact replay
of all pages in reverse collated two-copy output. A single-axis initial
assignment or out-of-bounds assignment refuses output without replacing
the prior PDF. See [Access 2003 CurrentX](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa224170(v=office.11)).

### Circle arcs and explicitly drawn radii

Closed Circle commands also accept optional literal start/end radians in
the documented -2π to 2π range with default aspect 1. The native vector
path advances counterclockwise, wrapping through zero when needed. A
negative start or end draws its respective radius segment. The default
transparent interior remains unchanged; no implicit pie filling. Out-of-range
angles, ambiguous zero-length arcs, non-default aspect, trailing omitted
arguments, and nonuniform character-mode circle remain refused before
output. Actual PDF raster tests verify a quarter arc, both radii, opposite
quadrants and transparent inside, plus prior-output preservation for invalid
arguments. Source: [Access 2003 Circle](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221156(v=office.11)).

### Plain local decimal casts in read-only print callbacks

The existing closed read-only report event host now exposes the same bounded
locale retry for already permitted explicit CCur/CDec/CInt/CLng casts.
It does not add functions to the closed expression allowlist, expand writable
properties, or grant database/UI access. The existing native exact Currency
and Decimal conversions retain the full digit string, and invalid casts
remain errors. Locale-dependent implicit coercion, arbitrary currency formats
and complete Access 2003 event semantics remain unverified.

An actual rendered four-row PDF verifies the independent Currency threshold
and exact Decimal equality above binary Double precision: two selected rows
are omitted, the two nonselected rows are printed, and all source field values
remain unchanged. The same localized print event under the invariant C locale
rejects output and preserves the earlier verified PDF byte for byte.

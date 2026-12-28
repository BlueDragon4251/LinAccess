# Native report print visibility

The report parser retains section Visible and section/control DisplayWhen
(Always, Print Only, Screen Only) metadata, including inherited control
DisplayWhen. Invalid numeric settings refuse. In actual report pagination,
invisible and screen-only sections consume no output height; screen-only
controls are not painted in the PDF or print preview. Print-only controls
are included when otherwise visible. The layout designer keeps the source
geometry, and the renderer restores the original control visibility rather
than leaking its temporary print state into the open document.

Report Section exposes bounded Visible (Boolean) and DisplayWhen (Byte)
reads and runtime writes, including during Report_Open. They affect the
actual print preview and PDF. Hidden details do not remove underlying
records from the report's aggregate source. Explicit section ForceNewPage
combined with a hidden band still refuses until its exact precedence is
verified. Existing group metadata and unsupported event guards are not
silently bypassed. Native form-view section visibility, control DisplayWhen
runtime writes and full Access screen/print parity are not claimed here.

Actual SQL rows and independent PDF extraction verify a hidden page header,
screen-only and explicitly invisible controls, printable markers, every
data row once and the exact summary total. Toggling detail visibility
produces a summary-only document without changing the source; toggling the
report footer removes just that printed section. An actual Report_Open
event configures the same visibility and exports a checked PDF. Unsupported
DisplayWhen and hidden detail page-break mutation reject before changing
the report. This does not require the original MDB to be modified.

Access 2003 references:
[DisplayWhen](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195851(v=office.11))
and [Visible](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa663049(v=office.11)).

## Owned report field design and runtime control modes

The native report field designer now persists a per-field DisplayWhen mode.
The generated column caption, detail textbox and bound group-header textbox
for that field all share the mode; they are not independent ways to print a
screen-only field. The source values still participate in grouping and
aggregates. Replacing the report source removes obsolete source-specific
settings. Report Control.DisplayWhen reads/writes are typed and update
actual preview output. Control.Visible also refreshes the report preview,
while Print Only never overrides an explicit invisible state.

The actual designer save/reopen test creates a grouped report with a
unique synthetic group value/caption and neutral row/total markers. In
Screen Only mode, the values and caption do not appear in the generated
PDF; all four rows and both sums remain. After reopening the designer
and switching the field to Always, both group values appear in their
header and detail occurrences and the column caption appears. The actual
VBA Report_Open test also switches individual control modes and checks
the resulting PDF. No claim is made that this removes data or provides
an access-control boundary.

Microsoft's [Section.DisplayWhen](https://learn.microsoft.com/en-us/office/vba/api/access.section.displaywhen)
reference distinguishes the report Format/Retreat event approach. The
Access 2003 [Format event](https://learn.microsoft.com/en-us/previous-versions/office/aa211384(v=office.11))
and [Retreat event](https://learn.microsoft.com/en-us/previous-versions/office/aa211456(v=office.11))
can run in repeated formatting passes. These tested LinAccess report
settings and Report_Open behavior do not establish original Access 11
report section Format/Retreat/Print event or preview-rendering parity.

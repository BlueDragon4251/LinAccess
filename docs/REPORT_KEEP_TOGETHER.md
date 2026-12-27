# Native report group KeepTogether

GroupLevel.KeepTogether is supported for an explicit source property and
native report authoring: 0 (normal pagination), 1 (whole group), 2 (group
header with first detail). The designer stores its selection independently
of field, sort, GroupOn/GroupInterval and RepeatSection. A nonzero setting
requires an actual group header or footer; invalid modes and unproven
section associations remain rejected.

After the rows have been grouped and measured, the renderer computes detail
and group-band prefix heights. For a whole group the required space includes
its headers, all nested bands, actual detail heights and its footer. For
first-detail grouping the renderer includes all headers opening at that row
before the first detail. When a group fits a fresh page but not the current
remaining body, it starts before printing those headers on the next page.
Active repeated ancestor headers reserve space on the new page. An oversized
whole group does not block a smaller nested request and paginates normally.
The group setting never changes source row order, data, or aggregate scopes.

The existing renderer is single-column and has bounded group section heights,
per-row growth and event support. Explicit detail-level forced page breaks
combined with nonzero group KeepTogether are still refused rather than silently
choosing precedence. The original receipt cannot be printed safely until its
missing group metadata is established. This is not a full native Section
KeepTogether, Format/Print/Retreat event, printer or Windows equivalence claim.

The existing access_2003_layouts regression passed on Debian 13/Qt 6.8.2
(20.56 s, after the new tests). PDF page text checks cover loose pagination,
an unstranded first-detail header, a whole group including footer, an
oversized-group fallback, nested headers moved together, no duplicate detail
or footer, restored source position, and explicit refusal of conflicting
detail breaks. The real report-group dialog persists the KeepTogether choice.
The app built; no additional CTest target or catalog ID. F085/F087 and broader
group/report parity remain open. No Windows Access execution is claimed.

Reference: [KeepTogether Property, Access 2003 VBA Language Reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196190(v=office.11)).

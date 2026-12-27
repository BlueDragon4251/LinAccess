# Report grouping by text prefix and calendar period

The native report grouping designer and imported BreakLevel/GroupLevel parser
now share the following supported GroupOn/GroupInterval contract:

| GroupOn | Source | Interval |
|---:|---|---|
| 0 | Existing supported scalar field | 1 |
| 1 | Proven text field | Positive prefix length in UTF-16 code units |
| 2, 3, 4, 6 | Proven Date/Time field | 1 (year, quarter, month, day) |
| 7 | Proven Date/Time field | Positive divisor of 24 (hour blocks) |
| 8 | Proven Date/Time field | Positive divisor of 60 (minute blocks) |

The planner derives group keys from actual typed rows without replacing their
raw displayed values. Calendar groups include the civil date/year where
applicable, and negative OLE Date fractions retain the correct time of day.
Null remains a separate key. Prefixes use the existing bounded native
case-insensitive comparison and reject isolated surrogate splits rather than
silently merging different values. Nested groups retain their scoped
aggregates and relative source order within equal keys. Native generated group
headers display the representative first source value, not an invented label.

Ordinary text type evidence comes from the prepared source's per-column
metadata, separate from the query's special runtime conversion map. Unknown
types, ambiguous names, missing source properties, unsupported mode/interval
pairs and missing group sections remain guarded. The grouping dialog persists
mode and interval, and rejects invalid type/mode combinations before saving.

Still open: week origins, multi-period calendar intervals outside the table,
numeric intervals, full regional collation, exact Access sort/header behavior,
group KeepTogether, complete events and independent Access 2003 output oracle.
The original incomplete receipt-group metadata is not filled with guesses.

Validation: on Debian 13 with Qt 6.8.2 and pinned SQLite 3.54.1, the native app
and both desktop test harnesses built. The existing access_2003_layouts test
passed (22.12 s), including the real group designer dialog, rejection before
save, nested text-prefix and month PDF totals, chronological boundaries,
UTF-16 prefixes, and original source order restoration. The existing
mainwindow_documents test reached an unrelated MoveSize window-constraints
failure in the local offscreen environment; no full-suite pass is claimed.
No new test target or catalog ID. F085/F087 and related full requirements stay
open.

Reference: Microsoft Access 2003 VBA Language Reference,
[GroupOn](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195916(v=office.11))
and [GroupInterval](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa195914(v=office.11)).
These document the property modes, not a Linux-versus-Windows runtime comparison.

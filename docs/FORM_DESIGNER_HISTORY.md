# Native form designer Undo and Redo

The actual native form designer has Rückgängig/Wiederholen buttons and standard
Undo/Redo shortcuts. Ordinary text widgets keep their native text undo through
Qt ShortcutOverride. Designer history groups nearby input changes (250 ms), and
an immediate Undo flushes the pending group first. No timer delay is needed to
use the buttons.

History restores name/caption, source and actual field-list order, selected field
inclusion, labels, twip geometry, field event overrides, form events/timer, VBA
text and imported-original VBA bytes. Current field selection is restored by field
identity when possible. Geometry controls refresh and obsolete analysis output is
cleared. Source metadata is reread using the existing prepare-only source catalog;
Undo does not execute SELECT result expressions or save database objects. Runtime
form documents and imported original artifacts are not edited by this history.

Successful Save marks the current state as the saved baseline. Undo back to that
baseline clears the modified flag; new unsaved forms remain new. Undo across a
Save changes the editor draft only. Redo is retired by a new edit. History is local
to the open designer and is released on close; there is no new history file or
network export of VBA/source text.

The bounded form and report histories each keep up to 20 undo steps and 32 MiB of serialized steps;
a single state exceeding 8 MiB disables this history with a visible status while
preserving the actual editor contents. The saved baseline may additionally retain
one shared state. This is not full Access designer/toolbox, text-cursor/selection,
external schema mutation, report designer or cross-document undo parity.

The existing mainwindow target drives the real Save shortcut and Undo/Redo
buttons over source changes, field geometry/event overrides, caption and VBA.
It independently reads the saved SQLite object to verify that Undo/Redo has not
saved those drafts, and checks the saved-baseline dirty flag and restored original
field order/caption. No new CTest or catalog IDs are introduced; F080/F148 remain
open. Exact final validation is recorded in handoff/progress.

## Multi-control geometry in the visual designer

The native form and report detail editors share a visual canvas. Shift-click
or a selection rectangle selects multiple ordinary controls within the current
form/page. Format → Align uses the corresponding extreme of the selected
rectangles; Format → Size uses the selected maximum/minimum width or height.
Coordinates remain exact twips and the unselected controls are unchanged.
All proposed rectangles are checked before any are changed. A request outside
the current bounds or below a control minimum leaves the draft unchanged.

This is the bounded non-overlapping alignment case in the original Access 2003
[alignment](https://documentation.help/MS-Office-Access-2003/achowAlignControlsEachOtherS.htm)
and [sizing](https://documentation.help/MS-Office-Access-2003/achowSizeControlS.htm)
help. Access also has overlap displacement, selected group-handle resizing, grid
and fit-to-content behavior; those are not claimed here. Tabs and compound
controls retain their existing individual geometry paths.

The form editor checkpoints pending field edits before opening the modal canvas
and the changed draft on acceptance, so a grouped edit is one independent
Undo/Redo step even immediately after a different edit. Cancel changes neither
the outer draft nor the database. The native report editor also commits only an
accepted canvas draft; report-wide Undo/Redo parity remains open.

The real native designer tests exercise Shift-click, selection rectangle, all
eight commands, atomic bounds/overlap refusal and Cancel. They verify saved
form coordinates, one-step Undo/Redo, reopened bound controls, saved report
geometry and actual PDF text from a reopened report. The source rows remain
unchanged. F080/F148 remain broad open requirements.

## Native report designer draft history

The report designer now uses the same bounded history mechanism, limited to
20 recent design actions, following the original Access 2003
[Undo changes](https://documentation.help/MS-Office-Access-2003/achowCorrectMistakesWhenAddingEditingRecordsUndoCoS.htm)
help. It captures raw (even incomplete) SQL and VBA, title, source-specific
field captions/formats/geometry, grouping, start view, page band choices and
running-sum/footer options. Undo/Redo does not compile SQL or write the database.
Modal field, group, source and visual layout edits are individual history steps.
An accepted group-only edit now marks the report draft modified.

The saved revision used for compare-and-swap is not an undo history variable.
The history retains the earlier draft metadata needed to restore an earlier source
after another source was saved. Successful Save replaces the internal canonical
base of that history step instead of adding a second user action. External
saved page setup remains outside this history and is preserved by the existing
report page-setup merge. No change to source rows, original artifacts or printer
settings is introduced by Undo/Redo.

The native UI test checks layout and group-only edits, incomplete SQL, saved
baseline dirty state, the 20-step boundary and redo, source switching with Save
and Undo back to the earlier source's exact explicit layout/caption, then actual
PDF output from the restored saved source. The Access drop-down history list, subreport-specific history and full Access 2003 event oracle remain open.


## Revert to the saved form or report design

The same Access 2003 Undo help documents the Revert command for changed saved
form and report designs, including their VBA code. The native designer exposes
this as a clearly labelled restore-saved-design command. It is unavailable in
a new unsaved object or an unchanged saved draft. Accepting the command restores
the remembered saved design, clears the modified flag and discards the obsolete
undo/redo list; it neither saves nor changes the actual database. A changed or
removed saved revision is not silently treated as the original baseline: the
command refuses and preserves the draft. A report's independently saved page
setup remains outside the draft history.

Actual native UI tests cover immediate unsaved edits, form field geometry and
code, report layout/source/group state, the stale-revision refusal, unchanged
stored definition and source rows, and the 20-step history limit on both
designers. Explicit modal checkpoints make distinct test operations independent
of timer scheduling. The original Access menu placement and complete event
oracle remain outside this bounded implementation.

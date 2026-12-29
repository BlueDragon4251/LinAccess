# Native Access keyboard and event subset

This is executable C++20/Qt behavior, not complete Access 2003 keyboard or UI
parity. The pre-change regression reproduced Escape closing the native form via
QDialog instead of cancelling edits. Tests use actual Qt key events and independently
inspect SQLite state. No Windows Access 2003 event or rendering oracle is available.

## Implemented native document keys

| Input | Native effect |
|---|---|
| Escape in a form | Restore the pending focused field to its typed focus-entry value; a further Escape discards remaining record edits |
| Escape in the report layout preview | Close that preview through its normal lifecycle |
| Shift+Enter, including keypad Enter | Save the current document record, honoring validation/cancellation |
| F9 | Recalculate displayed calculated controls without reloading records |
| Shift+F9 | Requery the current native form source with normal save/validation handling |
| F2 in a line editor | Toggle whole-field selection and editing at the end of the text |
| Enter in a line editor | Commit pending controls and advance focus; do not activate an unrelated default dialog button |
| Ctrl+W / Ctrl+F4 | Close the containing document window, honoring Unload cancellation |

Undo retains NULL versus empty text, restores duplicate bindings to the same field,
and can discard invalid numeric text before conversion. Uncommitted new records
are not inserted by Escape. Form.Undo discards the pending record; Form.Recalc
recomputes displayed expressions without a source reload or save. These are real
native form methods. Report invocation is explicitly unsupported.

This does not implement every Access Undo event, record conflict, edit/navigation
mode, TabIndex, option, keyboard layout, menu accelerator or designer shortcut.
Other controls retain their existing native Qt behavior; complete Access focus,
selection and UI parity still requires reference tests.

## VBA key events

SaveAsText OnKeyDown, OnKeyPress, OnKeyUp and form KeyPreview are retained.
Native keyboard delivery invokes only bound event procedures with actual ByRef
KeyCode/KeyAscii arguments and Shift bit masks (Shift=1, Control=2, Alt=4).
KeyPreview chooses form-before-control versus control-before-form delivery for each
stage. Embedded documents own their events; the parent's KeyPreview does not
intercept the child's input. Cancelling KeyCode suppresses subsequent/default key
processing. KeyAscii can cancel or replace a supported character before Qt inserts
it. Handler failures stop default processing and appear in native diagnostics.

The bounded key map covers the documented common navigation keys, ASCII letters/
digits, function keys and common punctuation; it is not full Windows virtual-key,
keyboard-layout, IME or locale emulation. KeyPress conversion/replacement currently
supports ASCII; native Unicode text without a KeyPress handler remains supported.
Non-ASCII bound KeyPress conversion, virtual-key replacement, macro/function event
bindings and complete Ctrl/Alt character-event behavior remain explicitly limited.
VBA vbKey constants and acShiftMask/acCtrlMask/acAltMask are available for the
implemented native event paths. No desktop-global input injection is introduced.

`tests/keyboard_commands_tests.cpp` checks saved SQL values, cancelled saves/closes,
NULL restoration, aliases, invalid numeric input, uncommitted new records, F2/focus,
record-count distinction between Recalc/Requery, real method execution and key-event
SQL traces. KeyPreview order changes the actually inserted character. KeyCode and
KeyAscii cancellation, typed modifier masks and a handler raising error 11 are
checked independently of default Qt behavior.

## Original source boundaries, not invented bindings

All original artifacts remain hash-verified and unchanged. The three existing
KeyPress procedures in modules
`6bde4373d4584a1626a6a7f5edbb14d072f3f01083bd797faf9fee914f04f7f8` and
`6e8e0a0e41e1a1768cff4a0b79a07205c7b0f799eb8b465af5397843ce048ed8`
are separately tested as explicit original calls. Only the latter procedure has a
matching bound control in the exported layout. The former layout binds two renamed
controls whose handler procedures are absent. Native dispatch records those as
ProcedureMissing and does not substitute the older similarly named procedures.
These checks do not establish a fully working original sale workflow.

The complete original login-layout probe also reproduces a source-column boundary:
its combo declares ColumnCount=5, while its unchanged handler requests Column(5).
The native handler fails with error 5 at source line 34, before authentication
comparison. The regression uses deliberately synthetic non-credential input and
never reads or logs original passwords. It does not claim successful login.
Microsoft's current [Column documentation](https://learn.microsoft.com/en-us/office/vba/api/access.combobox.column)
limits the zero-based index to ColumnCount-1; an actual Access 2003 comparison is
still needed to classify the supplied original application's behavior. Neither
layout/source bytes nor column limits are silently altered to make this pass.

The original PSW Form_Open was separately executed on the imported,
disposable earlier MDB snapshot paired with the newer verified Bridge
source (see [fingerprints](CURRENCY_AND_JET_MACROS.md)). The actual event
completed without error; one positive-ID session row was deleted
(1 → 0) as the unchanged source specifies, and the journal count did
not change. The subsequent original login event still returned error 5,
line 34, with neither session nor journal rows added. The encompassing
savepoint restored both original row counts. This verifies login startup
state handling and the pre-authentication failure boundary, not a valid
login, configured MDB startup form, matching-source later snapshot or
successful Access 2003 oracle. No password value or earlier login row
was copied into the test.


Validation: Release build, 18/18 CTests (49.12 s), GUI-disabled Release core 1/1
(0.37 s), fresh .deb executable Build ID/payload/permissions, and four unchanged
original fixture SHA-256 checks passed. Remote distribution CI and Access 2003
reference behavior remain unverified.


## Native form date/time insertion keys (2026-11-03)

Ctrl+semicolon inserts the current local ISO date; Ctrl+Shift+semicolon/colon
inserts the current local HH:mm:ss into the focused native form TextBox,
replacing its selection or inserting at the caret. Existing control buffers,
Change events, BeforeUpdate cancellation and record saving are retained.
Read-only/disabled/calculated/unsupported bound contexts and capacity overflow
refuse mutation. The existing layout target passes 1/1 (13.58 s), exercising
actual keys, Change, cancelled save, SQL Date/time persistence and read-only
refusal. App builds. Regional Access date masks and datasheet keys remain open
in this increment; full-suite/package baseline remains 8dc6afa.


## Datasheet clock keys and keyed cell restoration (2026-11-03)

Forms and native editable datasheet text cells share one Qt clock-key mapping.
The table view starts editing the selected cell; an already open delegate editor
preserves the caret/selection. Ctrl+S retains existing validation/manual-submit
behavior and persists the actual inserted value. Read-only/non-text editors do
not mutate. ISO date/whole-second time formatting remains bounded.
Saving a table now restores the selected existing record/column by its complete
primary key after model reset, including when sort order moves that record.
Search is bounded to one million fetched rows; absent/NULL/new-generated keys
and complete large-table/no-key selection semantics remain open.
Main-window regression passes 1/1 (1.65 s), proving real date/time keys, persisted
SQL values, partial replacement and keyed restoration as sorting moves the same
record twice. The shared-helper form layout target also passed in the preceding
integration run. App builds; existing targets only. Last full suite/package/hash
baseline remains 8dc6afa; no complete datasheet/regional-format parity claim.


## Datasheet previous-record value key (2026-11-03)

Ctrl+apostrophe in the native table view copies the same column from the
immediately preceding displayed model row into the current manual-submit draft.
Checked Currency/date/Boolean conversion and independent SQL NULL preserve the
supported field types. Existing drafts are retained; SQL is not submitted.
First-row/no-current, hidden source/target, generated/read-only and binary
contexts do not mutate. Active text-editor insertion/caret behavior, filtered
multiuser record identity and complete Access keyboard parity remain open.
The main-window test verifies actual key dispatch and unchanged SQL before Save;
the Currency target verifies high exact Currency, Date, True stored as -1, NULL,
AutoNumber/BLOB refusal and actual persistence. A focused two-target run passes
2/2 (1.95 s); final typed case passes 1/1 (0.40 s). No new targets.
Full suite/package baseline remains source 24854bf (48/48, 86.21 s), privately
published as 33981e26e528c0d708ba2a2f3be265aedf3a01ea with identical source tree
caca8e5ef7c1de87a10390a3b14d7272a700c895. This key increment is focused-verified.


### Previous-record key inside a native text-cell editor

The native QLineEdit delegate also accepts Ctrl+apostrophe: it replaces the
current field buffer with the checked prior-row value and refreshes the editor.
This command intentionally replaces an unfinished text entry. Read-only/binary/
generated and hidden prior-row contexts retain their guards. The value remains
in the model's manual-submit cache until explicit Save.

Untouched editors now close without writing an empty string over SQL NULL,
including normal Qt delegate submission and the explicit finishEditing path.
Explicit user typing followed by deletion still requests empty text for a text
field. A shared editor-change check distinguishes these cases. The existing
Currency target proves editor key dispatch, NULL retention and explicit empty
text through actual SQL persistence; main-window/Currency checks pass 2/2
(2.22 s). Full suite/package baseline remains 24854bf, as above.


## Native datasheet F2 and Shift+F2 (2026-11-03)

F2 opens an editable table cell with a caret at the end. Pressing F2 in the
native line editor validates its field into the manual-submit cache and returns
to table navigation; invalid input retains the editor and its text. No SQL is
submitted. The focused F2 increment passed the existing main-window/Currency
targets 2/2 (1.88 s), including actual arrow navigation and invalid Currency.
Microsoft documents the [F2 editing/navigation distinction](https://support.microsoft.com/en-au/accessibility/access/keyboard-shortcuts-for-access);
that documentation does not establish complete Access 2003 parity.

Shift+F2 opens a real native text Zoom dialog for a supported table cell or its
active text editor. OK returns a field draft, Cancel preserves the prior value.
Read-only view contexts display text without write controls; unsupported binary
values are refused. An untouched dialog retains original line endings and NULL
semantics. Editing in the multiline dialog uses Qt paragraph/line normalization.
The dialog guards destroyed owners and invalidated model indexes across its
nested event loop. Native form TextBox support was added in the following increment; all Access
Zoom formatting options remain open. The final main-window Zoom integration passes 1/1 (1.56 s), exercising Cancel,
multiline values, unchanged CRLF and view/editor mode transitions. Offscreen
synthetic modal closure explicitly reactivates the main window in the test.
The rebuilt complete desktop suite passes 48/48 (86.44 s), Debian contents/
permissions/Build-ID/pinned SQLite checks pass and four original hashes match.
GUI-free core remains checked at 1/1 (2.63 s); subsequent edits are Qt-only.


## Native form TextBox Zoom and DoCmd.RunCommand (2026-11-03)

Shift+F2 also opens the shared text Zoom dialog for a native form TextBox.
The result uses the existing edit buffer, checked writable-control path, Change
binding and deferred BeforeUpdate/save. Opening the child dialog suppresses only
that field's automatic editingFinished commit while it owns the Zoom dialog;
it does not set the form-wide loading flag across a nested event loop. Cancel
and readonly display preserve the prior buffer; disabled/locked or unsupported
contexts retain their guards. Changed control state is checked again on return.
Native execution lifetime protects a form closed during the nested loop.

DoCmd.RunCommand acCmdZoomBox uses the same native operation through the active
document resolver. The [AcCommand enumeration](https://learn.microsoft.com/en-us/office/vba/api/access.accommand)
defines acCmdZoomBox as 179. An unsuitable active control returns error 2046;
this is not simulated SendKeys or a silent successful command. ComboBox/memo-specific Windows formatting and complete Zoom parity remain open.
Application.RunCommand now forwards the same implemented command subset, with
required/named Command argument binding. Unknown options remain error 3251;
bare unqualified RunCommand and the complete AcCommand set remain open.

The existing layout target passes 1/1 (14.08 s), including readonly Zoom, actual
Change dispatch, cancelled BeforeUpdate, later SQL persistence, interpreted
DoCmd execution and unavailable-control error 2046. Full suite/package baseline
remains local 2fcaf98 / private API ab5e6cd (48/48, 86.44 s); this form/runtime
increment is focused-verified. The GUI-free rebuild/core passes 1/1 (1.53 s).
After Application.RunCommand forwarding was added, the final existing layout
target passes 1/1 (14.90 s), including actual interpreted named-argument
Application execution and unavailable-control error propagation.


## Native field navigation and retained invalid input (2026-11-03)

Ctrl+End completes bounded query fetching before moving to the final field of
the last record. It refuses the supported cell budget instead of silently
selecting the end of Qt's initial fetch batch. Ctrl+Home retains normal native
first-record/first-field navigation. Active edits are validated first.
Tab, Backtab/Shift+Tab, Return and keypad Enter now validate into the field cache
before Qt closes a native delegate editor. Rejected Currency/type input stays
visible and focused. Valid input follows Qt field navigation while SQL remains
unsubmitted. Shared native editor commit logic also serves explicit Finish/F2.
Mouse/focus-out cancellation, all Access navigation policies and exact keyboard
parity remain open; this increment does not claim to implement them.
Existing main-window/Currency targets pass 2/2 (2.01 s): actual 300-row fetching,
Ctrl+End/Home, rejected keys including both Shift+Tab encodings, valid Tab cache
updates and unchanged SQL until explicit Save. No new targets. Full suite/package
baseline remains local e15ff33 / API c381897, 48/48 (88.41 s); this increment is
focused-verified. Theoretical checklist: 279 checked / 70 open scoped points.


## Native mouse validation and datasheet context menu (2026-11-03)

A normal native editor-close request now validates the field before disposal.
Rejected input stays alive, and mouse selection/focus returns to its original
cell after the transition. Escape's explicit RevertModelCache remains a discard
operation; model destruction/reset can still invalidate an editor. The mouse
loss was reproduced before the fix. Complete inter-window/focus policy parity
remains open.
The table view also has a real native context menu for Copy, checked range Paste,
text Zoom, record/column/all selection. Right-click within an existing selection
preserves it. Paste is enabled only for its supported clean editable target and
text clipboard; keyboard-triggered context menus anchor at the current cell.
Actions call the existing checked native operations; cut/range delete, filter,
all Access context commands and pixel/menu parity are not claimed.
Existing main-window/Currency targets pass 2/2 (2.25 s), including actual rejected
mouse navigation, retained editor/focus/current cell, Escape regressions and
real popup action dispatch into quoted TSV clipboard with dirty Paste disabled.
Last full suite/package remains e15ff33 / API c381897, 48/48 (88.41 s). These
Qt view increments are focused-verified, with the same existing 48 targets.
Theoretical checklist: 281 checked / 70 open scoped points.


## Native table Find keyboard routes (2026-11-03)

Ctrl+F opens the actual table's modeless literal-text Find dialog from navigation
or the native cell editor. Shift+F4 repeats its prior search and wraps in view
order. The root Edit menu and native DoCmd/Application Find/FindNext use the same
paths. Field validation, checked record saving, readonly access, fetch budgets
and lifetime limits are documented in TABLE_FIND_RUNTIME.md.

## Native table record Save keys (2026-11-03)

Shift+Return and Shift+keypad Enter now invoke the real table Save button path
from the view and its child cell editors, alongside Ctrl+S. Active editor
validation precedes transactional submission; invalid drafts remain protected.
Current primary-key/column restoration uses the existing native Save helper.
Readonly pages retain their disabled Save policy. This extends the existing
form shortcut to native table pages; it does not establish complete datasheet
key or Access event/error-priority equivalence.

Table Shift+F9 now shares active-table DoCmd.Requery; see
TABLE_DOCUMENT_RUNTIME.md for reload, draft and record-position boundaries.

## Native datasheet clipboard key alternatives (2026-11-03)

Ctrl+Insert shares the table grid's checked Ctrl+C TSV copy route, including
readonly selection. Shift+Insert shares checked Ctrl+V rectangular paste, with
typed preflight and no SQL submission. Actual QLineEdit cells keep Qt's native
text shortcuts; no row/range Cut or full Access key equivalence is implied.


## Native TextBox mouse events (2026-11-04)

Under existing F058/F148, imported and owned native form TextBoxes now execute
bound Click handlers after native editor mouse release, preserving handler-driven
cursor/selection changes without committing edits merely because of a click.
A normal left click dispatches once; right clicks do not dispatch Click. The
existing cancelable DblClick binding remains before native word selection, and
its second release does not generate an additional TextBox Click.

SaveAsText OnMouseDown/OnMouseUp metadata is retained. Actual TextBox mouse
handlers receive Integer Button (left=1/right=2/middle=4), Integer Shift
(Shift=1/Ctrl=2/Alt=4) and Single X/Y in the renderer's 96-dpi Twip coordinate
space. Unmapped extra buttons return unsupported 3251. Bound event functions
continue through the existing expression runtime. Failed procedures stop the
remaining click dispatch and retain native event diagnostics. Closed documents
are guarded through native execution/disposal scope.

The existing GUI case verifies MouseDown/MouseUp/Click order, actual typed
coordinates/modifiers, a VBA-driven cursor reset, unchanged record dirty state,
right-click exclusion and cancelable double click. Targeted GUI/layout 2/2
(11.43 s) passed before the final extra-button guard. Full validation follows.
No new CTest targets or fixed-catalog IDs. MouseMove, other control/form mouse
events, complete focus sequencing, custom scale modes and Windows Access event/
rendering oracles remain open; this is not complete mouse compatibility.

Public references: [TextBox.DblClick](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.dblclick),
[TextBox.MouseDown](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.mousedown)
and [event ordering](https://support.microsoft.com/en-us/office/order-of-events-for-database-objects-e76fbbfe-6180-4a52-8787-ce86553682f9).

Completion: desktop 48/48 (79.27 s), freshly rebuilt GUI-free core 1/1
(1.56 s), Debian package payload/permissions/Build-ID/pinned SQLite and all four
original fixture hashes pass. Fixed 456 entries and 48 CTest targets unchanged.


### Follow-up: native button mouse dispatch

Command/Toggle buttons and standalone CheckBox/OptionButton controls now use the
same typed MouseDown/MouseUp binding as TextBoxes. MouseUp runs before native
button activation; handler failures clear the pressed state and stop that click.
Native button double-click dispatch avoids a fabricated second MouseDown.
Option-group member mouse dispatch is excluded pending complete group semantics.
Owned native form action buttons retain declared MouseDown/MouseUp procedures
alongside their actual generated or user Click procedure.

The existing stored-form GUI case writes a field in MouseUp and verifies the
subsequent real Save action persists that exact value. Existing AllowEdits GUI
writes an actual SQL down/up/click trace while a read-only checkbox leaves its
bound record unchanged. Final targeted GUI/layout 2/2 (11.23 s) pass, with no
new CTest target or catalog ID. Last full desktop 48/48 (79.27 s) and fresh
GUI-free core (1.56 s) precede this GUI-only follow-up. Full focus/group/move/
scale/Windows event parity remains open. Fixed 456 entries remain unchanged.

Button follow-up packaging: Debian payload/permissions/Build-ID/pinned SQLite
and all four original fixture hashes pass. Full desktop suite last passed on
the preceding TextBox commit; final button changes passed targeted GUI/layout
2/2 (11.23 s). The test target inventory remains 48, fixed work catalog 456.

### Live mouse event bindings and standalone button movement

In native Form view, `OnMouseDown`, `OnMouseUp` and `OnMouseMove` are now
readable/writable String properties on the supported TextBox, CommandButton,
ToggleButton, standalone CheckBox and standalone OptionButton controls. An
empty binding disables only that event; the existing event-binding validator
accepts a procedure, macro or expression. A fresh binding is read once per
actual event. Thus changing OnMouseUp in MouseDown affects the subsequent
release, rather than rerunning or replacing the current handler. The existing
record-context restrictions (linked, closing or reentrant record command)
remain explicit. Runtime changes do not rewrite the saved form definition.
Setting OnMouseMove enables native mouse tracking; clearing restores the
widget's prior tracking setting.

The supported standalone buttons now dispatch genuine MouseMove through their
actual Qt widget with the same Integer Button/Shift and Single coordinate
arguments as TextBoxes. The native button's normal movement/pressed behavior
is retained; the callback does not fabricate movement or change a record.
Native authoring retains declared MouseMove procedures on these supported
controls, including generated action buttons. Previously supported down/up and
click ordering and double-click guard are retained.

This scope does not claim form/section/canvas motion, attached labels,
combo/list viewport events, option-group member events, mouse capture across
controls, right-click macro cancellation, Windows DPI tuning or the Access 11
full event-order oracle. Unsupported controls refuse the dynamic property
rather than silently accepting a nonfunctional binding.

Access 2003 references: [MouseDown](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211416(v=office.11)),
[MouseUp](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211421(v=office.11)),
[MouseMove](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211419(v=office.11)),
[OnMouseDown property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213958(v=office.11)) and
[OnMouseUp property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa213960(v=office.11)).

Native regression coverage extends the existing form-event suite with actual
VBA-driven enable/disable, changed release binding, Null/unsupported-control
refusal, reopening unchanged saved layout, exact SQL event order and unchanged
record data. Mouse movement on a standalone CheckBox, OptionButton and
ToggleButton checks the real native widget, typed arguments and unchanged
checked states. The existing authored-form case now checks actual standalone
CommandButton and generated Save-button MouseMove bindings, while preserving
the TextBox, silent control, error and close cases. Fresh Release production
libraries, the complete `testFormEvents()` function and the exact authored
mouse exercise run locally offscreen; all pass. Core tests pass and all four
historical fixture hashes are unchanged. The full CI matrix remains separate;
no new test target or broad catalogue completion is claimed.

### Member mouse events, separate from option-group Click

The archived Access 2003 MouseDown/MouseUp/MouseMove references include option
buttons, check boxes and toggle buttons. Click, by contrast, belongs to the
option group when one of its members is activated. Native Form view now proves
an existing OptionGroup parent for these member widgets before installing their
own mouse bindings. These bindings have the same live VBA property behavior
and typed coordinates as standalone controls. In particular, a member's
MouseDown runs on the actual press, and MouseUp precedes the base release;
neither is synthesized by group Click. The group still follows its original
native value/BeforeUpdate/AfterUpdate/Click path, including the previous
validation and same-choice behavior. Native authored option-member procedures
now retain their declared MouseDown/MouseUp/MouseMove bindings; a member Click
procedure is not automatically bound as a separate group activation.

The companion native test separates right-button press/release (child hook,
no group update/Click or row write) from an ordinary changed selection (member
down/up before group validation; real save) and a canceled group change (no
after-update/Click or row write and Undo restores the previous value). It also
changes the member property through actual VBA. The unchanged original
`frmArtikel` search-mode test is executed from the historical corpus and
matching Access 11 handoff. The three original article-name, EAN and supplier
MouseDown handlers must switch visible/enabled controls before release changes
the option-group value; the actual imported article rows remain byte-for-byte
unchanged under the typed row digest. The known absent linked child is not
invented. This does not claim group-frame mouse events, capture across controls,
full original article editing, precise Access11 same-choice or focus ordering,
or an independent Windows oracle.

References: archived Access 2003 [MouseDown](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211416(v=office.11)),
[MouseUp](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211421(v=office.11)) and
[Click](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211343(v=office.11)).

Validation: full native `testFormEvents()` companion and core tests pass on a
fresh Release build. The pinned exact Access 11 handoff SHA and all member
hashes verify; the genuine 29-table project opens the unchanged `frmArtikel`,
all three actual member MouseDown procedures complete successfully, and the
article row digest remains unchanged. The existing original cash-float Cancel,
synthetic-authenticated positive/negative Currency bookings and rollback also
pass in the same exact-source diagnostic. Historical fixture hashes remain
unchanged. Full Linux matrix verification is separate.

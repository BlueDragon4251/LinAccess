# Native free form authoring

The existing form designer accepts a blank record source and zero selected bound
fields. Blank forms and bound forms containing only custom controls can be saved
as actual native project objects. A blank source is labelled Ungebunden rather
than an unavailable data source; it does not invent database records or expose a
new-row cursor. Existing bound field authoring remains available.

Steuerelemente opens a real property editor for up to 128 extra TextBox, Label,
CommandButton, CheckBox, ComboBox and ListBox controls. Names, captions,
ControlSource, twip geometry, list source type/source and an optional click binding
are stored in the native form definition and emitted into the existing native
layout/runtime adapter. Text fields and lists use separate Label controls. The
editor validates the complete draft before accepting it, keeps invalid edits in
the dialog for correction, and cancels without replacing the parent draft.

Controls support actual unbound input, calculated expressions, existing source
field bindings, list SQL/Value List rows and the existing native event/VBA path.
An empty click binding automatically uses a matching control-name procedure when
present. Existing supported Change/update/key/mouse procedures are also bound by
name; an explicit click macro/function uses the existing binding validator.
New controls use native identifier names (up to 64 characters). Duplicate names
or event prefixes, generated button names, missing/ambiguous source fields,
unsupported properties, noninteger/out-of-bounds geometry and unsupported source
kinds fail explicitly. Bound fields remain limited to 255. No unsupported control
kind, external callback or arbitrary Access layout behavior is synthesized.

The actual new controls and their properties participate in the form designer's
Undo/Redo and saved-baseline tracking. Authoring saves only the native project
object, preserving imported-original VBA bytes separately. Existing imported
SaveAsText and private original databases are not rewritten by this feature.

This is a native property editor, not complete Access WYSIWYG/toolbox, drag/resize,
container/subform/option-group/custom-control creation, full list-header/callback editing,
font/theme/property inheritance or Windows event/rendering parity. Read-only query
forms retain the existing bounded write policy; this feature does not make them
editable. Full F080/F081/F083/F148/F155 requirements remain open.

The existing GUI fixture creates a real unbound form through both dialogs,
corrects a rejected duplicate name, uses Undo/Redo, reloads the saved project
object and drives actual text/calculated/label/button/checkbox/combo/list widgets.
Its native click writes a real isolated SQLite record and requeries the list;
independent SQL verifies that effect. A blank zero-control form is also decoded.
Final targeted validation is recorded in handoff/progress, without new CTest IDs.

Literal bracket/equals/outer-space field bindings are covered in
LITERAL_CONTROL_SOURCE_BINDINGS.md.

## Authored multi-column lists

The property editor also stores ColumnCount (1–255), BoundColumn (0–ColumnCount)
and ColumnWidths. Zero selects the native row index; other bound columns are
one-based. Widths use semicolon-separated twips or cm/mm/in/pt, including hidden
zero-width columns. Design-time validation and runtime rendering share the same
actual parser; the native authoring path rejects excess width specifications and
non-list controls with nondefault list metadata. Existing definitions without
these properties retain their one-column defaults.

The existing GUI/layout bundle passed 2/2 (13.83 / 12.51 seconds): an authored
combo displays beta while returning its separately hidden value 2; an authored
SQL list hides the first column and selects the actual computed second value 34
after the real button wrote 17. Save/reload, actual item models and mouse selection
are used. No new CTest, full Windows/original-workflow/full-suite or refreshed DEB
proof is claimed. F080/F083/F162 remain broad open requirements.

## Authored defaults, textbox formats and password masks

The control editor stores literal DefaultValue, TextBox Format and InputMask.
Default preflight and actual initialization share the same native literal parser:
finite numbers, quoted strings, Null and English True/False/Yes/No, optionally
prefixed with =. Defaults are capped at 255 UTF-16 units and are refused for
labels/buttons/calculated controls. Unsupported computed defaults are not executed
by the designer. Imported/runtime default behavior remains the existing bounded
contract (CONTROL_DEFAULT_RUNTIME.md).

Format and InputMask apply only to TextBox. Format metadata has the existing
1024-unit limit; full mask semantics are checked when an actual value is formatted,
not by inventing a validation value. InputMask accepts blank, Password or required-digit validation (0 tokens, optional trailing 9); other
patterns remain an explicit boundary. Echo and user-entry validation do not
change the raw Value written by VBA. The existing CONTROL_FORMAT_RUNTIME.md and
PASSWORD_INPUT_MASK.md limits still apply.

The existing GUI/layout bundle passed 2/2 (14.98 / 12.78 seconds), covering actual
creation/save/reload, initial numeric/Boolean defaults, zero SQL insertion from
defaults, computed padded display versus numeric Value, masked display versus
actual technical text and the subsequent real VBA/SQL/list interaction. No new
CTest, core/Windows/original/full-suite/installer execution is claimed. Full
F015/F071/F080/F081/F115 requirements and catalog totals remain unchanged.

## Authored state and tab order

A selected-control panel stores Visible, Enabled, Locked, TabStop and TabIndex.
The actual saved layout applies them through the existing native state/focus
implementation. Locked authoring supports TextBox/ListBox/ComboBox/CheckBox/OptionGroup and proven linked Subform controls;
labels have no tab controls. Boolean and integer ranges are checked before save.
Type changes display only meaningful state settings. Existing controls without
these fields retain the prior defaults. Equal tab indexes keep native stable
layout ordering; full Access automatic renumbering/event equivalence is open.

The existing layout/GUI bundle passed 2/2 (12.28 / 14.29 seconds). The actual
created/reloaded form has a hidden disabled label, locked masked textbox, excluded
tab stops and a real keyboard Tab transition from text input to its configured
combo target. Existing default/format/multicolumn/SQL checks remain in the same
fixture. No new test target, full-suite/original/Windows/installer run is claimed.
F080/F081/F104/F148 and catalog counts remain unchanged.

## Authored typography and colors

Real Qt font/color dialogs store the chosen font family, integer point size 1–127,
weight 0–1000, italic/underline and RGB foreground colors. Supported TextBox/Label
backgrounds additionally store RGB color and opaque/transparent BackStyle. Other
background adapters remain disabled/refused. Standarddarstellung removes these
overrides. Font/color properties are validated before storing the native object.
No Windows font/weight/pixel equivalence is implied; Linux font availability and
Qt substitution remain relevant. The requested face resolves without a retained
named regular style overriding weight/italic.

Modal choices retain their persistent target and restore that selection/focus on
return, including cancellation. This prevents following choices from reaching a
previously focused control row. Metadata is merged again after the modal choice.
The existing GUI fixture uses actual font/color dialogs and real mouse clicks,
then Save/Undo/Redo/reload, live palettes, transparency and QFontInfo to verify the
actual resolved face. It selects an actually installed bold/italic face; assuming
that the initial family offered that face was an invalid test setup.

Final GUI 1/1 (14.70 s) and layout 1/1 (13.09 s) passed. Earlier GUI diagnostics
found the unsupported test face and modal focus restoring another control row;
those specific paths were corrected and only the failed GUI target repeated.
The live palette/typeface checks are not a Windows rendering or physical desktop
screenshot proof. No new test target, catalog ID or full-suite/original/core run
is claimed. F080/F081/F148 remain open.

## Alignment, Tag and long property editing

The state panel stores Tag with the documented 2048-character authoring limit.
TextBox/Label support native General/Left/Center/Right alignment in the style
panel; unsupported control contexts and distributed alignment remain refused.
Tag is independent metadata and does not change Value or save a record.
Reference: [TextBox.Tag](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.tag).
This is a documentation reference, not a fresh Windows Access execution oracle.

The actual table delegate permits the generator's bounded 65536-unit property
texts instead of silently inheriting QLineEdit's 32767-unit edit limit. Existing
per-property limits (names, defaults, formats, Tag etc.) still apply at acceptance.
The existing fixture edits a 33000-character caption through the real delegate,
appends a character, saves/reloads the form and checks all 33001 characters. It
also checks actual center/right widget alignment and runtime Tag reads. The
offscreen fixture explicitly activates its modal editor before checking keyboard
focus; selecting a model cell alone is not an actual focus transition.

Final GUI 1/1 (14.11 s) and prior layout 1/1 (12.81 s) passed. Only the failed GUI
path was repeated while correcting that test focus setup. No new CTest, Windows/
physical desktop/original/full-suite/core/installer run is claimed. Full F050/
F080/F081/F148/F155 remain open; catalog totals do not change.

## ControlTipText authoring

The selected-control property panel now offers a 255-character, single-line
`Hinweistext (ControlTipText)` for the supported native control types. Each
row stores the independent optional `control_tip_text` design value; the
native serializer emits the ordinary Access ControlTipText property with
literal quoting. Other row properties and tags remain independent. Switching
to a control type without this property disables the editor, and switching
back before saving restores the row draft. An unsupported final type does
not receive the property. Unchanged older designs and empty tip values
need no generated property.

The actual control editor, checked native design catalog save and reopened
Form view verify multiple independent Unicode/quoted tips, 255-character
capacity, cancelled changes, clearing and persistence after a separate
database connection reopens the project. This covers authored additional
native controls; it does not edit imported original layouts, author the
default control style or add an unrestricted Access property sheet.

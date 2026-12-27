# Classic native interface

The GUI starts with Qt's portable Windows widget style when available. Menus,
buttons, tables, dialogs and toolbars remain actual Qt widgets with their existing
SQL/VBA behavior. The classic application font is eight points, using installed
Tahoma when available and otherwise the existing family. No Microsoft font is
bundled. This is a native classic baseline, not a pixel-exact Access-2003 shell,
Office command-bar model, MDI reproduction or verified Windows screenshot match.

**Ansicht → Klassische Oberfläche** switches between the classic style and the
original application style/palette/font. The choice persists as ui/classicStyle
in the normal per-user QSettings configuration. An unavailable Qt Windows style
leaves the existing style active and disables the action. No Windows runtime,
Wine, COM or new application dependency is involved.

Unspecified form canvas backgrounds inherit the application Window palette, so
the surface changes with the theme. Explicit section/control colors retain their
source values; report paper remains white. Complete runtime re-evaluation of all
imported system colors and arbitrary report styling invalidation remain open.

Validation uses the existing GUI cases under QT_STYLE_OVERRIDE=Windows, including
actual transparent/opaque composites, navigation, events and report pages. Six
prior assertions used a fixed Fusion gray; their transparent-surface expectations
now follow the selected Window palette, while explicit RGB checks remain fixed.
A real application startup smoke uses isolated XDG configuration/data directories.
No extra CTest target or work-catalog ID was introduced.

## Compact form navigator

Form/report record navigation and filtering use two compact rows. The
record selector and save button remain together; the filter editor and filter
toggle remain visible on their own row. Object names, signals, record save,
filter behavior and keyboard handling stay unchanged. The selector and filter
have explicit accessible names.

A local Debian 13/Qt 6.8.2 offscreen check found an actual 525-pixel minimum
width from the previous single row, blocking the unchanged MoveSize macro's
500×350 normal form. The compact layout preserves the existing window
constraint check and permits the requested size without clipping controls.
The existing MoveSize test verifies the exact frame and all four controls'
visibility/bounds, plus rejected tiny dimensions and popup placement.
Both existing desktop CTests passed (mainwindow_documents 23.41s,
access_2003_layouts 20.97s); app built. No new catalog point or Windows
rendering parity claim.

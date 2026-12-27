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


## Existing projects and Linux file launch

The actual application accepts one existing .linaccess project path on the
command line (or --open PATH); the packaged desktop entry uses %f and
registers the application/x-linaccess-project MIME glob. No default
association is forcibly set. --check-project PATH is a read-only native
catalog diagnostic with a meaningful exit status. Missing, non-SQLite,
wrong-format or incomplete native catalogs are refused, without creating
a file. A file-manager launch requires the three existing native catalog
tables with matching physical columns/key shapes, including the archive
unique index; it does not initialize arbitrary plain SQLite databases.
Manual File → Open still permits explicitly selected existing SQLite
files, including an empty existing database, and initializes missing
catalog tables together in a savepoint. Conflicting reserved catalog
shapes are refused before closing the current project.

New creates a file exclusively only after the current project's document
close was accepted, refuses existing files or symlinks, and appends the
native suffix when absent. Existing-file opens use SQLite URI mode=rw
to forbid creation by the Qt driver's normal create-if-missing mode.
The encoded physical path is checked against SQLite's database_list;
the logical local pathname is retained for CurrentProject.FullName and
existing document identities, including filenames containing spaces,
percent, question mark or hash. The actual live schema is rechecked
after connection. A failed physical open after close clears the stale
project presentation. This is format validation and normal application
protection, not cryptographic authenticity or sandboxing of a selected
database.

Native AutoExec is suppressed on the external file launch (the status
explicitly says so). A user can deliberately reopen a trusted file from
the normal in-application Open command, preserving the existing Shift
bypass and normal startup semantics. No imported macro is executed or
file modified by the read-only CLI diagnostic.

Local current app and the existing actual mainwindow_documents target
passed (24.15 s), including full file-manager-mode open, unchanged original
file, invalid/missing refusal without replacing the open project, ordinary
SQLite versus native schema checks, URI special characters, and the real
native AutoExec bypass followed by usual in-app behavior. A DEB was built
and its MIME/desktop entry, package layout, Build-ID and SQLite 3.54.1
checks passed. The local DEB dependency record had previously named only the
SQLite plugin and MDBTools; direct Qt Widgets, PrintSupport, SQL, QPA, zlib
and MIME runtime dependencies are now also explicit and checked. The
extracted binary's CLI diagnostic and offscreen Qt
launch held the original file unchanged, with bad/missing paths refused.
The local execution environment could not establish an X11 listening
socket; the existing CI package workflow adds a disposable Xvfb check
of the actual installed executable's mapped project window and unchanged
synthetic source file (with a deliberate would-write AutoExec).
The first CI run (52082815105) passed all 49 existing tests on each
Linux distribution and the package/backend checks, but did not find the
installed project's mapped window using the legacy X11 title search.
The smoke now reads the UTF-8 EWMH title and matches the launching process
PID, still requiring an independently observed IsViewable map state; on
failure it prints only the isolated synthetic X11 window diagnostics.
The corrected check passed in CI run 52086077488 on Ubuntu 24.04,
Debian 12 and Debian 13, with all 49 CTests on each distribution. Both
synthetic projects had their actual installed process's visible window
verified and remained byte-identical. A real desktop file-manager click,
default-association selection and Windows file-format parity are still
separate acceptance cases.

## Authoring a native multi-object project

A physical conventional `id` field is now offered in the Formulardesigner
instead of being excluded from its field list. For a new form it is
initially unchecked, so existing defaults are unchanged. Authors can
select it and save that selection; real AutoNumber fields remain
read-only in the bound runtime. The normal design, caption and geometry
undo/redo tests still exercise the actual designer.

With a saved native query selected, **Ansicht → Abfrage als
schreibgeschütztes Datenblatt öffnen** opens its data in a separate
document using the existing read-only query-object path. It requests
declared parameters, does not create a result tab on cancelled input,
and rejects action/make-table queries before execution. Double-click
or Enter now opens a saved SELECT as a data document: editable only
when the existing physical-table/projection proof succeeds and no
parameters are required; otherwise read-only. Action or unsupported
queries open the editor without execution. The navigator context menu
and View menu expose design and explicit read-only data views, with
normal pending-record validation before switching. Imported query
artifacts retain their archive details; the current revision can also
be opened read-only from its context menu. An edited query keeps its
stored name; duplicate names and stale SQL drafts are rejected.
Parameter prompts recheck the project and source revision before
execution. This is not general updatable-query compatibility.

Native form and report designers distinguish creation from editing a
saved definition. New names cannot silently overwrite a native object
or an archived import, even with a different spelling of letter case.
Stored names remain fixed in design view (rename through the
Navigator); existing run-time documents must close normally first.
Saving validates the exact stored design revision, including older
JSON BLOB rows, before writing. A stale editor remains open so its
changes can be recovered. An explicitly saved, independently validated
report preview page setup is the only permitted concurrent metadata
change and survives the designer save. New report previews cannot use
an existing saved report's name. These guards do not implement general
Access design-view or concurrent editing parity.

The extended existing mainwindow_documents test creates a brand-new
project through File → New and the real native designers, creates two
tables with an enforced foreign key, stores a parameterized joined
query, edits a Currency field through a bound form (including a
cancelled negative update), and saves a grouped report. It closes the
project, reopens it from disk, checks the exact 4004, 2002 and 3003
ten-thousandth units plus the Null and text distinctions, executes the
stored query with its actual parameter dialog, and verifies the
rendered group totals 0.6006 and 0.3003 and report total 0.9009 over
four rows. The automatically allocated ID is visible and read-only.
No imported fixture or direct catalog insertion provides these objects.
The existing mainwindow_documents (23.84 s) and access_2003_layouts
(19.50 s) passed locally. An independent SQLite reader confirmed the
persisted source rows, foreign key and object catalog.

CI additionally supplies that closed synthetic project to the installed
GUI smoke, after the separate would-write AutoExec bypass fixture. The
script checks its project window and SHA-256, then independently verifies
the rows and relationships. Only the DEB is uploaded; the authored test
project stays in the build workspace. This is a bounded native authoring
workflow, not complete Access object authoring, layout, or format parity.

## Native project startup form

**Extras → Projekt-Startoptionen...** permits a project owner to select an
existing native form or clear the setting. The choice is stored as a
versioned, reserved project catalog entry, independently of global
application settings and imported Jet startup properties. Saving validates
the native form and its unambiguous identity; the settings dialog guards
the current project generation and stored revision. Cancel never changes
the choice. Invalid single-entry settings can be explicitly replaced or
removed in this dialog, while ambiguous metadata is refused.

For trusted in-application Open, the defined native sequence is:
validate the startup selection metadata, execute native AutoExec, then
open the chosen native form only if AutoExec completed successfully and
the project and setting are still the same. A malformed setting suppresses
automatic startup and leaves the project open for repair. AutoExec failure
or stop does not proceed to the start form; an invalid, missing, ambiguous
or changed form selection is reported, not silently redirected. Form event
failure is reported separately from opening, and already executed code
is not rolled back or replayed. A normal cancelled form open does not
cause another start attempt. This is a declared native sequence, not a
claim that Access 2003 orders its StartupForm property and AutoExec
identically; original MDB startup configuration is not inferred.

External file launch and Shift bypass still skip both startup lanes.
The package smoke's synthetic fixture now has two distinct would-write
actions, one in AutoExec and one in the configured form's Form_Load.
The actual MainWindow tests author a form, set and cancel preferences,
reopen the project, prove AutoExec then Form_Load through independent
stored row order, verify both bypass paths, refuse a follow-on open after
a failed macro, clear the choice, explicitly repair invalid metadata,
and refuse a stale selection changed by startup code. Locally
mainwindow_documents (27.91 s) and access_2003_layouts (23.36 s) passed.
The rebuilt DEB also passed Build-ID and SQLite backend checks, and its
extracted offscreen startup left both would-write actions unexecuted and
the file unchanged. The updated visible installed-X11 case awaits CI.

## Editing the saved project object catalog

The Navigator can copy own query/form/report designs and rename or delete
own form/report designs, with the same guarded native VBA/DoCmd and macro
operations. See [native object catalog](NATIVE_DOCUMENT_CATALOG.md) for
the bounded same-project scope, query print setup and startup-reference
handling. This does not copy table data or rewrite unrelated references.

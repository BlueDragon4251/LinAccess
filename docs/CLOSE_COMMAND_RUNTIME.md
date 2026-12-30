# Native Close and combo Dropdown commands

The late-bound DoCmd object is available through `DoCmd` and `Application.DoCmd`
in a native document context. Its implemented Close member accepts zero through
three supplied positional arguments: object type, name and save option. acDefault,
acForm, acReport and the three acSave constants are recognized. Names match without
case sensitivity within the same project connection. With no name the active
matching document is used, falling back to the calling document when necessary.
Unsupported object types, missing/ambiguous targets, bad arguments and cancelled
closes fail explicitly. Numeric enum arguments receive checked Long conversion.

Closing uses actual Qt close events and the existing record validation, Unload,
Deactivate and Close lifecycle. Unload cancellation returns VBA error 2501 and
keeps references alive. Recursive close during an already-running close cannot
re-enter the lifecycle indefinitely. Successful closure invalidates native control
and form references and removes the document from Forms/Reports collections.

Save options concern object design, not record transactions: acSaveNo still saves
validated record edits before Unload. This preview has no pending design-edit
session. The command does not implement saving or discarding designer changes.
Omitted positional slots, named arguments, full application-owned DoCmd lifetime,
closing non-form/report objects, all focus/activation corner cases, and full
OpenForm/OpenReport/window semantics remain open. This implementation is not a
complete DoCmd adapter; SetWarnings/action-query warning semantics remain open.

ComboBox.Dropdown uses the real native QComboBox popup. It loads a supported
Table/Query RowSource on first use, preserves typed bound values, and refuses
hidden, disabled or non-combo controls. A native mouse selection is tested against
actual SQL rows. Value-list/field-list sources, complete column presentation,
automatic row-source refresh after every dependent-control change and the complete
Access combo event sequence remain open.

Regression evidence:

- `tests/close_command_tests.cpp`: native form/report selection, cancellation,
  recursive close, reference invalidation, record saving despite acSaveNo,
  numeric/argument failures, active-document close, SQL-backed Dropdown and a real
  mouse selection with a numeric result.
- `tests/original_control_tests.cpp`: the hash-verified original form and original
  module `dbd3623b9404e490a814b70de6318d2c0877969b7feef081696d3e235ae3b427`
  initialize their six previously tested properties; their actual original Close
  button executes unchanged and closes the native form without an error dialog.
  This isolated control/lifecycle test does not provide its original record source.
- `tests/message_box_tests.cpp`: the unchanged original module
  `fa72dad21f4875398da7de601750d963c1d5d1292a36f3db6fbc240ed66959ba`
  executes both missing-input paths. The first opens the actual SQL-backed combo
  after its original dialog; the second focuses the other field. Inputs and rows
  are synthetic non-credentials. This does not establish login/authentication or
  an ActiveX/COM adapter, and no original message/input text is logged.

Stage validation: all 18 CTests passed (61.98 seconds), the GUI-disabled core
build/test passed, a freshly built Debian package matched the current executable's
Build ID and passed content/permission checks, and all four original fixture
SHA-256 checks remained unchanged. Remote distro CI and Windows reference behavior
are not established by these local checks.


The native mouse/Alt+Down popup now performs the same initial source load without
requiring an earlier VBA call (DYNAMIC_COMBO_RUNTIME.md). Draft text and recovery
from a failed source are covered separately from complete Access combo events.

## Programmatic Close of an incomplete new record

The archived [Access 2003 Close method contract](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212263(v=office.11))
distinguishes a VBA Close of a form with an unfilled bound Required field
from an ordinary UI or macro Close. The former may abandon the incomplete
record rather than showing the missing-value error. An explicit SaveRecord
command remains a validation operation.

The native adapter implements this narrowly for a dirty, unsaved new row
of a flat direct physical form: the bound TextBox must still be Null,
with individually proven DAO Required=True, no stored/default value or
default error, not a generated field, and the same loaded physical schema
version, field order and types. There must be no pending DAO editor,
linked/nested form or relevant BeforeUpdate/AfterUpdate, Error, Undo or
close/deactivate handler whose event sequence is unverified. Only a
programmatic DoCmd.Close outside the macro dispatcher enables this
exception. It discards the unpersisted buffer without a physical INSERT;
a complete record follows ordinary save validation, irrespective of the
design-save option. UI close, macro Close, explicit SaveRecord, changed
schemas, unknown fields, existing-row update failures and observed
concurrent/deleted-row conflicts use the existing protected path. This
does not infer the original self-deletion conflict's Access behavior.

The actual Close command regression tests native Required fields and an
inserted existing row, a new bound draft, real VBA Close versus UI Close,
RunCommand acCmdSaveRecord and a real native macro Close, cancellation
and changed schema refusal, and persistence of a complete new record.
The unchanged original Kassa posting probe still reports error 2501 after
its own deletion of a saved dirty row; 19 earlier insertions are observed
only in a disposable transaction that is rolled back. No silent loss
of that conflicting draft has been introduced. The focused real close
regression and five existing local CTests pass (85.20 seconds for the
latter). No live Access 11 event oracle or full Close parity is claimed.

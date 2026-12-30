# Native bounded Form_Error data-event runtime

The archived [Access 2003 Error Event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211376(v=office.11))
describes the Integer DataErr and Response arguments and separates the
form's data errors from ordinary VBA runtime errors. Response defaults to
acDataErrDisplay; acDataErrContinue suppresses the built-in message.

The native form SaveRecord adapter now dispatches the actual bound
Form_Error procedure for two checked SQLite data failures: unique/primary
key constraint (3022) and NOT NULL constraint (3314). It requires the
actual active visible form, an ordinary flat direct-table save, and
a nonempty OnError binding. The failed SQL statement is finished before
the callback. DataErr and Response are Integer VBA values; Response 0
suppresses the default SQL detail, Response 1 preserves it, and an invalid
response is reported as error 5. The neutral unsaved status and the failed
save return remain independent of suppression. The handler may provide a
message or ordinary VBA state, but reentrant record editing/navigation is
guarded; neither automatic retry nor success is inferred. The dirty draft
stays available for correction unless the handler explicitly invokes Undo.
No generic SQL error, VBA error, unknown constraint, direct DAO update,
report, linked/query form or programmatic close Error binding is inferred
as supported.

The existing actual close/form command regression opens native rows,
attempts a duplicate and a Required-null insert via the real Save button,
checks the typed numbers in unchanged VBA, response suppression/default,
dirty state and unchanged physical row count, verifies ordinary VBA Err.Raise
does not dispatch Form_Error, and refuses an invalid Response 2 without
losing the draft. The focused real regression and five local CTests pass
(90.71 seconds). This is a bounded native data-event implementation, not
a full Access 2003 error/response/undo execution oracle.

The form designer also saves a named macro in OnError. The live form
property supports reading and changing the binding in an ordinary direct
form context, consistently with the [OnError property
documentation](https://learn.microsoft.com/en-us/office/vba/api/access.form.onerror).
A named macro or function expression uses the existing noncancellable
event dispatcher; its result does not supply a synthetic ByRef Response.
The standard default error remains. In an explicit Form_Error event
procedure, [Me.Undo](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221630(v=office.11))
may discard the rejected draft, respecting the native OnUndo cancellation
guard. Nested Undo and reentrant SaveRecord remain refused, and the original
save still returns failure. A cancelled OnUndo keeps the draft intact.

The focused native regression verifies real duplicate/required failures,
macro and expression bindings, explicit Undo and cancellation, and row
integrity. The native designer regression verifies persisted OnError
metadata and reopening the saved form. This does not claim Windows
Access 2003 event ordering or general Error-event parity.

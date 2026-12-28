# Native DAO optimistic record conflicts (Access 2003 scope)

The maintained Microsoft DAO [Edit](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-edit-method-dao)
and [Update](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-update-method-dao)
references describe comparing the pre-edited record when optimistic locking
is used. The archived [Access 2003 RecordLocks property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173227(v=office.11))
also describes optimistic conflict detection on forms. This increment
implements the bounded native DAO recordset portion; it does not claim
Jet page locking or complete native form conflict-dialog behavior.

Native editable table/dynaset Recordsets retain the physical row identity,
stable bookmark token and raw observed row at Edit, separately from the
mutable pending edit. Update compares all the observed physical fields
in the same SQLite mutation statement as the row identity and existing
query membership condition. NULL, exact SQLite storage class, and
binary-collated value equality are used so an external case-only Text
change under NOCASE, a NULL versus empty string change, or a binary change
cannot silently be overwritten. Empty Text/BLOB comparisons use typed
SQL empty literals rather than the QSQLITE binding of a null-backed empty
container, preserving the original zero-length BLOB versus actual NULL.
A no-change Update also checks the
observed row. Successful updates retain existing bookmark/LastModified,
AutoNumber, pending-edit, transaction and native Currency behavior.

A stale or missing observed row fails with native error 3197 before a
write, retaining the pending Edit buffer for inspection or CancelUpdate.
Deleted cursor positions still use the existing 3021 behavior. Delete
requires the currently observed physical values to match before marking
any peer cursor deleted. CancelUpdate and explicit Requery allow the
caller to see the current source, not a silently retried write.

For editable query projections only the proven projected physical fields
can be compared, and the UPDATE changes only explicit fields. Unseen
columns are neither invented nor overwritten; an external change in an
unseen field is outside the projected conflict check. Native row identity
and projection guards still apply. The model detects value changes, not
an invisible change/revert to identical values or an external deletion
and recreation with completely identical identity and values.

`LockEdits=False` is the supported native optimistic behavior for ordinary
native table/dynaset Recordsets. `dbOptimistic` (3) is accepted as an
explicit OpenRecordset LockEdit for those cursor kinds; existing ordinary
and read-only modes remain unchanged. `LockEdits=True` and pessimistic
locking are explicitly refused, not simulated as a held Jet lock.
No exact Access 11.0 error-precedence, lock-page, cross-user refresh or
conflict-resolution dialog oracle is claimed.

The regression uses two separate SQLite file connections and a shared
cursor clone, actual independent SQL readback, typed drafts, no-change
save, stale Delete, aliased projection and genuine VBA. The original source
databases remain unchanged.

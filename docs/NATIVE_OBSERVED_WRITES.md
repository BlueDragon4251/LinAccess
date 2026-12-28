# Native form and datasheet observed-write guards

The archived Access 2003
[RecordLocks property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173227(v=office.11))
describes optimistic change detection for forms when records are not held
locked while editing. LinAccess implements a bounded native write guard,
not Access's exact locking mode, page locks or conflict-resolution dialog.

DAO, editable native table/checked query forms and datasheets reuse the
same exact observed physical-value predicate. The write compares the raw
source values, SQLite storage class, NULL versus typed empty Text/BLOB,
and binary-collated Text, together with the existing proven identity or
query membership. A user's draft cannot silently overwrite a newly
observed external change merely because the same row number/key remains.

- A direct table form now performs the same observed check as the native
  checked query path. The row identity, physical projection and baseline
  are captured before BeforeUpdate; a callback that changes the chosen
  row or source cannot redirect the save. The predicate includes hidden physical values in observed direct table
  rows without itself assigning them. Query forms compare the proven
  projected physical fields only.
- A zero-match save keeps the pending bound draft; it does not dispatch
  AfterUpdate, and the status tells the user to discard/requery before a
  fresh attempt. No implicit forced overwrite or automatic retry.
- Form deletion uses the same observed values and existing membership
  checks before removing a record. If the physical row still exists but
  changed, the native command refuses with 3197; if absent, 3021. Existing
  cancellation, confirmation, transaction/rollback and cursor behavior
  remain. The deletion callback may not silently change the target.
- Native SQLite datasheet update/delete reads the original query model
  row, not the formatted display or pending cache. The entire observed
  physical tuple and a single-match proof participate in the atomic
  statement. This includes ordinary as well as Decimal/Currency tables.
  An ambiguous no-primary-key table with indistinguishable records
  refuses the write rather than changing more than one selected row.
  Failed batch saves retain their pending drafts through the existing
  rollback path. Main-table validation and TEMP-shadow refusal prevent
  a mismatched write destination; insert behavior is unchanged.

This is optimistic value-observation, not a row-version journal: an
external deletion/recreation with the completely identical observed
identity and values or a change reverted before the check cannot be
distinguished. Unseen fields of a proven editable query projection are
not guessed. No claim is made for linked external Jet writes, ODBC,
pessimistic record locks, the Windows Access11 event/error oracle or
full conflict-dialog equivalence.

The native tests use independent SQLite file connections and a real
form/Save button and table model. They exercise case-only changes under
NOCASE, retained drafts, independent physical rows, no AfterUpdate on
conflict, explicit recovery, empty BLOBs, stale deletion, normal
confirmation, and indistinguishable no-PK rows. Original data remains unchanged;
existing data, rollback and identity assertions are preserved. The
existing stale-query-delete test now specifically expects 3197 for a
still-present changed row and independently verifies its external value.

A single-record transactional grid save can refresh its Qt cache row without
refreshing the original query model or discarding other pending rows. The
committed refreshed raw baseline is retained with a persistent model index,
so a subsequent edit of that row uses the new observation even after an
unrelated insert/delete shifts row positions. A full successful reselect
clears these row observations. Current-record identity verification and
Qt refresh use exact raw primary-key values rather than formatted Currency
or Decimal display strings. Tests preserve previous independent pending
rows and include repeated saves of a high exact Currency primary key and
an external change after a successful partial save.
Qt's first edit also receives the physical raw EditRole values when it
captures primaryValues; otherwise a high exact Currency key could be
cached as its formatted decimal text and a later selectRow could refresh
the wrong/empty record. Successful partial refresh now proves that the
raw primary identity still matches before retiring that cache observation.
A committed write whose view cannot be refreshed is reported as committed,
not retried as another mutation.

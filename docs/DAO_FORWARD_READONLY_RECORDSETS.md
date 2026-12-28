# Native Access 2003 DAO single-pass, read-only and open-cursor contracts

- `dbOpenForwardOnly` (8) can open a physical table, supported SELECT or
  parameterized QueryDef through the normal native Database/TableDef/QueryDef
  paths. The returned Recordset is read-only, with typed fields, forward
  MoveNext, positive Move without a starting Bookmark, explicit-size GetRows,
  BOF/EOF and a bounded visited-record count. It rejects backward positioning,
  bookmarks, AbsolutePosition/PercentPosition, Find, Clone, Requery and
  CopyQueryDef for the implemented subset. Normal Close remains available.
  It uses the existing materialized native data buffer, not a streaming Jet
  implementation; precise Windows error numbers, fetch-ahead behavior,
  restart/clone capability and memory/performance parity remain unverified.
- Explicit `dbReadOnly` (4) is accepted as Options or LockEdit, but not both,
  independently of Type. Options 0 and omitted values keep the previous
  default. Other options and locking modes are refused; they are not silently
  treated as an ordinary editable cursor. Named and omitted arguments in VBA
  preserve Missing rather than treating it as Empty. Physical source checks
  and read-only state survive Clone; real write attempts are refused.
- Assigning QueryDef.Parameters(index), Parameters.Item(index), or the
  Parameters collection default index uses the established Parameter.Value
  setter and its identity/generation checks. It does not replace the
  declaration or bypass parameter binding and coercion.
- Database.Recordsets exposes the currently open native DAO cursor objects
  of the same physical project connection. Database/TableDef/QueryDef and
  supported derived OpenRecordset calls register the actual returned
  object, as do clones of registered cursors. Count, zero-based Item,
  unique case-insensitive Name, default index, enumeration and removal after
  Close or last-reference release are supported. Duplicate names require an
  ordinal or already-held object reference; unnamed derived rows have no
  invented name. A weak registry does not keep otherwise abandoned cursors
  alive. Internal frozen form snapshots are not automatically registered.
  Different physical connections remain independent. Exact Access 11.0
  CurrentDb-wrapper ownership/lifetime and duplicate-name lookup behavior
  remain to be compared.

Native tests execute actual VBA over a table and parameterized query,
including high exact Currency, Null, GetRows, navigation and count,
read-only options, distinct clone positions, typed default parameter
assignment, live cursor identity/enumeration/close counts and connection
isolation. Direct tests confirm rejected operations do not write rows,
a later INSERT does not change the existing forward-only data buffer, and
an empty cursor has both BOF and EOF. These are native tests, not an
Access 11.0 reference run.

Contract references (Microsoft's maintained DAO documentation, not a
Windows Access 2003 execution oracle):
[Recordset types](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordsettypeenum-enumeration-dao),
[Move](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-move-method-dao),
[RecordCount](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-recordcount-property-dao),
[OpenRecordset](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/querydef-openrecordset-method-dao),
[Parameters](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/parameter-object-dao),
[Recordsets collection](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordsets-collection-dao).

### Native dynaset and snapshot population

Access DAO distinguishes the number of records accessed from the final
recordset size. An ordinary native dynaset or snapshot now reports Long
RecordCount = 1 on a nonempty open or Requery, 0 when empty, and grows
as movement and GetRows reach further records. MoveLast fully populates
the count; moving backward does not decrease it. FindLast accesses the
end first. The native backing rows remain materialized; this is a
population-count compatibility model, not lazy database execution.

Population is tracked with the native recordset family's stable bookmark
tokens so a clone contributes to the same population without moving its
parent's current record. Independent opens remain independent. Successful
native dynaset inserts increase the accessed count, deletions remove the
deleted identity, and mutation reloads preserve surviving accessed
identities; explicit Requery resets population. An already opened snapshot
does not acquire separately inserted rows until Requery. Native table-type
and frozen form/control recordsets retain their complete materialized count;
forward-only count retains its single-pass behavior. RecordCount is
read-only.

Native integration tests exercise actual VBA and transactions on these
recordsets, movement, GetRows, clone positions, snapshots, changed data,
independent opens and empty results. Existing independent SQL/corpus total
count comparisons explicitly call MoveLast (and MoveFirst when checking the
first row afterward), preserving the same expected total and original bytes.
Exact Access 11.0 comparison for population timing, cursor clones,
PercentPosition on partially populated cursors and concurrent external
mutations is still required. See Microsoft's
[DAO record counting](https://learn.microsoft.com/en-us/office/vba/access/concepts/data-access-objects/count-the-number-of-records-in-a-dao-recordset)
and [RecordCount reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-recordcount-property-dao).
The archived [Access 2003 RecordsetClone reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173229(v=office.11))
also demonstrates MoveLast before obtaining the total RecordCount from a form
clone. Frozen native form and control recordsets still expose their complete
current data membership; their original Access timing is separate.

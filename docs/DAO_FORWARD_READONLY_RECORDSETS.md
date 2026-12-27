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

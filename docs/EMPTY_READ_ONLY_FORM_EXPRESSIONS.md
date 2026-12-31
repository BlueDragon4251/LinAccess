# Empty read-only form control references

Microsoft's [Access conversion notes](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/convert-microsoft-access-tables-forms-and-reports)
distinguish Access 2002 and later from earlier versions: an expression cannot
read a control on a read-only form with an empty record source, rather than
obtaining the earlier Null result. For the bounded native calculated-control
expression lane, a bound control on a loaded form with edits, additions and
deletions all disabled, no source rows, and a known data source now yields an
Error variant. It is not a real field Null and does not fabricate a prior
record. Native error 3251 identifies this unavailable expression value; the
exact Access 11 error number and direct VBA property error behavior remain
unverified, not inferred. Editable forms with a blank new record, a genuine
Null in an existing record, and direct DAO/physical values are unaffected.

An actual Qt form test uses two child forms with real tables, removes and
re-inserts physical records, and proves that the guarded IIf/IsError expression
distinguishes a read-only empty child from an existing Null and an editable
empty child. This is not a Windows event-scheduling oracle.


## Exact original Kassa evidence

The actual original `ufrmBon` is read-only (deletes, additions and edits
disabled), bound to `qryBon`. The unmodified parent expressions
guard its receipt number and record indicator with IsError. On the exact
pinned Access 11 handoff, the native OP payment originally failed at line 507
with 3075 after the nested basket Requery produced Null. With the documented
expression boundary, the original calculated receipt instead produces its
own fallback -1 and the record indicator becomes zero. The basket cursor is
genuinely empty. The source progresses past line 507 and fails at line 515
with native 3146. Six new journal rows, one detail and one new payment header
exist; the old header, old journal, generated article, allocator and OP records
remain unchanged. The entire disposable transaction rolls back. This is a
narrow compatibility correction, not a successful OP settlement or proof of
Access 11 calculation scheduling; the exact reference behavior still requires
Windows verification.

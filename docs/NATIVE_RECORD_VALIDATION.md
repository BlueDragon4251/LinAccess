# Native Access 2003 record validation

The native DAO TableDef now has ValidationRule and ValidationText for the
whole record. The field designer has a separate Tabellenregel tab: editing
both properties and saving uses one checked, atomic schema change. It is
enabled for owned native tables, not guessed original/imported declarations.

The supported rule shape is a bounded series of local field comparisons
(=, <>, <, <=, >, >=), or explicit field Is Null / Is Not Null checks, joined
by And/Or. Bracketed names and simple ASCII field names are supported.
The parser resolves each identifier to a real declared field and escapes its
canonical name. Compatible numeric fields, same-storage Currency fields,
canonical Date fields, and Text/Memo equality are accepted; incompatible
comparisons, arbitrary SQL/functions, external references and trailing
syntax are refused. Rules have a 2048-character bound and at most 32 terms,
messages 255 characters. Unknown comparison results do not pass in this
scoped implementation unless another expression accepts them. Full Jet
record expression grammar, literal operands, parentheses beyond the
generated grammar, locale collation, imported rule extraction, Recordset
property inheritance and exact Access 11.0 NULL/error-event parity remain
open. Currency and Text cross-field comparisons are supported by the
generator but not independently verified in this batch.

The Access 2003 [ValidationRule reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173474(v=office.11))
gives an example comparing two date fields and distinguishes field focus
validation from whole-record validation. The [BeforeUpdate reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211264(v=office.11))
also distinguishes control and record events. This implementation verifies
the native application behavior, not an exact Windows event-order oracle.

Native table creation and the existing guarded table reconstruction produce
a physical validation CHECK. The separate versioned native record-rule
catalog stores the source and user message, not executable SQL. Reconstruction
regenerates both original and proposed clauses, refuses unrecognized/custom
schema, checks row identities/values and foreign-key consistency, and retains
the existing savepoint and index/trigger handling. A tighter rule violated by
existing rows rolls back. The normal DAO field/table rename, table copy, and
table drop paths update rule definitions and metadata consistently. Direct
recordset updates, SQL and actual bound forms share physical enforcement.

Verification on the local Release build:
- Initial DAO test passed in 16.84 s: actual Date and integer comparison,
  explicit permitted Null, invalid inserts, custom error 3317, rejected
  malformed/unknown/incompatible references, failed tightening, editable
  recordset draft retention, field and table rename, copy, clear, actual
  VBA, and drop metadata cleanup.
- Existing GUI, DAO, query and layouts tests passed in 94.27 s (4/4).
  Actual native field designer creates a record rule, checks direct SQL
  error with the custom message, refuses a contradictory rule with a new
  message without replacing either property, then removes the original.
- The actual bound-form form_current_record test passed in 1.58 s.
  Two records and editable numeric bound controls establish that field
  focus may move while the complete pair is temporarily invalid. Invalid
  Save and real record-selector movement retain the draft and first record;
  independent queries confirm unchanged stored values and no success/current
  events during the failed save. Correction persists both values and emits
  the successful AfterUpdate once; subsequent navigation reaches the second
  record and emits its Current once. The initial test targeted selector
  position 1, which was the existing first record; corrected the fixture to
  target the observed next position without changing the application behavior.
- All four original MDB/Bridge fixture checksums match.
No new catalogue/CTest identity; F015/F055/F057/F121 remain broader scopes.

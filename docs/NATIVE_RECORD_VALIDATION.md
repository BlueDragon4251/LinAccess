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

## Grouped rules, typed literals and table-type Recordset properties

The subsequent scoped implementation extends the record predicate with
balanced parentheses (up to eight nested levels) and typed literal operands.
Comparisons reuse the checked native field conversion: numeric literals,
exact Currency, quoted Text/Memo equality, inequality and Access Like masks,
and canonical ISO Date literals. Literal evaluation does not accept arbitrary
functions or SQL. Existing ungrouped field comparison checks retain their
generated SQL shape. Field rename rewrites resolved field identifiers, not
literal text. Full Jet grammar (including general unary NOT, function calls,
all operators and all locale formats), imported rule metadata, dynaset and
snapshot validation-property inference, and exact Access 11.0 NULL/error
semantics are still outside this implementation.

Recordset.ValidationRule and ValidationText now inherit the native table's
stored declaration for an actual physical table-type DAO Recordset only.
They are read-only; snapshot/frozen/projected and unproven imported
properties still refuse. The legacy DAO behavior is documented in
[Microsoft's later DAO reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-validationrule-property-dao);
this is not a separate Access 2003 executable comparison.

The new DAO regression covers actual nested grouped conditions combining
case-insensitive Text field equality, literal status and Like, canonical
Date literals, exact Currency comparisons including adjacent high values
549755813887.9998 and .9999, zero, explicit Null, invalid date/pattern/
precision/grouping and injection rejection. Direct SQL invalid writes fail;
the approved stored values retain their independently decoded exact Currency
units. A referenced field rename leaves a literal containing its original
name unchanged, and the next reconstruction and valid update succeed.
The real table-type Recordset exposes both properties and refuses assignment;
the snapshot refuses inference. Local five existing tests passed in 92.47 s
(mainwindow_documents 45.03, form_current_record 1.30, dao_execution 11.34,
access_query_model 0.92, access_2003_layouts 33.88). Initial focused DAO
test passed in 12.66 s. Four original fixture checksums unchanged.
No catalogue or CTest identity is reclassified as complete.

## Date offsets and negated record conditions (2026-12-28)

A checked canonical Date field can now be compared with another canonical Date
field plus/minus an explicit whole-day integer or DateAdd with an explicit
supported interval, bounded signed integer and local Date field. The latter
uses the existing native calendar rollover semantics. The right operand may
also be one of the bounded native clock or constant Date constructor
expressions supported by field validation. Negation of a balanced group
preserves SQL unknown until the final record-level acceptance check. Invalid
types, arbitrary functions, malformed expressions and unbounded offsets
refuse rather than being evaluated as source SQL. The existing physical
checks for unchanged simple expressions retain their previous generated shape.

Real native DAO and bound-form tests cover month end and leap day, explicit
null acceptance, custom error messages, rejection of an invalid delivery date,
retention and correction of the form's draft, field rename of both offset
references and independent copied rules. This corresponds to the practical
cross-field date-offset example in [Microsoft's validation-rule guide](https://support.microsoft.com/en-us/access/restrict-data-input-by-using-validation-rules).
It is not a general expression or exact Access 11.0 executable comparison.

## Typed ranges, value lists and versioned NULL semantics

Native record rules also accept a bounded field followed by Between,
Not Between, In or Not In with the same checked typed literal/clock grammar
as the corresponding native field rule. This includes exact Currency
boundaries and values, approved date constructors, numeric ranges and text
lists; unsupported cross-field ranges or heterogeneous operands refuse.

Version-two native record rule metadata keeps an unknown text literal
comparison unknown inside a negated group until the final acceptance check.
A NULL text value does not pass Not(Status="blocked") merely because a
comparison could not be made; an explicit Is Null condition may allow it.
The existing version-one physical checks remain reconstructible without
silently changing stored rows or their rule behavior. An explicit rule
assignment upgrades the check atomically and refuses migration when existing
data violates the new rule. Version-one copies retain their source semantics
until explicitly edited.

The DAO regression exercises upper-range exact Currency values differing by
one tick, typed ranges and lists, invalid/mixed inputs, renamed field
references with retained literal text, new negated NULL behavior and a
synthetic historical physical rule reconstructed from the native schema.
The old rule and its independent copy retain their original rows; an
explicit upgrade fails atomically on existing invalid data, then succeeds
after the offending row is removed. No general Jet locale or complete
Access 2003 parity is claimed.

## Version-three Boolean literals

See [native Boolean validation](NATIVE_BOOLEAN_VALIDATION.md). New declarations use version three to distinguish right-hand bare Boolean constants from bracketed True/False field identifiers. Version-one and version-two record checks remain reconstructible without implicit migration.

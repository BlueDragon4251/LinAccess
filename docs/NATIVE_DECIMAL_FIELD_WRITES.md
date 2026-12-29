# Bounded exact native Decimal field edits

Physical Decimal fields with proven precision/scale and the matching generated
SQLite CHECK now support exact-fit DAO and data-grid writes. Computed query
results, absent/mismatched write declarations and read-only cursors stay read-only.
The constraint recognizer finds actual CHECK clauses, ignoring quoted literals,
identifiers and comments; text merely containing the function name proves nothing.

Conversion occurs before changing the pending value. NULL remains NULL, Empty
uses the existing CDec conversion, and Decimal/invariant text retain all digits.
Values requiring rounding or exceeding precision refuse6; no truncation or silent
scale reduction is introduced. Floating inputs retain the existing bounded CDec
contract rather than acquiring a new Windows conversion guarantee.

DAO retains exact values through Edit/AddNew/Update and GetRows. DataUpdatable
reflects the physical write context; Decimal Size/precision-property identity is
not fabricated. Default-property evaluation that closes/changes a cursor refuses
before replacing its buffer. Original MDB files remain read-only sources.

The grid uses a real text editor rather than a Double editor, supports validated
text/typed paste, ordinary record undo, range undo/redo, NULL clearing and native
transactional Save. Internal history keys are decoded only while replaying owned
history; external binary clipboard values do not become Decimal inputs. Formatting
and normal clipboard text use the existing exact Decimal representation.

Qt reports this declared type as QString. Its original-record cache reads through
virtual EditRole and therefore captures formatted Decimal text instead of the
stored key. Decimal tables now obtain original storage values directly from the
query model and bind them in UPDATE/DELETE filters. An atomic count guard requires
one matching row; duplicate rows without a unique identity refuse before changing
them. Existing transaction rollback
and pending-edit retention apply. Other table types retain their prior
path. This does not claim full Access append ordering, external concurrency,
trigger/rekey behavior or arbitrary row identity.

Bound physical form writes are documented in NATIVE_DECIMAL_FORM_WRITES.md;
bounded physical SQL actions in NATIVE_DECIMAL_SQL_ACTIONS.md.
Native Decimal field creation is described below. Arbitrary SQL action conversion, non-NULL source defaults, complete DAO properties, regional coercions,
rounding-at-scale behavior and original-format write/round trips remain open.
F014/F017/F055/F067/F068/F340 remain open; fixed456/386/70 unchanged.

Existing import/GUI scopes cover the real Jet reference and unchanged source,
DAO exact edits/NULL/AddNew/GetRows, rejected scale changes, real line editing,
paste/history/Save, NULL clearing, numeric storage, unique/ambiguous row writes
and rejection of fake constraint text. No new CTest/catalog ID or Windows oracle.

App/helper build and existing GUI/import bundle passed: 2/2 in17.78s
(17.52/0.25), including the independent Jet fixture.

Exact non-NULL Decimal numeric literal defaults now use the bounded encoded
path in [EXACT_DECIMAL_DEFAULTS.md](EXACT_DECIMAL_DEFAULTS.md). General
Decimal default expressions and native field property editing remain open.


## Native desktop Decimal table design

The desktop new-table designer offers DECIMAL alongside the existing
numeric types, with explicit precision (1–28) and scale (0–precision).
The original text-size and AllowZeroLength controls remain dedicated to
Text/Memo. A Decimal field may be required or nullable and have an
optional invariant fixed-point literal default, including an optional
leading equals sign. The exact parser validates precision and scale
before encoding the 24-byte ordered key; the original literal never
passes through a floating-point SQL expression. Required Null defaults,
overflow, excess scale and unsupported general expressions refuse before
the table is created.

The C++ designer-only builder reuses native table, field/index,
AutoNumber, and metadata creation with one savepoint. It substitutes
only a uniquely identified internal compiled DDL field placeholder with
the locally constructed quoted Decimal definition; arbitrary user SQL
is never substituted. The physical definition includes the exact
precision/scale CHECK and encoded literal default. A shadow table or
catalog, disabled constraints or mismatched resulting storage refuses
rather than committing a partial schema. The persisted precision and
scale are independently read back before commit. Public VBA/DAO
CreateField(dbDecimal) does not gain a fabricated Jet DAO creation method;
Microsoft's [CREATE TABLE reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/create-table-statement-microsoft-access-sql)
distinguishes DAO support from the underlying Decimal field type.
The [SQL data types reference](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/sql-data-types)
specifies the precision/scale bounds.

Tests exercise the actual desktop dialog, invalid scale and invalid
default without partial creation, a mixed table with AutoNumber and
Text, exact default storage and datasheet edit. The native DAO tests
also verify an independent 28-digit default, a 28-place fractional
value, AddNew/Edit/Update, exact-fit refusal, reopening the database,
and the public unsupported DAO creation path. Metadata reports the
proven Decimal type and default, not an invented DAO Field.Size.
The new creation does not claim arbitrary SQL Decimal DDL, precision-
scale or datatype migration, complete default-buffer presentation or
Access 11 oracle equivalence.


## Exact owned Decimal schema reconstruction and copy

Native schema reconstruction now carries already-verified owned
Decimal fields through the same generated physical DDL as initial
designer creation. The original source shape and exact CHECK must
match, constraints must remain enabled, and a shadow source or field
catalog refuses. Existing default BLOBs are decoded only through the
proven Decimal representation, and re-encoded as the same exact
literal. The original schema comparison, row-identity/value digest,
foreign-key checks, index metadata, savepoint rollback and AutoNumber
frontier verification remain active. The temporary and final physical
tables are checked for matching Decimal constraints before accepting
the migration. Imported or unproven field metadata is not made
schema-editable.

For owned Decimal fields, DAO/native schema property operations can
change Required and the invariant fixed-point DefaultValue without
rounding. Changing another field's default or ordinal position, and
copying an ordinary native table, preserve exact stored Decimal bytes
and defaults. An incompatible existing Null, invalid or excess-scale
default, unproven shape, or disabled constraints rejects the operation
without committing partial changes. The default can be cleared or
set to Null only when compatible with the field declaration; numeric
datatype conversion remains separate. Precision/scale changes use the
explicit lossless designer operation below.

The native tests create an AutoNumber/Text/Decimal table, populate
high-precision and very small fractional values, delete the highest
allocated key, change the text default and field order, reject
Required on an existing Null and invalid Decimal defaults, change
Decimal Required/default, copy the exact existing rows, and verify
the copied next id and defaults independently. They compare the
original raw selected values before and after each schema operation
and after reopening. No broader Access 11 schema-oracle equivalence
is asserted.


## Add Decimal fields to existing native tables

The existing-table desktop field editor now exposes Decimal with explicit
precision and scale, shows the independently verified shape instead of
fabricating a DAO Field.Size, and offers the native Required/default
property controls. Text capacity and numeric datatype-conversion controls stay separate.
Exact Decimal validation is described below.

The designer-only native addition uses a validated detached field and
the existing checked ALTER TABLE/savepoint/catalog path. A populated
ordinary native table can add an exact encoded literal default (existing
rows receive the native ADD COLUMN default), or add a nullable field
without a default. Before committing, the old row identities and all
previous field values are hashed and compared, all existing and added
Decimal shapes are checked, and every new physical value is verified
against the exact default or Null. Invalid precision/scale, incompatible
Required without a default, disabled constraints, shadow catalogs or
unproven ownership refuse without partial schema/catalog changes.
Public DAO CreateField(dbDecimal) on an existing table remains
unsupported for the same Access DAO compatibility reason.

Tests execute the actual existing-table desktop dialog, reject an invalid
shape, create a 28-place fractional field and verify its displayed shape,
edit its Required/default through the dialog, preserve an old exact row,
and confirm that only new rows receive the changed default. The native
DAO/SQL regression also adds nullable and defaulted Decimal fields to a
populated table, verifies existing-row byte identity and the independent
AutoNumber frontier, rejects invalid additions, and checks reopening.
The desktop operation is not a claim about exact Access 11 backfill
semantics, arbitrary imported schema changes or unsupported type/shape
migration.


## Lossless Decimal precision and scale changes

The existing-table desktop field editor also exposes a separate
Decimal shape change action. It shows the current independently verified
precision/scale, allows precision 1–28 and scale 0–precision, and changes
the physical constraint and stored field metadata only if the existing
values and actual encoded default fit the target exactly. No value is
rounded, converted through Double, or re-encoded to a different
coefficient. Existing dependent relationships and unproven/imported
metadata are refused.

The native migration preflights every non-Null exact binary storage
key (bounded to one million rows) and the existing default, retains
the original schema comparison, rebuilds within the native migration
savepoint, and verifies all row identities/value bytes, target
Decimal CHECK constraints, metadata, indexes and relations before
commit. The temporary and final table shapes are checked against the
new declaration, while unchanged Decimal fields retain their original
declarations. Repeating the current shape is a no-op. Unsupported
rounding, precision loss, excess scale or invalid source storage leaves
the old declaration and values intact.

Actual desktop tests reduce precision capacity unsuccessfully, increase
scale losslessly and verify the updated displayed shape, and reject
a smaller scale on populated exact fields. Native DAO/SQL tests
exercise an independent 28-place fractional value, high whole/fraction
boundary, no-op, invalid precision, a new value using the expanded
scale, raw-key equality after rebuilding, copying and reopening, and
unchanged source/defaults. This is native lossless schema editing;
arbitrary Access SQL/DAO datatype changes and Windows rounding or
schema-oracle equivalence are not claimed.


## Exact Decimal validation rules

Owned Decimal fields support the bounded native numeric field-rule
grammar: invariant fixed-point comparison literals, Between/In and
their negated forms, grouped AND/OR/NOT, and explicit Null predicates.
The shared literal parser normalizes redundant zeroes and rejects
out-of-envelope values before conversion. Its generated internal rule
function returns the ordered exact 24-byte Decimal key; SQLite compares
that key with the physical Decimal key, not a floating-point
approximation. Unknown field-rule results fail unless the authored
rule accepts Null explicitly. Existing numeric, Currency, Date and
Text rule policies are unchanged.

The native table-record rule supports Decimal literal comparisons and
comparisons between two proven exact Decimal fields. Mixed Decimal and
floating/Currency fields are not implicitly converted. The existing
record-level unknown-result and bounded grammar policies still apply.
The generated Decimal field rule, message and exact Null policy are
persisted in native metadata and checked during creation,
reconstruction and copy. A rule incompatible with existing values
rejects the schema change atomically. The existing-table desktop field
designer enables these rules both when adding a Decimal field and
editing its properties.

Native tests use high exact values separated by less than Double
precision, establish a real field rule and record rule, reject
out-of-range values through SQL and DAO, keep Null explicit, preserve
existing rules after incompatible changes, verify exact same-type
field comparisons and copy the actual constraints. The actual GUI
test adds a Decimal with a 28-place fractional validation bound,
rejects an incompatible property edit, preserves its old row and
rejects an out-of-range exact value. Scientific notation and arbitrary
VBA validation expressions are not claimed; original Access 11
oracle comparison remains pending.

# AutoNumber generation and original counter state

LinAccess is a general database application. Counter identities and state are
bound to actual tables/columns, not to Kassa names or workflows. The original
Kassa file is one regression corpus; technical Jet references and newly authored
native tables exercise the same implementation.

## Current implementation

New native MDB imports preserve the separate AutoNumber flag and original values.
The read-only helper reads the Jet3/4 table-definition last-allocated Long at
offset 16/20 and the ACE2010 scalar Long allocator at offset 20. It checks the
source SHA-256 before/after and reports exact counter-column identities. Restoration uses the verified source state, not MAX(remaining rows).
Empty tables and deleted highest IDs retain their last allocation. Source state,
active values and hashes must agree; an import failure rolls back atomically.
Caller-owned CSV does not inspect its diagnostic source filename or infer seeds.

New source-backed counters use INT storage with a managed DEFAULT, including
single-column primary keys. INT avoids SQLite's INTEGER PRIMARY KEY rowid alias.
`_la_counter32_sequences` stores signed32 state. SQL defaults and DAO reservations
advance2147483647 to -2147483648 and then -2147483647. The21 original counters
(16 single-PK, five without a PK) use this same mechanism. The original primary
keys/index directions and relationships remain independently checked. Counter
values and opaque rowid/bookmark identities are separate.

The native table designer creates the same managed32-bit counter. Newly created
native generators through DAO DDL are also configured. Explicit SQLite-style
INTEGER PRIMARY KEY AUTOINCREMENT tables retain their physical rowid alias;
DAO uses the32-bit state there, but raw SQLite automatic SQL cannot wrap that
alias. An explicit unsupported error prevents an out-of-range stored value.
Existing projects and legacy caller-owned CSV generators are not silently migrated;
their previous64-bit SQL allocation remains a bounded legacy contract.

DAO AddNew reserves each generated value before returning, so the new-record
buffer exposes it immediately. CancelUpdate, Close and a failed Update do not
return the reserved value to the sequence. Reservations made inside a native
Workspace transaction survive Rollback: capture the current generator frontier,
ROLLBACK TO the workspace savepoint, restore consumed values while retaining the
transaction lock, then RELEASE. Business rows roll back; consumed numbers persist
in the same project file. No counter sidecar, service or Java dependency is used.
Schema actions after reserved allocations in that transaction are refused3251
until transaction completion; arbitrary reentrant/external transaction changes
are not claimed to match Jet. Existing new-buffer NULL assignments preserve an
already reserved generated value; this is not proof of every DAO assignment case.

Imported managed counters reject explicit SQL NULL with3162. Source-backed
counter UPDATEs raise3113; DAO existing-record assignment raises3164. Proven
writable direct-table Long generators expose recordset Field.Attributes49 and
DataUpdatable=True. Proven TableDef Long-generator fields expose Attributes17
and DataUpdatable=False (catalog field, not a record buffer); catalog assignment
remains read-only383. Bound form controls reject existing counter assignment2448;
normal form updates omit unchanged generated fields. Native bound editors also
receive the generated-field readonly state, including new-record controls; other
fields stay editable. Missing generator metadata locks bound input rather than
allowing unverified writes. These properties are not
inferred for unsupported contexts.

Persisted32-bit generator metadata supplies Long typing to native field readers
and UI models. Noncompound query projections with verified main-database physical
column lineage preserve the Long subtype for these generators. Expressions,
compound queries and unproven origins receive no guessed counter type.

DAO DDL wraps the schema action and counter/schema/index metadata cleanup in one
savepoint. DROP removes the managed sequence catalogs and original-field/index
metadata for the removed table. Workspace rollback restores both table and state;
a new import under the same name can start from its source seed. Historical logs
and saved query definitions remain. Managed/imported renames are refused atomically
until default/index/source metadata rebinding is implemented. This is not complete
relationship-constraint lifecycle handling.

## Native COUNTER declarations with seed and increment

Local CREATE TABLE supports COUNTER and COUNTER(seed,increment) in actual column
type positions through the existing SQL token stream. Seeds are signed-Long
integer literals; increments are positive Long integer literals. At most one
COUNTER declaration per table is accepted. The compiler emits INT, NOT NULL and a
trusted managed DEFAULT; text literals, identifier text and table constraints are
not scanned as counter declarations. Unsupported/nonliteral/zero increments are
refused before mutation. General CREATE/ALTER/DDL compatibility is not implied.

The new table, generator and optional `_la_counter32_steps` configuration commit
in the existing DDL savepoint. Seed100/increment7 generates100/107/114 as observed
under Access2003; SQL/DAO use the same step, cancellation/rollback retain consumed
values and both step/frontier survive project reopen. Default increments remain1,
including existing32-bit project state without the optional steps table. DROP
also removes step metadata. This does not decode custom increments from arbitrary
original Jet binaries or provide all ALTER/field-property/reseed operations.

The reference proves signed32 overflow only for increment1. A configured increment
greater than1 that would cross2147483647 is refused with3251 by SQL defaults and
DAO AddNew, leaving the frontier and rows unchanged. This guard persists across
reopen and does not fall back to legacy64-bit allocation. Custom-step wrapping,
collision skipping and Random/replication allocation are not inferred from the
increment1 observation. A seed whose encoded predecessor requires such a custom
step wrap is subject to the same refusal.

ALTER TABLE t ALTER COLUMN c COUNTER(seed,increment) can reseed an existing empty
managed32-bit generator atomically. It preserves storage, constraints and data;
nonempty tables, ordinary fields and physical SQLite rowid aliases are explicitly
refused. Case-insensitive catalog references resolve to canonical identities.
Workspace rollback restores the prior step/frontier. Nonempty-table and arbitrary
field-conversion semantics still require separate implementation/reference proof.

## Actual Microsoft Access 2003 reference

The user ran the technical probes with Access11.0 / DAO3.6. Only technical counter
observations are retained in `tests/access2003_reference/counter-observations.json`,
with collector/archive hashes. No original schema, business rows, query SQL or VBA
is included. The reference shows:

- Deleted highest/all rows still allocate4 after allocating1/2/3.
- AddNew allocates before Update; cancellation, failed Required validation and
  rollback consume2/4/6, followed by3/5/7.
- Recordset Attributes49, DataUpdatable=True; existing field assignment3164,
  SQL update3113, explicit SQL NULL3162.
- COUNTER(100,7) produces100/107/114.
- After explicit2147483646, allocation produces2147483647, -2147483648,
  -2147483647.

The reference is not an implementation verdict. Jackcess-generated actual Jet4 and ACE2010 files independently cover
deleted-highest/empty-table stored state using a disposable copy. The CI
reference generator now exercises both formats in the regular test run. Regression
checks exercise new native tables, source imports, immediate AddNew values,
cancellation/failure/rollback, positive/negative wrap, NULL/update errors, persistent
reopen, typed query projection and atomic lifecycle behavior in existing targets.

## Remaining F171 requirements

Full source binary mode/property decoding, ALTER/reseed/field-property semantics, Random and
replication generators, negative source-state import, complete field properties,
form/event allocation timing, unwrapped/external SQL allocation gaps, external
transaction/crash behavior, concurrent application/locking semantics, general
schema rename and relationship lifecycle remain open. The current source decoder
refuses negative state, UUID generators, multiple Long generators and exposed
NewValues/Seed/Increment settings. Absent DAO/MDBTools properties do not prove every
possible counter mode; do not claim generic custom-step/random source support.

Application SQL actions, form saves, datasheet inserts/batches and record append
now capture generator allocations for the operation. On statement/batch rollback,
the consumed frontier is restored only if the stored frontier still equals its
pre-operation value. A competing completed allocation is never overwritten.
Nested operations merge their captures; native Workspace rollback retains the
recorded consumed frontier. DAO AddNew continues reserving in a preceding statement.
These are application-managed operations, not hooks for arbitrary external/raw Qt
SQL. Exact Jet behavior under concurrent applications, crashes and all event/
reentrant paths still requires independent proof.

The fixed456/384/72 catalog is unchanged. No full AutoNumber or Access parity claim.


## ACE2010 scalar counters and source-state verification

ACE2010 uses the inherited Jet4 scalar allocator at offset 20, independently
of its complex-value allocator at offset 28. Only a verified scalar Long
AutoNumber with the existing supported property/state restrictions is accepted.
An attachment/other complex AutoNumber is not reinterpreted as a Long generator.
Source reference: [Jackcess JetFormat](https://github.com/jahlborn/jackcess/blob/master/src/main/java/com/healthmarketscience/jackcess/impl/JetFormat.java).
The same managed native generator is installed for supported ACE2010 scalar
counters; no direct ACCDB writes, Java runtime or ACE-specific fake keys.

The native importer now rereads the physical source allocator and compares the
format, table, source SHA-256 and exact counter entries before accepting the
claimed state. A source hash alone does not authenticate metadata supplied by
a caller. Both a forged higher last value and a missing AutoNumber flag with
remaining counter metadata are refused without creating a destination table.

Local verification used the public Jackcess technical `testV2010.accdb`
(Git blob `179486a9b67eb920efcf87bee1978f5ed7880172`), whose empty Table3
contains a scalar Long AutoNumber primary key. The native reader recovered
state 0; a DAO reservation/cancellation consumed 1 and native SQL allocated 2.
A forged state 12 was refused; the original source hash was unchanged.
The optional local test is enabled by `LINACCESS_ACE_PUBLIC_COUNTER_REFERENCE`.
The actual newly generated Jet4/ACE2010 deleted-highest and deleted-all
reference oracle and full native counter contract are now wired into CI; their
new CI outcome is still pending. This does not claim Microsoft Access 2010
runtime parity, arbitrary ACE versions, custom/random generation or native
complex field editing. F171 and related broader work remain open.

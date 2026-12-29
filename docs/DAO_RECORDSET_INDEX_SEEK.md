# Native table Recordset, Index and Seek

Stand: 2026-11-09. This is bounded native functionality within F054/F055/F160,
not full Jet locking, indexed cursors or Access2003 differential proof.

Database.OpenRecordset defaults to table type1 for actual main user tables;
TableDef.OpenRecordset also defaults to1. Explicit2/4 remain dynaset/snapshot.
Queries default to2, and QueryDefs/SQL sources refuse type1. dbOpenTable is exposed
as the native Long constant1; Recordset.Type remains a readonly Integer.
Existing query write-capability limits remain independent of opening kind.

Table-type Recordsets expose Index. Selection checks the complete actual index
catalog and uses its ordered fields/directions for the actual SQL snapshot read.
Only structurally non-null own native numeric keys are accepted. Text, Date,
Currency, GUID, nullable/unproven keys and linked providers are not inferred.
Single keys require the owned quantized SINGLE_REAL backing declaration.
Index changes retain existing row identity/bookmarks; they do not rewrite table
rows. Pending edits refuse3219. A change of order while clones remain open
refuses3251; clones created after selection inherit the selected index and have
independent positions. Clearing Index restores the unindexed native snapshot.

Seek accepts every key in a supported index (up to the existing native10-field
bound), including named Comparison/Key arguments. Numeric keys use shared field
conversion. Equality works for ASC/DESC definitions; <, <=, >, >= work for fully
ascending indices. The search scans the checked ordered native snapshot forward
for =/>/>= and backward for </<=. This is not a B-tree performance claim or a live
Jet cursor. Duplicate ties use native row identity ordering, not an Access leaf
page identity guarantee. Missing/Null/partial keys, descending range seeks and
unsupported families refuse explicitly. NoMatch is set on failure and the
current record becomes unavailable; a retained bookmark can restore it. Full
Access BOF/EOF/error identity after failure remains unproven.

Selection, reading Index, Seek and Requery validate the current definition.
Changes require Requery/reopening rather than silently using another index.
Existing schema/rollback/closed/family guards still apply. Concurrent external
row visibility, independently changing clone indices, partial-key semantics,
full comparison/collation behavior and the complete Windows error/event oracle
remain open. Existing Find functionality is separate from this indexed scope.

Public behavioral references (current documentation, not a2003 execution oracle):
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-index-property-dao
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset-seek-method-dao

Existing Core/UI/DAO/original-event4/4 passed (122.64s; actual original import
113.62s), app built. Original uploads3/3 and fixtures4/4 SHA256 unchanged.
No new CTest target, full-suite, Access2003 differential or CI claim.

Canonical own non-null Date keys are now also accepted, including mixed numeric/
Date indices. Date keys require actual Date Variants and use shared whole-second
storage conversion; string keys refuse13. Comparison follows canonical timestamp
order. Old/imported/noncanonical Date backing remains unsupported. Existing
Date/OLE/precision limits apply; no full Jet date-identity oracle is implied.
Focused DAO1/1 passed (2.20s), app built; the preceding original-event run is not
claimed as freshly repeated for this additional key family.

Omitted trailing keys in supported non-null composite indices now receive the
documented Null suffix. Equality cannot match that suffix; ascending ranges use
its lowest-key position, so >=prefix locates the corresponding range. Explicit
Missing at the suffix is accepted; explicit Null inputs, nonterminal holes and
missing first key remain unsupported. Numeric and typed Date prefixes are
checked in existing DAO1/1 (2.25s), app built. No new target/full-suite claim.

Native non-null Short Text keys with owned UTF-8 capacity constraints and
verified BINARY index metadata now participate in exact Index/Seek, including
mixed numeric keys, empty strings, case-sensitive equality, apostrophes and
supplementary Unicode. The snapshot orders these fields with the same explicit
SQLite BINARY collation; comparisons use UTF-8 bytes, not UTF-16 code units.
Imported non-null Jet Byte/Integer/Long keys also use their verified metadata
and physical index, with all snapshot values checked for integer subtype/range
before exposing indexed results. The actual original Kassa `tblArtikel` key
is located through its preserved index; no original source value is invented.
Jet locale text ordering, imported text collation, nullable indices and
mixed descending range semantics remain outside this bounded implementation.

Native table, dynaset and snapshot cursors also expose approximate
`PercentPosition` as a Single, with a populated zero-based position divided by
record count, and a checked nearest/clamped position assignment from 0 to 100.
For five records, assigning 77 selects the last row and reports 80. The
property is intended for progress/navigation controls, not exact bookmarks;
empty, deleted or invalid current rows and invalid assignments fail explicitly.
Cursor clones remain independent and the existing draft navigation rules apply.
[Microsoft's documented approximate positioning contract](https://learn.microsoft.com/en-us/office/vba/access/concepts/data-access-objects/find-the-current-position-in-a-dao-recordset)
is the basis, not an Access 11.0 exact percentage/rounding oracle.

## Owned nullable ascending index keys

A native nonunique ascending index with ordinary included Null
entries now supports nullable Byte/Integer/Long and Short Text
fields. Source metadata must identify an owned native field whose
Required property is False, the actual physical field must permit
Null, and the verified index must be neither Primary, Unique,
Required, IgnoreNulls nor descending. Existing physical integral
subtype/range and UTF-8/BINARY Short Text storage proofs are retained.

A supplied Null is accepted for a proven nullable key. Omitted
trailing keys still become Null, not wildcards; equality can now
match a real Null key, including a composite key whose following
fields also match. Native ascending ordering compares Null before
non-null and continues to the next key when both are Null.
Missing first/middle keys, explicit Null in a required key,
wrong typed keys, imported nullable keys, unique nullable
indexes, descending nullable indexes and additional storage types
remain outside this scope. No Jet locale or exact duplicate-entry
selection behavior is inferred.

The regression exercises single-field Null lookup, nullable
first/middle/trailing composite key positions, omitted suffixes,
explicit Null vs empty text, forward/backward range lookup, refusal
without cursor displacement, independent clone position, a real
Move(0) refresh with a Null indexed field, Requery, edits moving
between Null/non-null index keys, AddNew/Delete, Byte and Integer
bounds, actual DAO named VBA arguments and preservation of physical rows.
See also Microsoft's documented
[Seek behavior](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/recordset2-seek-method-dao)
and [omitted trailing keys](https://learn.microsoft.com/en-us/office/vba/access/concepts/data-access-objects/find-a-record-in-a-table-type-dao-recordset).
These documents guide the bounded native behavior, not a live
Access 11.0 differential result.

## Owned exact Decimal index keys

A native designer-created Decimal field now participates in DAO
Index/Seek with a checked original precision/scale and actual canonical
24-byte signed scale-28 binary storage. The existing physical index
catalog, source/constraint proofs, snapshot generation and actual
cell checks all apply. Every loaded non-null indexed Decimal value
must decode canonically and fit the declared physical precision/scale.
Ordinary ascending nonunique nullable Decimal indexes reuse the
Null-key contract above; unique or descending nullable indexes remain
unsupported. Descending non-null indexes retain equality only.

The exact Decimal Variant search bound is encoded without rounding,
even when it lies between the stored field's scale increments.
Comparison uses the same lexicographic binary ordering as the physical
index, including negative values and adjacent Decimal keys which
would collapse to one Double. String and floating point search
keys are refused rather than silently coerced. Imported Decimal
indexes and arbitrary BLOB keys are outside the current slice.

Native tests exercise high adjacent positive and negative values,
28-place fractions, composite Null/omitted keys, exact equality and
ranges, independent cursor/bookmark behavior, Move(0), editing and
Requery, named VBA Seek with CDec, disabled-check refusal, actual
corrupt and out-of-shape storage refusal, and recovery of the original
raw bytes. This establishes bounded native behavior, not an Access
11.0 exact reference or a full Jet locale/dynaset claim.

### Renaming native indexes

An existing verified native primary, unique, required or ordinary Index can
be renamed through
`TableDef.Indexes(name).Name` or its named `Properties("Name").Value`.
Secondary physical indexes and native metadata are changed in one savepoint;
primary names change only the logical catalog without replacing the physical
primary constraint. Field order, sort directions, other index definitions and stored values are
verified unchanged. The edited object and its retained Fields/Name property
follow the rename. Reacquire or refresh independent catalog handles; reselect
the new name on a table Recordset. Duplicate names, physical name conflicts,
named-index SQL dependencies, shadowed metadata and outer transactions are
refused before mutation. Attached native index builders also forward Name
assignments after Append. Original, foreign and unsupported index names remain
protected; case-only rename and original Access 11
object-lifetime parity have not been verified.

## Nullable native Currency, Single, Double and Date index keys

Owned ascending, ordinary nonunique indexes now accept nullable Currency,
Single, Double and canonical Date fields. The actual field declaration,
intrinsic native CHECK expression, source ownership, Required=False and
physical nullable state are checked. Disabled checks and shadowed tables or
metadata are rejected. Loaded non-null values must be canonical, finite and
losslessly comparable; Single is quantized to binary32, Currency keeps its
bounded exact four-decimal REAL representation, and Date uses its canonical
whole-second text representation. Null is ordered before the non-null keys.
Trailing omitted keys, clone independence and reload after edits reuse the
existing native Seek cursor contract. There is no new assumption about nullable
Yes/No, imported scalar indexes, nullable Unique/descending indexes, arbitrary
Jet collations or the Access 11.0 exact edge-case oracle.

The existing DAO target exercises composite Date/Currency and Single/Double
keys, equality and forward/backward range searches, omitted and explicit
Nulls, typed keys, edits moving into Null, clone and Requery, named VBA Seek,
wrong type/unique/descending refusal and corruption created deliberately with
CHECKs disabled. No additional target or work-catalog ID.

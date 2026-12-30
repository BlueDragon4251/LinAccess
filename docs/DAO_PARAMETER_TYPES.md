# Declared SQL parameter types and DAO metadata

Access SQL INTEGER is a four-byte Long, distinct from VBA Integer (two bytes).
The parameter compiler now canonicalizes INTEGER/INT/INTEGER4/LONG to Long,
SMALLINT/SHORT/INTEGER2 to Short, and TINYINT/BYTE/INTEGER1 to Byte. The former
16-bit INTEGER binding limit is corrected without changing VBA Integer storage.
The earlier explicit 16-bit DAO regression now declares SHORT.

REAL/SINGLE/FLOAT4/IEEESINGLE canonicalize to Single; FLOAT/DOUBLE/FLOAT8/
IEEEDOUBLE/NUMBER to Double. Single parameter binding rounds to 32-bit float,
checks overflow before execution and rejects unvalidated below-minimum underflow
with 3251. Floating bindings reject nonfinite values; NULL remains NULL.

DAO Parameter.Type reads the declared Boolean/Byte/Short/Long/Single/Double/
Date/Text type as an Integer containing the documented DataTypeEnum code. Common
unqualified DAO data-type constants are available in VBA. Type is read-only for
an Access workspace; native writes reject with 383 and preserve SQL/value/type.
Closed or replaced QueryDefs invalidate Type access with 3420; wrong getter arity
raises 450. Internal generic/inferred types reject with 3251 rather than guessing
a type. Exact Windows automation error-description/timing identity remains open.

Microsoft's Parameter.Type reference states: “For a Parameter object in a
Microsoft Access workspace the property is read-only.” ODBCDirect mutability is
not added. Parameter.Size/width validation, assignment-time coercion, complete
inference, SQL Currency/Decimal and all DAO/VBA type/locale contracts remain open.

Synthetic DAO tests execute real parameterized UPDATEs across integer and floating
aliases, verify bounds/rounding/NULL and unchanged values after rejection, inspect
Boolean/date/text metadata, and exercise read-only/replacement/close behavior.
Native VBA branches on Parameter.Type=dbLong and writes 40000 through an INTEGER
parameter. Original application execution coverage is unchanged. Validation is
recorded in PROGRESS.md.

References:
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/sql-data-types
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/equivalent-ansi-sql-data-types
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/parameter-type-property-dao
- https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/datatypeenum-enumeration-dao

## Named QueryDef and Parameter properties

The native DAO QueryDef and Parameter facades now share the existing
generation-checked named Properties adapter. QueryDef exposes proven
Name, SQL, Type and RecordsAffected values; Parameter exposes Name,
Type and Value. Direct named lookup, Property.Value and its scalar
default, and indexed assignment use the same underlying object's
existing SQL/parameter lifetime, provenance and write rules. Parameter
Name and Type and QueryDef Type and RecordsAffected remain read-only.
An original unsupported query can expose proven source Name, SQL and
Type through the collection without enabling its execution.

The properties' own type is exposed only for Name (Text), Type (Integer)
and RecordsAffected (Long). The exact DAO Property.Type for a QueryDef
SQL string or Parameter Value Variant is not claimed without a reference
receipt. Ordinal lookup, Count/enumeration, unverified built-ins and
user-defined properties remain unsupported. Existing catalog checks
continue to reject stale handles, metadata writes and deleting built-ins.

The verification uses actual action and selection QueryDefs, parameter
assignment through Property.Value and real VBA default assignment,
physical row updates, read-only and stale handle failures, and the
existing imported QueryDef/implicit parameter evidence fixture.
Microsoft DAO reference: [Parameter members](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/parameter-members-dao)
and [Properties collection](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/properties-collection-dao).

The actual VBA test also exposed an existing typed Let failure for a
supported scalar-default Property object returned on the right-hand side.
A declared non-object, non-Variant scalar target (including a Function
result) now resolves that scalar default once before the ordinary
checked assignment. Set, object destinations, Variant and whole-array
assignment retain their previous paths. A separate core getter-count
test checks both a typed local and a typed return.

Ordinary Variant destinations now also capture a supported source default
as a scalar snapshot during Let. Indexed assignments to ordinary
Variant/typed/Byte array cells and to supported native default-member
destinations use the same source-value rule; explicit Set remains an
object reference assignment. An existing Variant destination or Variant
array cell holding an object reference retains its previous separate
path pending the destination-default semantics. Whole arrays remain
arrays. Tests include actual saved DAO parameter Property.Value snapshots
before changing the parameter and a separate Variant/Byte array witness
with explicit object identity retained by Set.

## Named QueryDef field properties

`QueryDef.Fields(...).Properties("Name")`, `Type`, `Size`,
`SourceField`, `SourceTable` and `OrdinalPosition` use the existing
read-only Field getters, including verified original QueryDef metadata.
A proven empty origin is preserved; an unproven origin or computed
field type is not invented. The named Property objects expose the
corresponding scalar value (including the usual default Value member),
and preserve field generation and owner lifetime checks across SQL
changes, metadata changes and Close. Unknown names, ordinals and full
collection Count/enumeration remain unsupported (3251). Writes to known
read-only values fail with 383. This does not broaden Index or Relation
field collections.

The original Access 11 handoff regression compares all six properties
for 46 fields across the two original basket queries and the original
qualified login projection, including the reported empty source origins.

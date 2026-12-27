# Jet SQL LIKE digit and character classes

Native SQL now supports literal ANSI-89 LIKE and NOT LIKE masks with `#`
(ASCII digit), bracket lists, ASCII ranges, negated lists, and bracket-quoted
literal wildcard characters. The existing bounded VBA-like matcher is used
for this separate path, with ASCII-insensitive comparisons matching the
previous native SQL comparison policy. For example:

```sql
SELECT ProductCode FROM Products WHERE ProductCode Like '[A-Z]###';
```

This path returns actual Boolean values (-1/0) and propagates Null,
including NOT LIKE. A malformed literal mask is rejected at compile time,
not only if a candidate record happens to match. SQL predicates and native
DAO action queries use the same matcher. Dynamic masks (including expression
concatenation, field-based masks and declared parameters) now share the
character-class path. The earlier escaped LIKE parameter convention remains:
raw parameter uses and the converted pattern binding are separate. Ordinary
literal `*`/`?` patterns still use SQLite LIKE, and ordinary dynamic masks
use SQLite's native `sqlite3_strlike` matcher with the existing default
ASCII-insensitive behavior. Percent, underscore and backslash escaping is
reversible; malformed dynamic masks produce the same error 93 as malformed
literals. Pattern sizes and advanced input size remain bounded. Exact Decimal
and Currency-tick operands require an explicitly supported text conversion.
Non-ASCII ranges, surrogate characters, NUL text and unproven collation
semantics remain explicit limitations; this is not full Jet locale collation
or an Access 2003 result oracle.

The existing DAO test executes Boolean projections, Null/NOT, ASCII ranges
and digits, literal percent/underscore and bracket matches, a real filtered
recordset and atomic UPDATE, malformed-mask error and exact Decimal refusal.
Local dao_execution passed (8.72 seconds).

The original Kassa query inventory also passed (117.37 seconds); its
existing coverage count is unchanged.

The extended concatenation and DAO contracts cover parameter masks used also
as raw values, expression masks, actual column masks, literal percent and
underscore, NOT LIKE/Null, normal wildcard compatibility and malformed
dynamic masks. The native SQL error adapter now preserves error 93. This
does not model every Jet collation or SQLite's nondefault LIKE pragmas.

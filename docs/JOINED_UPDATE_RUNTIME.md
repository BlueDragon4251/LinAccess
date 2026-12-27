# Bounded native joined updates

DAO Execute/QueryDef.Execute supports one INNER JOIN with either direct table
as target. LEFT [OUTER] JOIN supports the left target; RIGHT [OUTER] JOIN
supports the right target. Targets must be live physical tables with an
unshadowed physical row identity. Qualified assignments, aliases, parameters
and WHERE use the shared SQL compiler and origin resolver.

A materialized source freezes candidate values before writing, including
self-joins. Missing outer-source matches produce actual NULL values, and
WHERE source.id Is Null can select those rows. Multiple source matches are
accepted only if every assignment has identical SQLite type/value; differing
values raise 3251. Required-field errors raise 3314. Both failures roll back the
whole statement, including earlier candidate updates. RecordsAffected counts
actual target rows. These paths have native SQL assertions on independent
expected values, including preserved LEFT/RIGHT rows and rollback.

A target on the optional side of a LEFT or RIGHT JOIN needs an explicit
non-null check. A qualified target field followed by `IS NOT NULL` may be
the entire WHERE condition or a mandatory conjunct of it. Parentheses may
wrap the field, predicate and groups of AND-connected predicates. Additional
criteria (including parameters and a parenthesized OR expression separate
from the presence proof) are preserved and evaluated by the existing SQL
compiler. A preserved-side condition alone cannot prove that the target
exists. A guard inside a disjunction, negation, unqualified expression,
or IS NULL test is not accepted. The proof deliberately refuses ambiguous
top-level BETWEEN/CASE/other Boolean separators instead of treating their
AND tokens as conjunctions. No missing row is inserted.

The destination must be an unshadowed physical main-schema table, verified
after query-view installation. A same-named TEMP table or view is refused
rather than allowing a valid presence test to redirect the UPDATE to a
different physical row identity. Saved-query sources remain supported where
previously available; saved-query destinations are still unsupported.
Tests exercise both join directions, actual named QueryDef parameters,
a zero-match action, duplicate-source rollback, rejection of disjunctions/
negation/ambiguous BETWEEN, and unchanged main and TEMP rows after refusal.

For tables storing Currency ticks the checked lane requires two physical
tables, one direct qualified equality of matching non-Currency types and
qualified direct field copies of matching types. The WHERE may now contain
bounded conjunctions/disjunctions of direct non-Currency comparisons,
including matching-type field-to-field comparisons, signed Long literals for
integer fields, and direct `IS NULL`/`IS NOT NULL` checks. An optional-side
target still requires a mandatory qualified non-null target predicate;
a disjunctive bypass is not accepted. The preserved outer side does not
require that presence predicate: missing source matches can supply NULL.
Physical `CURRENCY_TICKS` source-to-target assignments of the same proven
storage type preserve the signed 64-bit integer representation, including
values beyond Double precision and NULL. The actual candidate value is checked
inside the atomic UPDATE before SQLite can coerce it; a non-integer value raises
error 13 and rolls back all assignments. Conflicting candidate values continue
to raise 3251 atomically. The checked filters additionally support declared integer and DateTime
parameters on the right side of compatible direct non-Currency comparisons.
The canonical parameter name/type/binding and direct-use flags are verified
against the compiled source before execution. NULL parameters retain SQL
three-valued selection semantics. Currency join/predicate operands, Currency
parameters, computed expressions, mixed storage, views and generated fields
remain unsupported.

FULL joins, multiple joins or targets, saved-query targets and unavailable
row identities remain unsupported. A missing target gives error 3078. A
non-writable existing view gives error 3251.

Of the 100 original query definitions, 78 run independently with any required
test parameters and eight more run with forms open. The original RIGHT JOIN
has a valid target predicate, but neither a physical target nor a saved query
of that name exists in the source files. The original INNER JOIN encounters
conflicting values on the full data. Its separate test uses the unchanged
statement with a unique technical match and the actual table definitions.
It does not count towards the 86 executions or establish Access 2003 parity.

The application rebuild and existing joined-update contracts passed locally.
The actual original Kassa query inventory also passed (110.71 seconds total
for both targets), maintaining the documented 78 standalone executions;
full Access 2003 updateability and Windows reference parity remain open.

The checked-lane filter regression exercises exact signed Currency values,
INNER WHERE, RIGHT JOIN with mandatory presence plus an OR group, LEFT
JOIN preserved target with a missing source (NULL), and the unchanged source
identity and unsafe predicate refusals. The actual named QueryDef also checks
Long and DateTime filters on the nullable side, exact maximum Currency copy,
NULL parameter selects no rows, and refusal of a forged parameter type or a
Currency parameter in an ordinary comparison. Local joined_update_contracts
passed on the combined scope (0.28 seconds).

On the combined final local build the original Kassa query inventory
passed (112.49 seconds), with the original coverage count unchanged.

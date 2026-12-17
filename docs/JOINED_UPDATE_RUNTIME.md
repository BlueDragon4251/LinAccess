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
non-null check. The entire WHERE condition must be a qualified field of
that target followed by `IS NOT NULL`. Parentheses may wrap the field or
predicate. A check on the preserved side cannot prove that the target exists.
Disjunctions, calls, unqualified fields and `IS NULL` remain unsupported in
this position. Tests exercise both directions and rollback on conflicting
matches. No missing row is inserted.

For tables storing Currency ticks the extra check also requires two physical
tables, one qualified equality, one qualified direct field copy, and a direct
integer or date field for the presence test. No expressions or Currency
operands are admitted to that path. The earlier checked INNER JOIN path still
requires no WHERE clause.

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

# Input-aware native Currency SQL targets

Bounded physical INSERT VALUES, one explicit INSERT SELECT and direct UPDATE
carry their proven expression kind into Currency conversion. Native tick targets
receive signed64 units; legacy REAL targets receive the existing checked dollar
encoding. This prevents copying12500 internal ticks as12500 dollars. Proven
Decimal input uses the existing Currency rounding/range contract. Binary input
without numeric provenance refuses13; overflow6 and legacy range3251 preserve
rows. NULL and already encoded physical DEFAULT VALUES retain their meaning.

Native tick contexts refuse unsupported joined/multi-source action fallback.
Access2003 action SQL does not expose SQLite RETURNING; that clause is refused
before execution. Checked path acceptance is recorded explicitly, including a
statement whose rendering happens to equal the input. Other target kinds need
explicit conversion from Currency ticks. Original-format MONEY import, arbitrary
parameter/dialect/locale/default/round-trip parity remain outside this scope.

App/helper and existing parameter/insert/update/DAO/model targets built.
Insert/update/DAO/model passed (0.13/0.14/6.25/0.50s). The parameter
check exposed action-local pure-projection tick inference conflicting with the
outer REAL parameter binding. That optimization now stays outside action
expressions; only the affected parameter scope repeated and passed in0.18s.
No new CTest ID;
F014/F055/F067/F068 open, fixed456/386/70 unchanged.

## Whole explicit CCur assignments into exact Currency fields

The existing checked direct UPDATE and INSERT VALUES routes now also give
a proven physical CURRENCY_TICKS destination to a whole outer CCur(...)
conversion. The original source must be that complete call and the compiled
root must be the matching native CCur or typed CCur callback with an inferred
Currency result; only that root's representation is changed to exact ticks.
The same storage-validation path consumes those ticks. Nested or composite
expressions, REAL/text destinations, standalone query projections and
INSERT SELECT projection inference retain their existing contracts.
No implicit text-to-Currency rule or Currency parameter binding is changed.

The native checks cover positive/negative signed tick extremes from invariant
and Austrian decimal text, explicit CCur of stored Text, a saved text-parameter
action and typed Boolean input, round-to-even, invalid Null/text, overflow,
mixed REAL target rollback and TEMP shadow refusal. A REAL target still refuses
a value beyond its verified representation without partially writing other
fields. This does not claim Windows Access 11 regional coercion parity.

## Whole explicit CCur projections in positional append queries

The existing checked, materialized INSERT SELECT consumer also preserves
the exact signed tick result of a whole CCur projection into an exact
Currency destination. Both the original and the generated SELECT must
have matching explicit positional projections, the generated root must
be the corresponding checked CCur callback, and the prepared label
must match its unique, unreferenced generated alias. Only the root
callback name and its destination input kind change; other generated
SQL bytes, parameters, predicates and target checks are unchanged.
Queries involving wildcard expansion, DISTINCT, GROUP/ORDER or shared
aliases retain the previous route. Standalone projections, nested casts
and REAL destinations keep their own representation contracts.

Regression checks exercise signed extremes from actual source rows,
typed and parameterized conversions, mixed exact/REAL destinations,
quoted text, unchanged source rows and statement rollback on a late
overflow. No claim is made for every Access append shape or Windows
regional-coercion parity.

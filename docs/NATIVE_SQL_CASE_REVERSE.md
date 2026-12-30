# Typed native SQL case conversion and reverse search

LCase/UCase, their $ variants, StrReverse and InStrRev now use the common
per-argument native SQL decoder/evaluator, preserving proven input kinds in
projections and scalar clauses. This fixes Boolean text conversion and bounded
Currency digits and gives InStrRev its proven native Long result metadata.
The prior basic SQL callbacks remain registered under the same internal names;
String-result variants and typed callbacks are added.

Case conversion in the native Qt SQL host now includes reversible
one-to-one Unicode pairs and unchanged characters. Length-changing mappings
(e.g. uppercase sharp s), contextual or non-reversible mappings remain
unsupported with error 3251. Explicit Text search comparison uses the
bounded Qt Unicode adapter (see NATIVE_SQL_SEARCH_TRIM.md), distinct from
Database collation. Reverse operations use the shared UTF-16 contract, including existing isolated-surrogate
limits. StrReverse(Null) raises94, while nullable case/search calls propagate
Null and $ case calls raise94. No new Windows case/collation claim.

App/DAO built; existing dao_execution passed1/1 in2.96s. Actual DAO paths cover
typed Boolean case/reversal/search, exact four-place Currency text near2^39,
UTF-16 reverse-search position and Long kind, optional ASCII comparison, Null
distinctions, String-result variants and unsupported/start errors. One fixture
initially expected a Null StrReverse result; it now checks the existing runtime
94 contract instead. No runtime guard was weakened, no new CTest/catalog ID;
456/386/70. Latest checked DEB remains source678a7fd8, before search/trim,
repeated group headers/Section access and these adapters.


The same bounded provider is used by native form calculations/events,
standard modules, imported-module execution, stored VBA SQL functions and
the read-only report Print evaluator. Class execution delegates to its real
service host, including the native locale decimal arithmetic provider.
The standalone core and closed/default-expression host keep their previous
ASCII boundary. UCase/LCase retain their existing Null and String-result
rules; embedded NUL and unchanged valid supplementary characters are
preserved. Tests cover accented Latin and Cyrillic letters, real SQL
stored rows, native form calculated values, class/standard-module calls,
stored VBA SQL and a report Print event using an accented field.

The documented UCase/LCase contract changes letters but preserves other
characters ([UCase](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ucase-function),
[LCase](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/lcase-function)).
The native adapter is deliberately not a full reference for Windows
Access 2003 locale-specific or context-sensitive mappings. No claim is
made for unsupported expansion or LCID behavior.

# Bounded native StrConv

The common VBA evaluator implements StrConv for native ASCII text/Empty with
vbUpperCase, vbLowerCase and vbProperCase. It includes documented conversion
constants, named String/Conversion/LCID argument binding, native VBA-qualified
calls and a String result. Proper-case word boundaries are exactly the documented
NUL, TAB, LF, VT, FF, CR and ASCII space; punctuation inside a word is retained.
Scalar native object defaults are read once. No host/symbol/result cache is added.

This is an explicitly bounded native function, not complete StrConv parity.
The native Qt hosts also support bounded reversible one-to-one Unicode
pairs for upper/lower/proper modes, through the same provider as UCase/LCase.
The standalone core remains ASCII-only. Non-ASCII proper case lowercases
through the checked host (which rejects unproven contextual mappings), then
uppercases the first Unicode scalar after each of the same seven delimiters.
The mapping preserves UTF-16 length and delimiters; NUL and surrogate pairs
are tested. Non-breaking space, apostrophe and hyphen are not new separators.
Contextual/expanded case mappings, codepage/East-Asian conversion, explicit LCID, non-text and
Null source contracts outside that scope refuse 3251 rather than claiming
unobserved Windows behavior. Null
conversion/LCID uses the existing checked numeric argument coercion. Source
business values are not substituted. All six native evaluator hosts can use the
shared function; this does not register a separate Jet SQL builtin.

App/core built; the existing core_tests bundle passed1/1 in0.52s. It covers upper/
lower/proper case, named arguments, all seven separators including embedded NUL,
apostrophe/hyphen word behavior, Empty, scalar getter count, guarded unsupported
cases and a real String-returning VBA function calling VBA.StrConv. No new CTest
or catalog identity; F041/F043/F071/F118/F164 remain broader open requirements.
Latest checked package/Original/query inventory is code299b946f; this function is
newer than that package. No new Windows or full-suite claim.

Public contracts (not an Access execution oracle): MS-VBAL6.1.1.14 and
6.1.2.11.1.37; https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/strconv-function

## Saved queries and action SQL

The same bounded function is now registered in native Access SQL, with
two or three positional arguments and a native Text result kind. A computed
String has no proven Jet dbText versus dbMemo Field.Type/Size without an
Access receipt; that DAO metadata boundary remains intact.
Both the raw callback and the proven-input typed callback invoke the
common evaluator. In particular, a proven Currency or numeric source
is not silently interpreted as a String, and an explicit LCID remains
unsupported. Native query projections, dependent saved queries, predicates,
typed parameters and action SQL can use the supported conversion modes.
The test cases cover actual table rows, Unicode and embedded NUL,
saved QueryDef reuse, a typed parameter, native Text kind and the unproven
DAO metadata boundary, and
rollback of a multi-row update on an unsupported mapping. Source rows
remain unchanged. This does not claim Windows Access 2003 query-engine
regional or Null/coercion parity.

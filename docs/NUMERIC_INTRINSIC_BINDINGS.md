# Native numeric intrinsic result declarations

MS-VBAL declares Abs, Fix, Int, Round and Sgn as Variant-returning functions;
Sqr, Exp, Log, Sin, Cos, Tan and Atn return Double. Choose, Switch and IIf also
return Variant. The existing Access Nz returns a Variant. The native evaluator
now preserves these declaration categories separately from the unchanged value
subtype. In particular, a selected CInt value does not make IIf/Choose/Switch/Nz
into a fixed Integer expression. Supported subsequent arithmetic can therefore
widen Variant Integer to Long rather than report a false fixed-type overflow.

The actual numeric work, precision, subtype checks, Currency/Decimal paths,
existing errors and eager argument evaluation remain in their existing helpers.
The declaration category comes from the function contract, never from an
incidental internal numeric coercion. Generic host/domain/report aggregate
results remain unbound, so cached source-expression categories cannot silently
become declarations of the host function. Access Eval retains its existing
observed numeric behavior and receives no new parity claim.

This extends BOUND_NUMERIC_ARITHMETIC.md. It does not complete all intrinsic or
member return bindings, Variant Byte overflow, mixed Currency/Decimal/Date
semantics, full AST/SQL typing, IEEE exceptional assignment or Windows parity.
F040/F041/F043/F122 and the fixed 456/386/70 catalog totals remain unchanged.

Application/core/DAO/query model targets built. The first existing bundled run
passed 3/3 in8.36 seconds (core5.18/DAO2.98/model0.20). Actual result TypeName and
arithmetic cover Variant-returning numeric and selection functions, Integer/Long
boundaries and Double-function Date overflow. Existing core error, precision and
Access reference checks remain in the same target. No new CTest/catalog IDs.
The checked5df3cba2 DEB predates the later literal and binding changes.

## Named arguments in native VBA

Native VBA binds `Number` for `Abs`, `Fix`, `Int`, `Sgn` and `Round`.
`Round` also binds the optional `NumDigitsAfterDecimal`. Names are
case-insensitive and may be reordered. `VBA.` qualification selects the
intrinsic when a procedure with the same name exists in the module. The
binding follows the formal function declarations in
[MS-VBAL](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/d5418146-0bd2-45eb-9c7a-fd9502722c74).

The core regression cases exercise omitted precision, a positional number with
named precision, reordered named arguments, Currency and Decimal results,
name and argument-count errors, scalar default access and procedure shadowing.
Verification covers the native runtime. Windows Access behavior and the broader
F040/F043/F118 requirements remain open.

## Bounded locale-dependent explicit conversions

Native desktop form/module execution and project VBA functions called from
queries can retry an explicit `CCur`, `CDec`, `CDbl`, `CSng`, `CInt`,
`CLng`, `CByte` or `CBool` cast of a plain localized decimal string.
The previous invariant conversion runs first. Only a text type mismatch
allows the native locale host to recognize one non-dot decimal separator
between ASCII digits, with optional sign and outer whitespace. The retry
uses the same existing target conversion, replacing only the separator.
Currency/Decimal use the exact digit string, never a binary Double as an
intermediate. Existing type declaration, rounding, overflow and Null paths
are not replaced.

`Val` continues to use its invariant interpretation; implicit casts,
comparison, grouped numbers, currency symbols, exponent text and non-ASCII
localized digits are not added by this adapter. Invariant decimal strings
retain their previous meaning. Direct Jet SQL numeric cast callbacks use the
same limited retry (see [SQL_NUMERIC_CONVERSIONS.md](SQL_NUMERIC_CONVERSIONS.md)).
The closed read-only report event host also uses it for the already permitted
CCur/CDec/CInt/CLng casts (see [REPORT_EVENTS.md](REPORT_EVENTS.md)). Full
Access 11 locale/Eval reference compatibility remains separate; the observed
CDec Access Eval restriction is unchanged.
See Microsoft's [VBA conversion functions](https://learn.microsoft.com/office/vba/language/concepts/getting-started/type-conversion-functions)
and [Val](https://learn.microsoft.com/en-us/office/vba/Language/Reference/user-interface-help/val-function).

Native format regression cases cover both extreme signed Currency endpoints,
round-to-even ticks, an exact Decimal beyond Double integer precision,
integral/floating/Boolean results, invariant Val and error paths in Austrian,
C and US locale settings. The desktop regression runs an actual module,
project class, calculated form field and stored VBA query function. The
original Kassa basket edit and OP tests retain their separate, documented
business-workflow failure boundaries; locale support alone is not a successful
settlement or price-change submission.

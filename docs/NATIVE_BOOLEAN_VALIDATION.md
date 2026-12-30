# Native Access 2003 Boolean validation literals

Native owned Yes/No fields already store canonical integer True (-1) and
False (0). The bounded field ValidationRule parser now accepts explicit
case-insensitive VBA True/False literal operands in the existing scalar
comparison, range, list, parentheses and Null grammar. Only Boolean fields
receive these extra literals. The original numeric rule parser remains
unchanged for all other types, and old numeric Boolean rules generate the
identical physical CHECK. Field validation continues to separate Required
from explicit Null acceptance. No textual display aliases (Yes/No, On/Off)
are interpreted as Boolean rule literals.

The native record-rule grammar also accepts Boolean literal comparisons
and lists for Boolean fields, combined with existing local-field predicates
and logical groups. A new version-three record-rule declaration distinguishes
a bare right-hand True/False constant from a bracketed name such as [True].
The left-hand operand is still a local field identifier in this bounded grammar;
constant-left comparisons are not supported. Earlier
version-one and version-two rules can have resolved bare True/False as an
actual field; those stored declarations retain that historical interpretation
and their reconstructed physical checks. Copy and rename keep the original
rule version. A designer message-only edit preserves the existing semantics.
Explicitly updating a rule upgrades it atomically, and a
changed interpretation must still validate every existing row. Existing
version-two text/NULL behavior is preserved.

References: [Access 2003 ValidationRule](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173474(v=office.11)),
[Required](https://learn.microsoft.com/en-us/previous-versions/office/aa196551(v=office.11)),
and [Yes/No Format](https://learn.microsoft.com/en-us/previous-versions/office/aa195901(v=office.11)).
These sources describe logical values, field/record rules and Null permission;
no live Windows Access 11.0 executable comparison is claimed.

The actual native SQL/DAO regression covers the Boolean default, accepted
true/false and Null cases, invalid writes, custom ValidationText, failed
tightening, preserved DAO draft/cancel, real typed datasheet append,
field rename and stored integer readback. Record examples exercise literal
comparisons, lists, ranges, malformed/invalid types and Null. A synthetic historical
v2 rule with a real True-named column verifies independent copy, atomic
failed migration, successful explicit rule upgrade and literal-preserving
rename. An actual bound-form test uses three native checkboxes: invalid field and whole
record saves retain the draft, physical values, current record and event trace;
correction writes the expected canonical data and fires the successful update once.
This is a bounded native extension, not a complete Access expression
or imported-rule migration implementation.

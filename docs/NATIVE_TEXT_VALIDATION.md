# Native Text and Memo field validation (Access 2003)

Native DAO Text and Memo fields now support bounded field-level ValidationRule
expressions: equality, inequality, Like, Not Like, In, Not In, Is Null and
Is Not Null, with And/Or. Quoted literal operands are decoded and escaped; this
is not arbitrary SQL or VBA. Rules are limited to 2048 UTF-16 code units, 16
terms and 16 values per In list. Like uses the existing Access ANSI-89 wildcard
grammar, including literal percent and underscore, rather than treating those
as SQL wildcards. Equality is ASCII case-insensitive, not complete Jet
locale/database collation. Text evaluation is bounded and rejects malformed
patterns and unsupported shapes. Full expression grammar, arbitrary field
references, table-level rules, full locale/collation parity and imported-rule
migration remain open.

Access 2003 describes explicit Or Is Null permission for a field with a
validation requirement, separately from Required and AllowZeroLength. New
Text/Memo rules therefore reject an unknown (NULL) comparison result unless
the expression explicitly accepts NULL. Newly authored numeric and canonical
Date rules now enforce the same policy; old numeric/Date rules retain their
original behavior until explicitly changed. See DAO_TABLEDEF_FIELDS.md.

Primary references: [Access 2003 ValidationRule property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa173474(v=office.11))
and [Access 2003 validation rule guidance](https://learn.microsoft.com/en-us/previous-versions/office/aa196551(v=office.11)).
No live Access 11.0 oracle was available for this change.

The field designer and DAO share one generator for checked physical schema
constraints. The text functions are dedicated bounded deterministic,
innocuous callbacks; existing query callback flags are unchanged.
Creation, stored metadata, attached changes, field rename, direct SQL,
recordset and native typed datasheet append use the same checks. ValidationText
is preserved; error 3317 rejects invalid writes, and failed tightening retains
both existing rows and the original rule. Typed append with a disallowed NULL
does not stage a dirty row.

Local Release build: six existing tests passed in 107.23 s
(core_tests, mainwindow_documents, currency_query_parameters, dao_execution,
access_query_model, access_2003_layouts). The earlier isolated DAO test
passed in 12.73 s. Actual native schema, VBA and GUI cases include valid
defaults, case-insensitive literals, Access wildcard masks, apostrophes,
Nullable field permission, malformed rule rejection, failed rule tightening,
recordset edit retention, typed append and rename. The GUI creates and edits
a Text rule and observes the custom error from real SQL before and after
rename. All four original fixture archive/database checksums match.
Remaining broad catalogue scopes F014/F015/F055/F121 are not declared complete.

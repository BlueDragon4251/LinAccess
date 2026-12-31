# Native TextBox password input mask

TextBox InputMask metadata is preserved. Empty masks use normal native echo;
Password (case-insensitive) uses QLineEdit Password echo with immediate asterisks.
This changes the displayed text, not the actual Value/Text, scalar default or
SQL parameter. Null displays empty; Unicode values remain intact. Dynamic VBA
InputMask changes update the real editor and survive record navigation without
dirtying data. Null assignment raises 94; unsupported patterns fail with 3251
before changing the existing mask. Non-TextBox InputMask adapters are unsupported.

Other unsupported imported TextBox masks (outside the required-digit subset below) are retained, have an unsupported-mask diagnostic
and block user typing; generic Access mask tokens, literal-storage flags, blank
characters and validation are not implemented. Programmatic Value assignment
still follows normal source writability. Unsupported Password-prefixed patterns
also use masked echo while remaining read-only; this does not implement their
extra mask sections. No general InputMask compatibility is claimed.

## Evidence

Native Qt/VBA/SQL tests check actual displayText asterisks versus the original
Value/Text, typed edits and successful SQL persistence, dynamic reveal/remask,
unsupported/Null preflight, Unicode and Null/record-navigation behavior. A real
layout PDF is generated from the synthetic masked form. Its raster was manually
viewed and shows asterisks; the layout printer uses a widget bitmap, so empty
pdftotext output is not used as evidence that secret text is absent. No actual
credential or original record value is used in this rendering probe.

One hash-verified original form contains the Password mask. Its unchanged
layout is instantiated without original VBA in an empty in-memory database;
a synthetic probe verifies native masked rendering. No original credential
data or authentication is read/executed for this check. The separate original
login/column-boundary failure remains open. Other original masks are outside
this implementation; original business-workflow counts are unchanged.

This is display masking, not a change to the stored value. General clipboard,
IME, rich text, Windows rendering, mask validation and full Access input behavior
remain separate scope. Reference:
[TextBox.InputMask](https://learn.microsoft.com/en-us/office/vba/api/access.textbox.inputmask).

## Required-digit TextBox input validation

The bounded Access 2003 pure `0` mask (1–64 mandatory ASCII digits, no other
characters) now validates actual user edits in unformatted form text boxes
with unbound or Text-backed values. Qt accepts partial digits while editing,
blocks other characters and refuses incomplete nonempty user drafts before
control validation/commit. Existing values, Null, SQL imports and programmatic
Value/Text/SelText writes are not truncated or normalized by the validator.
Removing the mask restores normal editing. Literal separators, optional mask
tokens, overtype/prompt rendering, regional digits and combined Format masks
remain unsupported. This is input validation for a narrow supported mask,
not full visual Access mask emulation.
Reference: https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196136(v=office.11).

Native custom-control design now stores the same pure required-digit mask on
a TextBox. The editor advertises the supported syntax and rejects unsupported
separator masks, calculated controls and combinations with Format before save.
An actual authored unbound field is saved, reopened twice, and typed into
under its recovered digit validator; the other default-value and database
checks remain. No new input-mask encoding is introduced.

The digit-validation subset also supports optional trailing `9` tokens after
at least one required `0` (for example 00099). Omitted trailing digits are
represented by absence, not by stored blanks; the validator accepts the
appropriate minimum and maximum digit counts. It still refuses interleaved
optional/required positions, literal separators, typed spaces and other
unvalidated rendering/storage semantics. Native runtime and designer tests
verify the minimum, maximum, invalid pattern preservation and reopened input.

## TextBox AutoTab

The original Access 2003 TextBox AutoTab option is retained (default False)
and exposed as a Boolean runtime property. On a flat native form using the
supported digit-validation mask, a completed **user** entry at the maximum
length requests the existing native forward tab path after the Change event
returns. Earlier optional-length entry does not advance, programmatic writes
do not initiate a tab, and cancellable validation keeps the control focused.
The same native tab order, field validation and record navigation are reused;
unsupported mask types and non-flat control layouts do not gain speculative
AutoTab behavior. Full exact Windows event timing remains open.
Reference: https://learn.microsoft.com/en-us/office/vba/api/access.textbox.autotab.

The native custom-control designer can save AutoTab=True on an unformatted
TextBox with the supported digit mask. The optional control metadata is emitted
only when enabled, so unchanged legacy controls retain their original metadata.
Older builds may not recognize the newly authored property. The GUI rejects
AutoTab without a supported mask and genuinely reopens the authored form with
its next field receiving focus at full user entry.


The regional bound DateTime mask `99/99/00;0` also supports AutoTab
when all six numeric slots are occupied and the resulting date is valid
in the current supported year-last locale. This uses the same deferred
tab path and cancellable control validation as the digit mask. Partial
or invalid dates, dates with optional slots omitted, and programmatic
writes do not request an automatic tab. A separate display Format is
allowed. This does not emulate literal insertion, blank placeholders
or the exact Access overtype cursor behavior.
The custom-control designer accepts this combination only on a proven
bound DateTime field.
Access 2003 reference:
https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa223926(v=office.11).


## Original Jet4 table fields

New imports preserve physically observed field InputMask metadata (including
literal separators and storage/placeholder sections) independently of form
control masks. Named DAO Field.Properties("InputMask") exposes the read-only
original Name and Value; a proven absent property and a historical import
without InputMask evidence remain distinct. Property.Type and Inherited are
not inferred. One bounded datasheet mask is supported below; field masks are
not automatically inherited by newly created controls or applied to programmatic
data assignments. ACE imports are unchanged.
The pinned original Jet4 tables are checked directly against the physical
field property; this is not an Access 2003 executable behavior reference.


## Numeric Short Date datasheet entry

The native datasheet edit lane accepts numeric Short Date input matching the
current Qt locale's numeric day/month/year order and separator (dot, slash or
hyphen), with one or two day/month digits and two or four year digits. The
Access 2003 documented two-digit Short Date boundary is used: 00–29 maps to
2000–2029, 30–99 to 1930–1999. Invalid calendar dates remain rejected. ISO input
and the canonical physical date/time representation are unchanged; SQL/DAO
physical reads and import do not accept new localized representations. This
is also the conversion used by the bounded original DateTime mask editor.
[Access 2003 Date/Time Format reference](https://learn.microsoft.com/en-us/previous-versions/office/aa195898(v=office.11)).

### Original numeric DateTime field mask

For the physically observed Jet4 field mask `99/99/00;0`, a native
datasheet editor accepts explicit regional separators and one or two
day/month digits followed by exactly two year digits in day-first or
month-first, year-last locales. Calendar validity and the documented
two-digit-year boundary are checked before accepting an edit. A four-digit
paste is rejected rather than silently truncated. Entering nothing clears to
Null; opening or cancelling an unchanged editor preserves the original
century and time. The existing current-date shortcut retains the exact
current date as a pending edit instead of converting its century through a
two-digit year. Query/DAO writes and physical values remain independent of
the UI mask. The source property and current edit value are rechecked
on commit. Other field masks, automatic literal insertion, placeholder
overtype and exact Windows selection behavior are not implemented here.
[Access 2003 InputMask reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196136(v=office.11)).


## Unmasked form DateTime text entry

Actual keyboard edits in bound, unmasked DateTime TextBoxes accept the same
numeric regional Short Date subset. During a buffered edit the original Value
is retained until validation; BeforeUpdate reads the typed Date while Text
still holds the user entry. A cancelled validation retains the draft and no
physical date changes. After accepted control validation the draft is
normalized to the existing ISO physical/date codec, including Null for
an empty optional date. Programmatic Value/Text, other field types,
unsupported masks and physical reads remain on their previous paths.


## Explicit DateTime mask on a form TextBox

A bound DateTime TextBox with the literal mask `99/99/00;0` supports the
same limited numeric date grammar in day-first or month-first, year-last
locales. Imported mask metadata or the equivalent writable VBA InputMask
property enables it; the default physical field mask is not silently copied
onto a control. When editing, a cached typed Date retains the original
century and time while the date-only regional text is shown. Outside editing
the explicit Format property retains its usual display precedence. Actual
keyboard drafts use the two-digit year boundary and calendar validation;
BeforeUpdate can inspect the original draft and cancel, and programmatic
Text/Value assignments bypass the mask. No automatic placeholder insertion,
selection parity, other date-mask patterns or form mask clock shortcuts
are claimed.

## Authoring the regional mask on a generated bound control

The native form designer's bound field properties now offer
`99/99/00;0` for a proven DateTime source. The chosen value is saved
with the generated TextBox metadata. Generation rechecks the actual
source type, refuses a non-DateTime selection or a nonempty mask on an
inherited ComboBox, and preserves the existing Password option and its
Format restriction. The regional date mask can coexist with a display
Format: the latter governs non-editing display, while the existing
year-last editing adapter handles the masked numeric input. This
separates the authoring property from the physical table storage.
No new mask syntax, automatic placeholder insertion or field
inheritance is introduced here.

Reference: [Access 2003 InputMask property](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa196136(v=office.11)).
The real native designer test selected the mask together with
`yyyy-mm-dd`, reopened the generated form, verified that the 1901 full
timestamp was retained before editing, typed a valid leap date and
verified the canonical stored 2024-02-29 date on a second reopen. It
also rejected the same date mask on the unrelated Text source.

## Inheriting a witnessed DateTime field mask in new controls

Access 2003 documents inheritance of field presentation properties by
new controls. The native form designer now copies the regional mask
once when a new bound DateTime TextBox is generated from a direct
physical table field whose original Jet 4 InputMask was independently
observed. It does not derive a mask from a date Format, apply an
unproven property, replace a lookup control, or inject a field mask
at runtime. The saved form property (including no mask after a clear)
takes precedence when an existing bound field is reopened or edited,
even when the physical field presentation changes later.

The exact original Kassa `tblPersonal.Geburtsdatum` field has
`99/99/00;0` and Short Date Format. The original source test obtains
the mask through the physical metadata reader, generates a new bound
TextBox, and verifies its parsed InputMask and Format. This is native
authoring of the documented inheritance behavior, not an Access 11
visual or execution oracle.

Reference: [Access 2003 Table Field](https://learn.microsoft.com/en-us/previous-versions/office/aa210714(v=office.11)?redirectedfrom=MSDN).

## Owned native DateTime field authoring

A canonical native DateTime table field can now store the supported
`99/99/00;0` InputMask in its own schema metadata. The table designer
offers that choice (or no mask); the native DAO Text Property can
also be created, appended, read, changed and removed. An empty
explicit mask does not restrict entry. Other native field types and
unsupported mask strings remain outside this bounded implementation.
Original field mask metadata and its read-only DAO presentation are
unchanged.

The authored metadata has its own persistent property identity.
Wrong-type or stale metadata is rejected, and an existing field's
mask is not silently discarded on a type change. The same regional
datasheet editor checks the authored mask, and new generated bound
DateTime controls inherit it once, independently of display Format.
Physical SQL/DAO values and programmatic assignment remain on the
existing typed storage path. This does not claim general Access 2003
mask syntax, placeholder movement, or a full field-property catalog.
The native property regression verifies detached attachment, persistence,
read-only snapshot behavior, invalid pattern/type refusal, deletion and
stale identity, reopening and field renaming. The real table designer
sets the mask and Format, reopens the table with the masked editor,
rejects an invalid leap date, preserves a cancelled edit and an
unchanged 1901 timestamp, and submits a valid 2024 leap date. Removing
the mask does not change that persisted value. The pinned original
Kassa metadata, one physically observed mask and 315 absent masks,
remains independently verified.

## Manual bound TextBox design

The same explicit regional date mask can be authored for an individually
placed TextBox, not just for automatically generated fields. The
controls editor and visual layout validator receive the actual prepared
field names and types. Saved form construction rechecks the source
type and only accepts this mask for a bound DateTime TextBox; unbound,
calculated and non-date bindings remain outside the supported subset.
The existing separate display Format is retained. The change does not
automatically copy a mask into an unrelated manually bound control,
or enable other date-mask patterns.
The exact Kassa source check authors a separate TextBox bound to
`tblPersonal.Geburtsdatum`, verifies its regional mask and Short Date
Format in the generated layout, and refuses the neighboring Text
field, unbound source and calculated date expression.

# Exact native Currency datasheet editing

Physical CURRENCY_TICKS columns use exact text display and editors. Text/numeric
input converts through the existing Currency codec; SQL storage remains signed64
scaled units. Empty numeric text means NULL. The typed clipboard marks Currency
units explicitly, so copying a tick field retains its Currency meaning rather
than becoming an ordinary integer dollar amount. Range undo/redo restores stored
ticks without scaling them a second time. Ordinary user integers retain ordinary
numeric conversion semantics.

Updates/deletes use the existing prepared raw-original identity path also used
for Decimal fields. This bypasses Qt's textual original-record cache. Ambiguous
physical matches refuse3251. No original MDB write-back, source MONEY import,
arbitrary field design or broad Access parity is claimed.

App and existing GUI target built; bundled GUI scope passed1/1 in18.46s.
The first technical case needed to reselect a cell after Save resets selection;
only the affected GUI scope was repeated. No new CTest ID/Windows oracle. Fixed456/386/70 unchanged.

## Plain regional decimal input

The native table and query grid's exact Currency and Decimal input now
also accepts a plain decimal with the current locale's decimal separator.
For example, the Austrian German value `900719925474,0995` is canonicalized
as text and then uses the existing checked storage conversion. The
invariant decimal point, typed clipboard, canonical clipboard text,
Currency tick/REAL storage limits and Decimal precision/scale checks are
unchanged. Grouping separators, currency symbols and mixed decimal
separators are not guessed.

The native tests use a real keyboard cell edit, localized clipboard paste,
Undo and Redo, the signed Currency minimum, overflow and grouping
refusal, canonical dot input, a legacy Currency REAL field and an
imported exact Decimal field with an out-of-scale refusal. The actual
stored values are checked independently. This is a bounded regional
input extension, not complete Windows Access 11 locale/display parity.

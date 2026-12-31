# Native number, currency and compound date formats

Format/Format$ now share a native date/numeric formatter between VBA desktop
hosts and SQL. Date masks combine yyyy/yy/y, m/mm/mmm/mmmm, d/dd/ddd/dddd,
h/hh, n/nn, s/ss, quarters, Sunday-based weekday/week fields, AM/PM and A/P.
Quoted date literals and backslash escapes are parsed; an mm immediately after
h/hh denotes minutes. Long/Short Date and Long/Short Time use the current native
locale/date policy. ISO text and bounded OA serials keep wall-clock date/time
components separate, including DST-gap times and the integral day of negative
OA dates. This is not a full localized calendar, user date-separator, millisecond,
custom week-rule or arbitrary Access mask implementation.

Numeric masks support0/# integer/fraction placeholders, optional trailing
fraction digits, three-digit grouping and percentage suffixes. Rounding uses the
native Decimal kernel; large integers remain exact. Fixed/Standard/Currency named
formats and English/German Yes/No, True/False and On/Off are supported. Numeric
sections/colors, scientific notation, scaling commas, numeric quoted suffixes and
string @/&/case masks refuse rather than being silently interpreted. Values and
precision remain within the bounded Decimal domain (up to28fraction places).
Full IEEE/extreme-Double formatting and original field Format properties remain
separate open work; these function paths do not infer missing source properties.

FormatNumber and FormatCurrency accept their five standard VBA arguments,
reordered names, omitted optional positions and vbTrue/vbFalse/vbUseDefault.
NumDigitsAfterDecimal -1 uses the default; TriState -2 uses the default. Invalid
flags/precision report5 and Null numeric expressions94. Defaults use the current
QLocale profile. Currency precision/symbol/placement come from its actual positive
currency pattern; legacy currency-affix nonbreaking spaces become ordinary spaces
while numeric grouping separators remain unchanged. Other custom Windows regional
settings, currency negative patterns and independent UI-language settings are not
claimed. Current desktop IsNumeric recognizes text through that native locale;
headless hosts retain their invariant parser unless they provide a locale policy.

SQL uses the same formatter, including explicit positional FormatNumber/Currency.
SQLite INTEGER arguments are converted from their actual signed integer text,
not Double, preserving9007199254740993 and other supported large values. Locale
format callbacks are not marked deterministic. The pure core host interface adds
no Qt dependency. A host without a numeric-format policy refuses3251. Unbound
control/bound SQL value conversion and query-source updateability retain their
existing independent guards. Access Eval's observed Format(Null,mask) empty
String behavior is separate from ordinary/SQL Variant Format's retained Null
behavior; Format$ retains its strict Null94 rule.

The real Access2003 archive has104 observed expressions and8 recoverable errors.
The existing DAO target checks56 numeric values/types plus8 errors. The window
target now checks the remaining48 string/date/locale observations through the real
native application/form Eval host under the recorded de-AT locale, including
Unicode comparison, dates, boolean formats and exact separators/spacing. Calendar
expectations use the independent Qt day/second representation of the recorded
Windows ISO timestamps; binary Double simple cases retain their recorded bits.
No original MDB/VBA, business record or fabricated expectation is included.
Additional existing formatter checks cover real SQL, exact large integers, masks,
flags and escaping. No CTest target/catalog point is added. Passing these finite
cases does not establish complete Eval/SQL/UI/locale equivalence; full
F014/F041/F068/F071/F118/F164 and fixed456/384/72 remain open.

Validation: core/DAO/window/formatter4/4 (9.49s), application built. The full
finite104-value/8-error reference suite passed in the stated split contexts.
No fresh GitHub CI, distro matrix, original workflow or full catalog parity claim.


Custom numeric masks now support up to three positive/negative/zero sections,
quoted and escaped literal prefixes/suffixes (including escaped semicolons),
explicit negative parentheses, percent prefixes/suffixes and exact trailing-comma
thousand scaling. Empty negative/zero sections reuse the first section. Explicit
negative sections format the absolute magnitude; fallback automatic minus signs
precede the complete output. Decimal/Currency values retain their exact text.
Scaling checks an exact inverse before rendering, refuses a lossy scale with3251
and is bounded to eight comma factors. Leading fractional masks such as .00
remain supported. Unique sections are chosen from the unrounded input sign.

Scientific notation, conditional/color directives, general fourth Null sections
(except the bounded literal case documented below), interleaved digit/literal masks and full Windows regional/custom-mask equivalence
remain explicitly unsupported. Existing Format/Format$ Null rules are preserved.
The code is shared by native VBA/SQL/form formatting; technical regression cases
are implementation checks, not newly supplied Windows Access observations.

Existing formatter/window checks2/2 (6.01s); application built.

FormatPercent ist jetzt als echte native VBA-/SQL-Funktion mit allen fünf
benannten/ausgelassenen Standardargumenten verfügbar. Die gemeinsame geprüfte
Maskenstrecke berücksichtigt Nachkommastellen, führendeNull, negative Klammern,
Gruppierung und lokale Prozentzeichen. Die benannte Format-Maske Percent liefert
zwei Nachkommastellen ohne Gruppierung. SQL-Integer bleiben vor der Skalierung
exakte Decimal-Werte; 9007199254740993 wird ohne Double-Verlust formatiert.
Null94, ungültige Optionen5 und Arity450 sind geprüft. Bestehender Formatter und
GUI gemeinsam2/2 (5,83s), App gebaut; native VBA-Positional-/Named-/Missing-Fälle
und vorhandene48 GUI-Referenzwerte enthalten. Keine neue Windows-Beobachtung
oder zusätzliche CTest-Registrierung. Decimal96/28-Grenze und vollständige
regionale Prozentprofile bleiben offen;456/384/72 unverändert.
NATIVE_FORMAT_RUNTIME.md; kontinuierlich allgemeine Datenbankfunktionen umsetzen.

FormatDateTime unterstützt jetzt native VBA-/SQL-Aufrufe mit Date und optionalem
NamedFormat sowie vbGeneralDate/vbLongDate/vbShortDate/vbLongTime/vbShortTime.
Default und explizit ausgelassener NamedFormat wählen General Date; reine Zeit
und reines Datum werden getrennt dargestellt, sonst kombiniert. Lange Zeit nutzt
das tatsächliche QLocale-Profil (einschließlich US-PM), ohne Zeitzonentext; kurze
Zeit bleibt24-stündig. No-host-Syntaxprüfung darf geschachteltes CDate nicht
vorzeitig als Null konvertieren: gezielt behoben. CLDR-Schmal-/NBSP vor AM/PM
werden im nativen Legacy-Profil als Leerzeichen ausgegeben. Vorhandene Formatter/
GUI gemeinsam2/2 (5,57s), App gebaut; echte VBA Named/Missing/qualified-Fälle,
SQL1..2Argumente, Null94/ungültigeOption5/Arity450/ungültigesDatum13 und deutsche/
US-Zeitdarstellung geprüft. Keine zusätzliche CTest-Registrierung oder Windows-
Beobachtung. Volle regionale Datums-/Subsekunden-/Windows-Gleichheit weiter offen.
NATIVE_FORMAT_RUNTIME.md;456/384/72 unverändert. Kontinuierlich weiterentwickeln.

General Number und Scientific sind jetzt native benannte Zahlenformate. General
Number behält Currency-/Decimal-Text exakt, trimmt überflüssige Nachkommastellen
und gruppiert nicht. Double/Single verwenden native15/7-signifikante Stellen.
Wissenschaftliche Einzelmasken 0.00E+00 bzw. e/E und +/- unterstützen optionale
Nachkommastellen, Exponentenpolsterung und exakte halbe Decimal-Rundung samt
Mantissenübertrag. Auch endliche Double-Werte außerhalb Decimal96 (1e100 und
Subnormale) können so formatiert werden. Vorhandene Formatter/GUI gemeinsam2/2
(5,79s), App gebaut; Max-Currency ohne Double-Umweg, größter Decimal, sehr kleine/
große Double, Rundung, Locale und echte SQL-Integer geprüft. Bisherige gezielte
Ausgabefehlerfälle verwenden weiterhin unsupported Farbmasken statt nun gültiger
wissenschaftlicher Masken. Keine neue Windows-Beobachtung/CTest-ID; kombinierte
wissenschaftliche Abschnitts-/Literal-/Engineering-Masken, vollständige regionale
Coercion und Access-Gleichheit bleiben offen. NATIVE_FORMAT_RUNTIME.md;456/384/72
unverändert. Ohne Zwischenabschluss direkt weiterimplementieren.

Textmasken unterstützen jetzt @ (mit Leerstellen), & (ohne Leerstellen), ! für
Linksfüllung, native Groß-/Kleinschreibung mit >/<, zitierte/escaped Literale und
einen zweiten Abschnitt für leere Strings/Empty. Null-Konventionen bleiben
getrennt. Tabellenanzeige und geerbte Berichtsformate verwenden diese Strecke;
Value und rohe Zwischenablage behalten den gespeicherten Originaltext. Native
Formatter/GUI gemeinsam2/2 (5,72s), App gebaut; echte SQL-Fälle, Füllrichtungen,
überzählige Zeichen, Leerwerte, Tabellen-/Berichtsmaske bei unveränderten Daten,
Unicode und vor unzulässigem Surrogat-Split verweigerte Ausgabe geprüft. NUL/
überlange Ausgabe sowie längenändernde Case-Konvertierung mit Platzhaltern werden
explizit verweigert; vollständige Windows-/Unicode-/Maskengleichheit bleibt offen.
Keine neue Windows-Beobachtung oder CTest-ID. NATIVE_FORMAT_RUNTIME.md;
456/384/72 unverändert. Nächste Umsetzung: Fokus-/Eingabestrecke formatierter
bearbeitbarer Formulartextfelder, ohne Anzeigen als Daten zurückzuparsen.


Typisierte native SQL-Formatierungsfamilie (2026-11-10)
-----------------------------------------------------
Format/Format$, FormatNumber/FormatCurrency/FormatPercent und FormatDateTime
nutzen bei nachgewiesenen Argumenttypen die gemeinsame native Scalar-Bindung.
Date/Boolean/Single/Currency werden vor der Formatierung als tatsächliche
Varianten gelesen. Dies gilt auch für typisierte optionale Argumente und
verschachtelte Ausdrücke sowie unterstützte Filter-/Gruppier-/Sortierpfade.
Textquellen werden nicht anhand ihres Inhalts als Date deklariert.

Nicht als Feldtyp nachgewiesene SQLite-int64-Eingaben behalten beim Formatieren
ihren exakten Decimal-Transport, auch wenn ein anderes Argument die typisierte
Bindung auslöst. Deklarierte Quelltypen durchlaufen weiterhin die geprüfte
Felddekodierung. Format/Format$ behalten die vorhandene strikte Textmaskenregel;
NULL-Masken94 und andere Maskentypen13 werden vor der Ausführung abgewiesen.
Variant Format(NULL,Maske) bleibt NULL, Format$ und die numerischen bzw.
DateTime-Formatter behalten ihre vorhandenen NULL94-Regeln.

Dies erweitert die Typübertragung, nicht den Umfang der vorhandenen Masken,
regionalen Profile oder komplexen Quellen. Locale-Funktionen bleiben volatil;
keine Determinismusbehauptung und kein neuer Windows-/Access-Ergebnisoracle.

Der bestehende Single-zu-Decimal-Formatpfad verwendet sieben signifikante
Stellen. Der technische Wert16777216 wird in einer festen Ganzzahlmaske daher
als16777220 ausgegeben; die SQL-Bindung erhält diese bestehende native Politik.
Dies ist ausdrücklich kein neu beobachteter Windows-Formatwert.

Berechnete TEXT-Projektionen liefern tatsächliche Text-Variants. Ohne
nachgewiesene Jet-Textlänge bzw. Text/Memo-Deklaration bleibt DAO Fields.Type
hier ausdrücklich3251; daraus wird kein dbText-/dbMemo-Typ geraten.

## Optional Format arguments and explicit calendar settings (Access 2003)

Native `Format` / `Format$` now accept the optional mask and the explicit
first-day/first-week arguments, including reordered named VBA arguments and
omitted positions through the existing argument binder. Omitting the mask (or
passing an empty string) uses the existing locale-aware General Number policy
for numeric/Decimal/Currency values without adding a positive-sign space,
General Date for a proven Date, and text unchanged. Empty follows the empty
string path. Existing Variant Null, Format$ Null and observed Access Eval Null
behavior are retained. Other default subtypes remain explicit unsupported
cases. Explicit nonempty masks keep the existing formatter and exact numeric
paths. SQL accepts one through four positional arguments in both typed and
untyped routes; the existing two-argument path remains unchanged for existing
nonempty masks and preserves unproven SQLite int64 as exact Decimal. SQL still
rejects a Null/non-text mask rather than treating it as missing.

`w` uses the explicitly selected first weekday, and `ww` shares the Gregorian
calendar week calculation with `DatePart`. Week 1 containing January 1 retains
the previous result, including non-default first weekdays. The documented
first-four-day and first-full-week rules now work for dates outside the first
and last seven days of the year. At those edges the new non-default week paths
refuse with 3251: historical VBA/OLE Automation has a documented year-boundary
bug and its actual Access 11 result is not yet a reference observation. Invalid
options reject with 5; system/NLS options (0) remain explicit 3251. No claim is
made about Hijri calendars, full regional/Windows formatting, or the remaining
DateDiff week options. Existing noncalendar formats do not depend on these
week calculations.

Reference: [MS-VBAL Format](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/c2022d53-37dc-4597-8321-728e385afc92),
[DatePart](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/datepart-function).

For the documented four-section numeric and two-section text Format
syntax, a nonempty explicitly quoted or escaped literal Null section
is now supported by the native Variant-returning Format evaluator.
Positive, negative and zero values still use their earlier numeric
sections; empty strings and Null may share the explicitly literal
second text section. Quoted semicolons are not section separators.
Native SQL Format and typed Currency expressions use the same path.
Access Eval retains its previously observed empty String when Null
propagates, but uses the explicit literal when present. Format$'s
existing Null error remains unchanged; no new Windows oracle is
claimed for the dollar-suffixed function or formatting properties of
bound Null controls. Empty, unquoted format-dependent and otherwise
unsupported Null sections are not guessed.

Reference: [Microsoft VBA Format function](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/format-function-visual-basic-for-applications).

The explicit literal Null display is also applied to native bound TextBox
and native typed datasheet presentation. The stored value remains a real
Null: focus restores the unformatted empty editor, a focus-only roundtrip
does not dirty the record, VBA sees Null, and the datasheet clipboard
retains its underlying empty/Null representation. Formatted table
display and print-value retrieval can read the descriptive literal.
No unsupported format is substituted and no database field is altered
merely because a format label is displayed.

Native report PDF and table datasheet PDF rendering now have an actual
output regression for an explicit numeric Null literal and text Null
literal. The test exports both documents from two real native rows and
checks the extracted PDF text using pdftotext when available: both labels
belong to the Null row, not the populated row. The original values,
VBA Null identity and unformatted clipboard value remain unchanged.

The native date formatter also handles the Access 2003 named Medium Date and
Medium Time patterns, composite `c` (General Date) and `ttttt` (Long Time)
tokens, and distinguishes explicitly English AM/PM or A/P markers from AMPM,
which preserves the native locale's morning/afternoon label. Tests exercise
date-only, time-only, midnight/noon, composed literals, US/Chinese/Austrian
profiles, VBA and an actual typed SQL date field. The Access 2003 reference
documents these masks:
https://learn.microsoft.com/en-us/previous-versions/office/aa195898(v=office.11).
Native Qt locale labels and separators are not a verified Windows NLS profile;
custom regional separators remain open. No new Windows reference was run.

Scientific custom numeric sections now accept the already supported single-digit
mantissa and signed exponent core alongside quoted or escaped prefix/suffix text,
positive/negative/zero sections and the explicit literal Null section. The
existing exact Decimal/Currency section-selection and rounding path is shared;
the automatic minus sign precedes the complete positive fallback. Unsupported
interleaved notation, percent/scientific combinations and malformed exponent
masks are refused. Standalone scientific formatting still supports finite
floating values beyond the Decimal range; composed section masks remain bounded
by the existing Decimal input conversion. The VBA and actual SQL regressions
exercise rounding carry, sign/zero/Null selection, exact Currency, literals and
malformed masks. This is not a new Access 2003 Windows reference result.
A native DAO-created Currency field also has its composed scientific and Null
formats verified in the actual report and datasheet PDFs, with the original
checked REAL storage and raw clipboard value unchanged. This test deliberately
does not claim the bounded native Currency creation route now uses integer ticks.

Composed scientific sections now use the same normalized floating mantissa as
standalone scientific masks for finite Double/Single input when the selected
section has a scientific core. Section selection uses the original floating
sign before Decimal conversion, so very large values and nonzero subnormals do
not overflow or accidentally select a zero section. The ordinary non-scientific
numeric path and exact Decimal/Currency behavior remain unchanged. Actual VBA
and SQL tests cover large positive/negative values and the direct smallest
subnormal test verifies its signed scientific output with a literal suffix.
The expanded regression also exports actual report and datasheet PDFs for two
native Double rows (1e100 and the smallest positive subnormal), checks the
correct scientific text on each row, and verifies raw REAL values and clipboard
content are unchanged.

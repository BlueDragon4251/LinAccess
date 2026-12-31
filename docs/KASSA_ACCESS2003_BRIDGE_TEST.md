# Reale Access-2003-Kassendatenbank: Bridge-Kompatibilitätsprüfung

Stand: LinAccess Native 0.7.0

## Quelle und Integritätsprüfung

- Quelle: vom Anwender bereitgestellte `Kassa_CSE_V2.0.mdb` (JET4, ca. 31 MB).
- Windows-Bridge: `Export-LinAccessBridge.ps1`, **Microsoft Access 11.0**
  unter 32-Bit-PowerShell (Access 2003). Der Export wurde vom Anwender
  ausgeführt; die Linux-Seite hat das Ergebnis überprüft.
- Die 192 Einträge des Manifests sind sämtlich `source_only`. Keine
  `failed`- oder `unavailable`-Einträge.
- Der vollständige ZIP-Test und die Prüfung **aller 192 SHA-256-Dateihashes**
  waren erfolgreich. Die Original-MDB wurde ausschließlich lesend untersucht.

| Quellobjekt | Anzahl |
|---|---:|
| Access-Formulare (`SaveAsText`) | 47 |
| Access-Berichte (`SaveAsText`) | 9 |
| Access-Abfragen (Jet-SQL) | 100 |
| Access-Module (`SaveAsText`) | 4 |
| VBA-Dateien (`VBIDE.Export`) | 32 |
| **Insgesamt** | **192** |

Die 32 VBA-Dateien umfassen rund 4.562 Textzeilen. Der statische C++-Analysator
findet darin **187 Prozeduren**. Das zählt Deklarationen, keine erfolgreich
ausgeführten VBA-Programme. Auch deklarierte, aber leere Prozeduren werden
gezählt.

## Formular-Datenquellen

Aus den 47 Formularen lassen sich folgende `RecordSource`-Typen erkennen:

| RecordSource | Formulare | Derzeitige Linux-Umsetzung |
|---|---:|---|
| Direkter Tabellenname | 10 | Nur nach separatem, verlustbehaftetem SQLite-Tabellenimport teilkonvertierbar |
| Gespeicherter Abfragename | 4 | Kein generischer Jet-SQL-Konverter |
| Eingebettetes `SELECT`-SQL | 23 | Noch kein Formular-RecordSource-Übersetzer |
| Andere Referenz | 1 | Manuelle Prüfung nötig |
| Keine RecordSource | 9 | Ungebundene Access-Formulare erfordern eigene UI- und Ereignislogik |

21 der 47 Formulare haben ein passendes `Form_...`-VBA-Klassenmodul im Export.
Die ältere Formular-Teilkonvertierung bewahrt den Access-Designer nicht.
Ab 0.7 ist zusätzlich eine Qt-Layoutansicht vorhanden: Der SaveAsText-Parser
hat **685 reale Steuerelementdefinitionen** aus allen 47 Formularen gelesen,
darunter **43 CommandButtons**. Layout und Standardcontrols sind nur angenähert,
nicht pixel-/verhaltensidentisch mit Access 2003.

## VBA-Kompatibilitätsgrenzen

Die Quelldateien enthalten unter anderem:

- über 100 `DoCmd`-Verwendungen, etwa Formulare öffnen/schließen,
  `Requery`, Fokusnavigation und Druck-/Berichtsaktionen;
- häufig `CurrentDb`, `DAO.Recordset`, Datensatzschleifen und gebundene
  Steuerelemente (`Me.`, `Me!`, `Forms!`);
- Fehlerbehandlung (`On Error`), `For Each`, `Do While` und weitere
  bisher nicht vollständig implementierte VBA-Sprachkonstrukte;
- mutierende SQL-Anweisungen, darunter `INSERT`, `DELETE` und `DROP TABLE`.

Die Tests führen weiterhin **keine Original-Kassen-VBA-Prozedur** aus.
Version 0.7 bindet aber `CurrentDb.Execute` und `DoCmd.RunSQL` tatsächlich an
SQLite: Auch `DELETE`, `DROP TABLE`, `UPDATE` und `INSERT` werden auf einem
geöffneten LinAccess-Projekt ohne LinAccess-spezifische Zusatzbestätigung
ausgeführt, **sofern** der Interpreter die ganze aufgerufene Prozedur
versteht. Unbekannte Anweisungen erzeugen einen Fehler. Es gibt weiterhin
keine allgemeine DAO-/Jet-/VBA-Kompatibilität. In der Testumgebung wurde
eine getrennte SQLite-Kopie benutzt, nie das Original-MDB beschrieben.

In Version 0.6.1 wurde anhand dieses Exports die Erkennung von
**Umlauten in VBA-Prozedurnamen** korrigiert. Beispielsweise wird
`Mengenänderung_Click` nun erkannt. Eine eigene Testprozedur mit diesem Namen
wird auch von der eingeschränkten C++-Laufzeit ausgeführt, sofern ihr Inhalt
in der unterstützten Teilmenge liegt. Das bedeutet ausdrücklich **nicht**, dass
das originale Kassen-Ereignis bereits ausführbar ist.

Version 0.7 verfügt über einen Sammelimport und hat die eigentliche
`Kassa_CSE_V2.0.mdb` zusätzlich mit MDBTools gelesen. **29 von 29 Tabellen**
wurden in ein temporäres SQLite-Projekt kopiert. Die `Foto`-BLOB-Spalte
enthielt hier keine nicht-NULL-Werte; nicht-NULL-OLE/BLOB bleibt ausdrücklich
nicht unterstützt. Primär-/Fremdschlüssel, Indizes, Standardwerte und
Jet-spezifische Datentypsemantik fehlen nach wie vor. Ein synthetisches
Qt-Button-Ereignis hat danach real einen SQL-INSERT ausgeführt.

## Reproduktion mit privaten Testdateien

```bash
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release \
  -DLINACCESS_COMPLEX_BRIDGE_DIR=/absoluter/pfad/Kassa_CSE_V2.0-Bridge-2003-Retry \
  -DLINACCESS_COMPLEX_MDB_FILE=/absoluter/pfad/Kassa_CSE_V2.0.mdb
cmake --build build -j2
ctest --test-dir build -R 'complex_access_bridge|access_2003_layouts|complex_real_mdb_table_copy' --output-on-failure
```

Der Test startet die Qt-Importoberfläche ohne Displayserver, verifiziert
den vollständigen Import in eine temporäre SQLite-Datenbank, zählt die
Objektarten und analysiert die 32 gespeicherten VBA-Dateien **ohne Ausführung**.
Die private Kassendatenbank und der persönliche Bridge-Export gehören
ausdrücklich nicht zum veröffentlichten Quellcode oder Debian-Paket.

## Weitere Arbeit

1. Jet-/ACE-Abfragen sicher in ein separates SQLite-Modell konvertieren.
2. Formulare mit SQL-RecordSources, Controls und Unterformularen abbilden.
3. VBA-Sprachumfang erweitern (Parameter, Objekte, Fehlerbehandlung).
4. Access-Objektmodell und DAO/Recordsets mit klaren Datenbankrechten und
   vollständigen Regressionstests implementieren.
5. Erst dann komplexe Bestandsanwendungen mit praktischen, kontrollierten
   Funktionstests abnehmen. Ohne Nachweise keine 1:1-Kompatibilitätszusage.

## Exact Access-11 handoff query inventory (2026-12-30)

The later matching MDB / Access 11 handoff, rather than the older mismatched
fixture, now has an independent complete catalog inventory. All 100 saved
QueryDefs are present in both the read-only original MDB catalog and the
Access 11 inventory. Exactly 98 SQL files have matching original Bridge hashes
and independent DAO metadata (96 SELECT, two UPDATE). The two hidden receipt
lookup QueryDefs missing from the Bridge are independently reconstructed by
MDBTools directly from the exact MDB. Both agree with the saved report
RowSource `SELECT [tblReKopf].[ReNr] FROM [tblReKopf]`, and both are refused
because the referenced table is absent. They are not byte-identical COM SQL
artifacts; no data or alternate table is invented.

The focused `--query-inventory-only` handoff test imports all 29 tables into a
fresh disposable native database and inventories every exported query:

| Result | Count |
|---|---:|
| Native standalone execution, returned projection names checked where original metadata available | 72 |
| Original parameterized date filters, positive actual input and independent expected count | 5 |
| Live form/control context needed, including parsed saved-query dependencies | 8 |
| Other unbound original parameters | 3 |
| Native error 3078 | 7 |
| Native error 3251 | 2 |
| UPDATE target unavailable; not executed | 1 |
| Original MDB lookup SQL reconstructed; missing source | 2 |
| Total | 100 |

Every one of the 72 successful queries and all five date-filter witnesses is an
explicit regression baseline, not just an aggregate success percentage.
Action attempts occur only on known local targets in a transaction; target
state is independently checked after rollback, and the original MDB SHA-256
is unchanged. The two unresolved 3251 cases are the logged-in operator TOP 1
query and a joined receipt update; no successful action is claimed. This is
native execution and source provenance, not full row-by-row Windows parity.
Only aggregate categories reach CI logs. The earlier legacy corpus remains
untouched. F075, F067 and the remaining original workflow requirements are open.

The subsequent qualified-projection correction resolves the logged-in operator
TOP 1 error: the exact original DAO metadata declares twelve qualified field
names, and the native result is now the one independently ranked actual
journal row, with all twelve values checked. This raises the exact standalone
baseline to 73 plus five date witnesses (78 successful queries). The joined
invoice update is independently confirmed to have 40 date groups with multiple
source receipt numbers, matching 76 candidate detail rows. Its ambiguous
assignment remains unresolved pending original Access behavior; no arbitrary
receipt number is chosen or successful action claimed.

## Original live register form parameter binding

The matching original `frmRegistrierkasse` is opened with its unchanged
original VBA and successful Open/Load events. The unbound native controls
`Andere`, `SFGF` and `OPEANTmp` receive actually present original article,
button-group and open-item/EAN input witnesses through normal control Value
assignments. Each of the three original parent/child saved-query pairs is
executed for two witness cases through the live Forms resolver, without
an explicit QueryDef parameter override. Existing independent physical-table
joins, group results, selected typed values, GebOpt and projected multiplicity
are checked just as in the earlier explicit-parameter test. The original form
values are restored; original SQL and article and cash/invoice/basket row
digests remain unchanged. The ordinary original cash-float cancellation/focus
checks still follow this verification. This covers six real dependent saved
queries in live original form context in addition to the prior eight-way
inventory; it does not claim an authenticated full sale or Windows result
oracle. The original receipt-search tests remain separate.

## Exact-source barcode sale and invoice workflow (2026-12-30)

The matching original Access 11 MDB and all its actual source artifacts now
support two complete native cash-payment scenarios on isolated test copies:
ordinary unit EAN and package EAN. The original form's Open/Load code runs;
its historical operator value is independently checked against the physical
login journal, but this is **not** a new authenticated login. No credentials,
article price, original VBA, macros or query definitions are changed. Unique
actual article codes and cent-exact Double source prices are chosen from the
original physical table; the package case has its real integral package size.
The expected money values are computed independently as integer Currency
units, not from the native query under test.

Actual keyboard entry and Return trigger the unchanged `Andere_AfterUpdate`
handler. The original price/quantity calculation, linked subform requeries,
`frmBon` opening and its actual MoveSize macro run without a supplemented macro.
Both original single-item and package baskets contain exactly the expected
article, operator, address, quantity and exact Currency price/total.
The real cash sale type is selected through its original event, and the actual
BAR button is clicked with an exact positive tender. Each scenario verifies
six journal rows, a new receipt header and detail with matching invoice number,
exact totals and change, and an empty basket. All changes are rolled back;
original cash/invoice/basket row digests and the pinned MDB are unchanged.

A third original unit-barcode scenario selects the actual invoice type and
clicks the TB button. It verifies six journal rows, the original receipt
header/detail values and matching direct/saved receipt-query exact amount.
The native printer selection dialog is reached and deliberately cancelled
(error 2501 at the original call). The posted invoice exists and the basket
is still populated at that boundary, as observed in the native execution;
the test rolls everything back. No PDF or printer output, complete Windows
Access 2003 result parity or actual user authentication is claimed. Missing
lookup and other original-report sources remain explicit independent blockers.


## Original park and retrieve workflow

The exact matching Access 11 handoff has an existing parked sale and an
existing temporary tblBonParken table. The focused native test scans a real
unique normal barcode through the original keyboard event, verifies the
actual operator from the archived journal (not authentication), clicks the
original BelParken button, verifies the new group and exact physical parked
row and empty basket, and clicks the original GepBelhol button. It selects
the physical parked group and deliberately invokes the unchanged
ZahlTmp_Click selection procedure because the original layout hides that
key control. The real visible restore button then executes the unchanged
übernehmen_Click event: existing temporary table drop, original saved
qryBonParken SELECT INTO statement, exact typed Currency fields and DAO
copy, deletion of just the selected group, self-close and remaining UI
updates. It verifies all copied row values, the current receipt number,
unchanged older parked row and no additional journal/invoice records;
rollback restores the old temporary schema and rows, all other compared
physical records and the basket. The separate exact SQL focus also verified
the original adjacent bracket/WHERE syntax and DAO Currency field types.

Previously the original restore handler returned error 2450 at line 67,
after closing its own form on line 65. The still-running handler now resolves
fresh global Forms/Reports collection references through the original
project guard instead of the just-closed form. The old Me/form wrapper stays
invalid; new invocations on closed forms, retained collection lifetime,
and full Application/Access event parity remain open. This follows the
[Access 2003 Forms collection reference](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa210667(v=office.11)).
The synthetic native GUI regression checks post-close Count/index, actual
write in the remaining form, exclusion of a same-named unrelated project
and closed wrapper error 2450. The exact original park/restore click
sequence and whole-row rollback passed locally. This is not Access/Windows
output parity or true credential validation.


## Exact original invoice output-failure/retry boundary

The unchanged original TB handler posts the invoice, journal and open item
*before* its first print request. The earlier native test canceled the added
print dialog. Normal output now refuses the unsupported saved driver/page
settings without an extra dialog or default-printer fallback. The matched
regression independently verifies the newly generated open-item article and
its matching OP record, customer, operator, amount, receipt number and
barcode. The original handler has not cleared the basket or requeried its
next-receipt calculation at this point. No credential authentication or
printed output is claimed.

A second real TB click, on the same disposable project state without
resetting the original controls, is a negative reference witness. It
observes the same cached receipt number, adds six duplicate journal rows,
one duplicate detail and one additional open item with the same receipt
number and barcode, then returns DAO duplicate-key error 3022 at the
original header Update (line 2094). No printer dialog or second output attempt
occurs. The
first header, generated article, last-receipt table, allocation pool and
basket remain unchanged; the generated barcode still resolves to exactly
one article while two open-item IDs now exist for that receipt. The
regression checks each affected row type and verifies complete physical
rollback of cash tables, original article/open-item rows, temporary table
schema/data and allocation-pool rows on the disposable test copy.

This is an observed native execution of the **original application code**,
not a new Access 2003 reference result and not a safe completed invoice
workflow. Do not retry the same un-cleared invoice in a production copy.
No original VBA, added transaction or automatic idempotency guard is used
to mask the source's write-before-print ordering. Correct output, original
Access 11 comparison and a separately agreed application-level recovery
strategy remain open.


## Original open-item payment boundary

The exact matched MDB contains an existing open invoice, its generated
article, matching open-item record and previous journal entries. The
test independently selects a unique normal numeric open-item barcode with
matching customer, exact cents and receipt amount, starts the original
cash form (historical operator witness, not authentication), selects that
real customer, and enters the barcode via the original keyboard event.
The unchanged handler selects booking type 4 (Bezahlung OP) automatically,
and the physical basket has the exact generated article, address, price,
quantity and total. The actual BAR button then posts one matching payment
header, detail and six journal rows before failing.

The failure is at original line 507, error 3075. The original source has
already emptied and requeried the basket, then concatenates the previous
receipt identifier from a calculated control whose source is the just-
cleared basket. The native observed value is Null. Consequently the prior
invoice is still open, all its prior journal rows are unchanged, the
generated article still exists, and the original OP and allocation-pool
rows remain unchanged. The new payment receipt exists, but the basket is
empty. No successful settlement is claimed. The two temporary receipt
tables hold the expected monetary values and the last receipt has the
closed-line flag. The Access 11 qryBon metadata reports Currency (5) for
Preis, Double (7) for Summe and Long (4) for the computed Adressen_ID.
The original, unchanged make-table statements now store these fields as
signed Currency ticks, Double and checked Long, respectively. Both physical
storage and DAO Field.Type/Recordset subtypes are independently checked
for both temporary tables. The grouped original saved-query lineage also
retains Bezeichnung Text(255), ArtikelNr Long and Menge Double, with matching
Access 11 field receipts, live physical origin and backing schema. The original
article label is independently compared with both resulting recordsets. The exact
original settlement failure remains at the same line; correct storage
does not make the entire workflow successful.

All tested physical rows and both temporary table schemas/data are rolled
back; no original MDB or source code is changed. The negative regression
reproduces the actual source order on the supplied data; it is not an
Access 11 oracle for empty-form control behavior. Do not silently cache a
lost receipt identifier or add automatic recovery that was not in the
original application. Full OP settlement remains unresolved.


## Original keypad edit boundaries

Independent copies of a genuine original barcode basket exercise the actual
Mengenänderung and VKPÄnderung buttons and the original frmBon keypad and close
button. The quantity-only mode accepts the digit 2 and calculates a genuine
Currency quantity of 2.0000. Its absent price input yields error 94 via the
eager IIf/CCur(Null) expression, and SummeTmp consequently has an Error Variant.
The unchanged original close handler catches the attempted bound Error Variant
assignment and shows its error dialog. Acknowledging the dialog resumes the
handler; the quantity is a draft in the still-open editor, with the physical
basket row exactly unchanged.

The price mode uses the actual T7, TKomma and T5 key handlers; at an explicitly
selected German/Austrian Qt locale the unbound input is exactly "7,5". Native
arithmetic now calculates a Currency price of 7.5000. The unset quantity interim
still has error 94. The unchanged close handler catches the resulting SummeTmp
Error Variant, leaving the price as a draft without saving the basket row.
The local test safely disposes of each failed editor in its isolated test
project, verifies unchanged physical basket values and rolls back. The temporary
locale setting is restored after the decimal case.

The native form and standard-module hosts also accept plain, ungrouped decimal
strings with the current locale's non-dot separator for ordinary numeric
addition, subtraction, multiplication and division when invariant conversion
fails. This does not change successful invariant conversions, comparisons,
string concatenation, exact Decimal/Currency arithmetic paths, standalone type
conversions or Jet SQL coercion. Separate native expression tests verify
Austrian input, C/English rejection, malformed/grouped decimal strings, negative
input and the existing invariant path. No Windows parity is claimed for the
whole conversion matrix.

The separate eager IIf with Null behavior requires an Access 11 expression oracle
and should not be hidden with a speculative short-circuit change. This is
not quantity/price-save parity or a positive Windows reference.

## Original dynamic article quick-key boundary

A separate disposable Kassa copy uses an actual visible B1–B14 command button
whose original Form_Load Tag resolves to a physical positive-priced ordinary
article. No Tag, article or handler is replaced. A real mouse click executes
the saved event and its Reg procedure. The original creates one basket row with
the actual article, operator, customer, quantity of one and independently
calculated total in Currency ticks. However, the physical price remains zero.
The matching decoded original frmBon source is observed executing Form_Close
with error 2110 at line 27 (SetFocus on its close button), before the assignment
of the price from PreisInterim. The parent button handler itself completes
and the child closes without a message dialog. The test verifies this boundary
and rolls back the entire cash row digest. It does not book the incorrect
basket or present this as a successful sale.

The native focus transfer currently refuses a closing document. The
[Access 2003 Close event](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa211347(v=office.11))
is after Unload and Deactivate and the
[SetFocus method](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa221598(v=office.11))
describes targeting the active form. These descriptions do not establish the
actual focus or subsequent record-save behavior inside this original Close
handler. Do not silently skip focus, change event order or claim price-save
parity without appropriate evidence.


## Original computed SELECT INTO storage

A direct projection from an unchanged imported saved SELECT may use its
complete, source-hash-matched Access 11 DAO Fields receipt for computed
numeric and Boolean fields only after independent storage proof.
The exact prepared SQL must match the installed TEMP view, with its source
and dependencies current and unshadowed. The proof uses the native compiled
output types, or one bounded layer of the already-installed simple numeric
IIf/arithmetic/Sum expression over a separately proven imported saved input
of the same source MDB. That additional inference does not change the view
or execute a different query; its admitted storage inputs are proven
ordinary Boolean, Byte, Integer, Long, Single and Double, not Currency
ticks, Decimal, text or an arbitrary unknown unit. Mixed/untyped integral
arithmetic is not assigned a subtype. The projected outer fields must be explicit direct fields or a sole
wildcard. Metadata field labels and order must match the complete verified
source output; unavailable, partial, contradictory or stale metadata does
not supply a type. A legacy source-only catalog without the later
status, format or origin-hash columns also retains its existing executable
path; optional type proof must never be treated as a required schema
migration. No type is based on the first observed row.

For an eligible computed field the unchanged SELECT is wrapped with an
existing checked storage conversion. A proven Double input may be stored
as Currency ticks when the receipt identifies Currency; otherwise the
native input type, DAO type and size must match exactly. Matching Boolean,
Byte, Integer, Long, Single and Double outputs receive independently
checked physical declarations and new-field metadata, not inherited
indexes, defaults, required flags or fabricated origins. If every field
is witnessed, the resulting table is editable as new native storage.
Direct physical fields and unknown computed results keep their existing
paths. This test proves destination storage
and current original amounts, not full Access parity for every expression
or arbitrary imported query metadata. Synthetic tests include positive and
negative values, empty results, aliases, wildcard, stale/partial receipts,
executed-output receipts, foreign source hashes, a substituted view and an
outer computed expression outside the admitted direct projection.


The computed scalar regression checks all six exact ordinary numeric/Boolean
types through a real two-layer imported saved query, including empty
results, field sizes and typed record reads. Invalid raw destination values
are rejected by constraints; native DecimalPlaces and valid field edits
change the new independent table only. A conflicting Long/Double receipt
does not authorize a type change. The exact Kassa customer/price/total
temporary-table tests continue to stop at the original later settlement
error; no complete payment parity is inferred.

The original open-item diagnostic also observes the existing native
display and cursor state through debugger checkpoints, without adding
evaluations or SQL to the original VBA. The child still displays its
one stored row and the parent calculated ReNrOP remains non-null after
the first basket DELETE (450), and after the second DELETE inside
BonLoeschen_Click (652). Immediately after that procedure's original
child Requery (656), the child has no stored current row and the parent
display becomes Null without a calculation error. It remains so at
the later explicit child Requery (503) and failing UPDATE (507).
Actual Recordset BOF/EOF are checked outside the handler: both false
before payment and both true afterward. The original source and all
physical rollback checks are unchanged. This establishes native timing,
not the corresponding Access 11 timing, so it does not justify retaining
a stale invoice identifier or editing the original business logic.


### Subsequent read-only empty-form expression correction

The line-507/3075 observation above is historical. The native calculated
expression lane now distinguishes an unavailable bound control on a read-only
empty form from Null, based on Microsoft's Access 2002+ conversion guidance.
The unchanged original `ReNrOP` expression selects -1 and its basket indicator
selects 0 after the nested Requery. In the exact original workflow the next
failure is native 3146 at line 515; the previous invoice and journal, generated
article, OP records and allocator remain unchanged, and the disposable copy
rolls back. This is still an incomplete settlement. See
[empty read-only form scope](EMPTY_READ_ONLY_FORM_EXPRESSIONS.md).

# Geldbeträge und benannte Jet-4-Makros

## Eine bestehende Datenbank ergänzen

1. Eine Projektkopie öffnen. Für Formulare, Berichte und VBA wird weiterhin ein passender Bridge-Export benötigt.
2. Unter **Datei** oder in der Projektleiste **Makros aus MDB ergänzen** wählen und die ursprüngliche Jet-4-Datei auswählen. Alternativ lässt sich ein mit `-MacrosOnly` erstellter Export über **Bridge-Export öffnen** laden.
3. Namen, Quelle und Aktionen in der Vorschau prüfen. Bei unterschiedlichen SHA-256-Fingerabdrücken können die Datenbank und die Formularquellen aus verschiedenen Bearbeitungsständen stammen. Die Ergänzung ist in diesem Fall gesondert zu bestätigen.
4. Nur vertrauenswürdige Quellen übernehmen. Der Import führt keinen Code aus. Anschließend können Formulare und VBA ein unterstütztes benanntes Makro über Ereignisse und `DoCmd.RunMacro` aufrufen. Beim direkten Start aus der Makrovorschau fragt LinAccess nach Bestätigung. Der native AutoExec-Start lädt keine importierten Makros.

Der Import liest die MDB mit MDBTools und vergleicht den Dateihash vor und nach dem Lesen. Für die unterstützte Struktur müssen die Katalogeinträge, das aktive Scripts-Verzeichnis und die Makroblöcke zusammenpassen. Die GUI hält die rekonstruierten Quellen im Speicher und speichert sie als gekennzeichnete SaveAsText-Darstellung im SQLite-Projekt. Die MDB bleibt unverändert. Der Import ergänzt leere Einträge der passenden Quelle, überspringt identische Quellen und bricht bei Konflikten die Transaktion ab.

Die native Rekonstruktion deckt das geprüfte, unbedingte Jet-4-Aktionsraster ab. Unbekannte Raster, unklare Zuordnungen oder Lücken führen zur Ablehnung. Der Textparser liest außerdem unterstützte klassische SaveAsText-Quellen mit Gruppen und Bedingungen. Er prüft alle Aktionen vor dem Start. XML-Makros bleiben ausgeschlossen.

Die Makroaktion `SendKeys` akzeptiert direkt nach einem unbedingten `GoToControl` bis zu 255 Zeichen. Zulässig sind Buchstaben, Ziffern, Leerzeichen, Punkt, Komma und einzelne ASCII-Buchstaben oder Ziffern in geschweiften Klammern. Tastenkürzel, Ausdrücke und bedingte Tastaturaktionen werden vor der ersten Aktion abgelehnt. Die Eingabe geht ausschließlich an den bearbeitbaren Textbereich eines Textfelds oder Kombinationsfelds im selben Formular. Mit `Wait=Ja` wartet das Makro auf die Zustellung. Bei `Nein` oder ausgelassenem Argument zählt der Fokus zum Zeitpunkt der Zustellung. Eine andere Anwendung oder ein anderes Formular erhält keine Eingabe. Die VBA-Anweisung `SendKeys` behält ihre eigene Tastatursteuerung.

Der Testbestand enthält vier benannte Makros mit acht Aktionen. Zwei Makros setzen die Fenstergeometrie über `MoveSize`. Ein Makro ruft eine Funktion mit `RunCode` auf. Beim vierten prüft der Originaltest alle fünf Aktionen einschließlich `SendKeys`, ihrer Reihenfolge und der Feldverweise. Ein technischer Formulartest führt die entsprechende Aktionsfolge mit beiden Warteoptionen aus. Ein Ablaufvergleich dieses Makros mit Access 2003 steht aus. Der vorhandene Bridge-Export enthält keine Makroquellen und hat einen anderen Quellfingerabdruck. Beide Stände bleiben getrennt prüfbar.

## Rechnen und Speichern

Ein als `CURRENCY_TICKS` deklariertes Feld speichert den Betrag in Einheiten von 0,0001 als vorzeichenbehaftete 64-Bit-Ganzzahl. Beispielsweise ergibt die Addition von 1 zu 0,0001 den Betrag 1,0001 und den Speicherwert 10001. Der SQL-Compiler prüft die Quelltypen auch bei Aliasnamen, qualifizierten Feldern, verschachtelten Joins, Sternprojektionen und unterstützten Unterabfragen. Ein unbewiesener Ausdruck in einer fremden SQL-View über Tickfeldern kann Fehler 3251 auslösen.

Addition, Subtraktion und Multiplikation mit belegten ganzzahligen Operanden behalten den Currency-Typ. Bei Division und unterstützten gemischten Rechnungen mit Gleitkommafeldern werden zunächst Beträge in der richtigen Einheit gebildet. Das Ergebnis ist dann Double und unterliegt dessen Genauigkeitsgrenzen. Für Vergleiche an den Grenzen des Currency-Bereichs sollten beide Seiten als Currency gebunden werden. Bestehende `CURRENCY_REAL`-Projekte behalten ihre bisherigen Speichergrenzen.

Gespeicherte Abfragen binden Ergebnisinformationen an das tatsächliche SQLite-Schema. Nach externen Schemaänderungen können die Ansichten neu installiert werden. Eine geänderte View darf keinen früheren Typnachweis verwenden. Die Regressionstests prüfen auch veränderte Abhängigkeiten, Rückabwicklung, Überläufe, Parameter, DAO, VBA, ComboBox und ListBox, die Zwischenablage und laufende Berichtssummen.

## Was die Verkaufstests belegen

Die unveränderte Bridge allein reproduziert weiterhin für zwei Eingabeereignisse Fehler 2485 an der Anweisung zum Öffnen des Zielformulars. Im zweiten Szenario wird nur das zu diesem Formular gehörige, geprüfte `MoveSize`-Makro innerhalb eines SQLite-Savepoints ergänzt. Das neue Fenster ist beim ersten `OnCurrent` das aktive Dokument. Die Formulare, das VBA und die gespeicherten Abfragen bleiben unverändert.

Der Test setzt auf der Arbeitskopie einen technischen Artikelpreis von 1,2345. Beide Tastaturabläufe verarbeiten je eine Einheit. Die Prüfung erwartet für Preis und Summe einmal exakt −12345 und einmal +12345 in der Datenbank. Nach jedem Durchlauf werden Preisänderungen, Buchung und Makroergänzung zurückgerollt. Beim positiven Verkauf folgt ein Klick auf die sichtbare, aktive BAR-Schaltfläche. Das unveränderte Ereignis verarbeitet den Testbetrag 2,0000. Das Formular verwendet die Formel `[Betrag]-[Gegeben]` und liefert −0,7655. Geprüft werden sechs neue Journalzeilen, eine Rechnungsposition, ein Rechnungskopf, die gemeinsame Rechnungsnummer, der geleerte Bon und die ursprünglichen Zeilenzahlen nach der Rückabwicklung. Im Rechnungskopf sind die Felder für gegebenes Geld und Differenz vom Typ Double, die Summe vom Typ Currency.

Die BAR-Prozedur druckt selbst keinen Beleg. Für die [normale Berichtsausgabe](OPEN_REPORT_RUNTIME.md) gibt es einen getrennten PDF-Test. In einem dritten Verkaufsszenario läuft das ursprüngliche Rechnungsereignis nach Auswahl der Buchungsart bis zum ersten Druckaufruf in Zeile 2152. Der Test vergleicht die direkt ausgeführte Abfrage mit ihrer gespeicherten TOP-Ansicht und prüft die Artikelsumme von 1,2345 auf beiden Wegen. Bei berechneten Spalten der TOP-Ansicht wird der Feldalias vor der Umrechnung aufgelöst.

### Buchungen vor dem Druck

Der vorliegende Export enthält drei Berichtsgruppen mit unvollständigen Einstellungen. LinAccess meldet die fehlenden Angaben vor dem Druckdialog mit Fehler 3251. In diesem Moment hat die VBA-Prozedur schon eine Rechnungsposition und einen Rechnungskopf geschrieben. Der Regressionstest schließt diese Änderungen in seine Rückabwicklung ein. Im Benutzerbetrieb kann nach einem Druckfehler bereits eine Rechnung bestehen. Vor einem erneuten Versuch die Buchungen prüfen.

Die ursprüngliche Kassa-MDB im Testarchiv (SHA-256 `fd3cc0c4613348152d6d8f694bcd51f0fe941129180dbbcffcb42fda4f2a3f5b`) und die in der Access-11.0-Bridge deklarierte Quelldatei (SHA-256 `d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102`) sind verschiedene Datenstände. Der zweite Stand hatte dieselbe exportierte Tabellenstruktur, aber in `tblAnmeldung` null statt einer Zeile. Die Kombination aus unveränderter Bridge und archivierter MDB belegt daher eine datenstandsübergreifende Laufzeitintegration, keine quellenidentische Anmeldung. Für einen Anmeldetest beide Fingerabdrücke separat prüfen, den tatsächlichen Ereignisablauf in einer Arbeitskopie untersuchen und keinen Anmeldezustand aus dem anderen Datenstand übernehmen.

Anmeldung, vollständiger Originalbeleg und Vergleich mit Access 2003 bleiben offen. Die [synthetische Referenzprüfung](../bridge/README.md#referenzprüfung-mit-access-2003) vergleicht das Verhalten des Kombinationsfelds und der leeren Currency-Eingabe ohne Nutzung der Originalanmeldung.

Im separaten Abfragetest laufen 73 Abfragen direkt und fünf mit gebundenen Testparametern. Mit geöffneten Formularen kommen fünf direkte und drei davon abhängige Abfragen hinzu. Sie werden über DAO und die installierten SQLite-Ansichten auf Zeilen- und Spaltenzahl verglichen. Damit sind 86 der 100 Originaldefinitionen in mindestens einem geprüften Kontext ausführbar. Bei zehn fehlen Tabellen oder Abfragen, bei drei fehlen referenzierte Spalten. Eine verknüpfte Änderung würde derselben Zielzeile verschiedene Werte zuweisen. LinAccess weist diese Änderung zurück.

Eine der zehn fehlenden Quellen ist das Ziel eines `RIGHT JOIN`. Die ursprüngliche Bedingung `WHERE (((Ziel.Feld) Is Not Null))` schließt nicht zugeordnete Zielzeilen aus. LinAccess unterstützt diese Form mit einer vorhandenen physischen Tabelle und meldet die fehlende Tabelle mit Fehler 3078. Der [Vertrag für verknüpfte Änderungen](JOINED_UPDATE_RUNTIME.md) beschreibt die Grenzen.

## Einordnung

Die Prüfungen nutzen Qt unter Linux, synthetische technische Jet-4- und ACE-Dateien und Kopien der vorhandenen Originaldateien. Ein unabhängiger Ergebnisvergleich mit Microsoft Access 2003 steht weiterhin aus. Die offenen Anforderungen F014, F055, F067, F075, F088 und F129 bleiben im [festen Katalog](FIXED_WORK_CATALOG.md) geführt.

### Bound scalar query execution (receipt search)

Native typed IIf and the five binary Double SQL arithmetic operators now
evaluate already-bound operands directly with the existing VBA condition
and binary operator core. Both IIf branches are still converted/validated
eagerly, including the unselected branch; null, subtype, full-range exact
Currency, malformed descriptors, invalid storage, numeric overflow,
division and execution-stop behavior remain checked. No row results are
cached and the query execution budget is unchanged.

A local optimized Release comparison ran the same original 14,131-row
receipt-search SELECT on the same disposable imported database. The old
adapter reached its five-second budget twice (5.014/5.012 s) and completed
once (4.587 s). The two direct paths completed all three runs in
1.979/2.529/1.935 s; the successful old result and every new result had an
identical ordered result/type SHA-256. Temporary aggregate sampling found
repeated evaluation of typed IIf and binary SQL arithmetic expressions;
no profiling code remains in the application. This is a local measured
improvement, not a guarantee of query latency on every computer. The
original receipt GUI filter, selected and empty reprint paths and safe
GroupInterval output refusal remain covered. No original query, fixture or
safety limit was changed.

### Original Keksrezepte parent form and digit-prefixed relation names

The Access 2003 query lexer accepts unbracketed contiguous
digit-underscore-letter identifiers (for example the original exported
`3_tbl_Rezepte` and `33_tbl_ZutatenRezept`), quoting them internally.
The independent nested-join regression checks missing-source detection,
qualified names, a result alias, correct arithmetic/results, unaffected
numeric exponents and unchanged quoted literals. Native SQLite numeric
tokenization is not changed.

The real Bridge test now imports both original Jet 4 tables into a disposable
project (with the verified MDB source hash), reads the exact original
`3_frm_Rezepte` layout and VBA artifacts and opens it in the native project
window. Its unchanged Form_Open runs to completion, maximizes the form and
selects the fourth and last real recipe. The selected ID and recipe-name
control match the independently read physical row, and neither table is
modified. Existing source-only inventory verification remains intact.
The 33_qry_ZutatenRezept original query now reaches the accurate missing
table diagnostic (3078 for 2_tbl_Nährwerte), rather than failing before
source resolution on the numbered names. The other original subform
depends on the absent 333_qry_NährwerteProRezProPerson saved query (3265).
Both linked controls explicitly refuse to expose unavailable child forms.
No nutrient data or missing query has been fabricated; this is parent form
execution, not full original recipe editing or nutrient-calculation parity.

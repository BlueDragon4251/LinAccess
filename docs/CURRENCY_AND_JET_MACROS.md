# Geldbeträge und benannte Jet-4-Makros

## Eine bestehende Datenbank ergänzen

1. Eine Projektkopie öffnen. Für Formulare, Berichte und VBA wird weiterhin ein passender Bridge-Export benötigt.
2. In der Projektleiste **Makros aus MDB ergänzen** wählen und die ursprüngliche Jet-4-Datei auswählen. Alternativ lässt sich ein mit `-MacrosOnly` erstellter Export über **Bridge-Export öffnen** laden.
3. Namen, Quelle und Aktionen in der Vorschau prüfen. Bei unterschiedlichen SHA-256-Fingerabdrücken können die Datenbank und die Formularquellen aus verschiedenen Bearbeitungsständen stammen. Die Ergänzung ist in diesem Fall gesondert zu bestätigen.
4. Nur vertrauenswürdige Quellen übernehmen. Der Import führt keinen Code aus. Anschließend können Formulare und VBA ein unterstütztes benanntes Makro über Ereignisse und `DoCmd.RunMacro` aufrufen. Beim direkten Start aus der Makrovorschau fragt LinAccess nach Bestätigung. Der native AutoExec-Start lädt keine importierten Makros.

Der Import liest die MDB mit MDBTools und vergleicht den Dateihash vor und nach dem Lesen. Für die unterstützte Struktur müssen die Katalogeinträge, das aktive Scripts-Verzeichnis und die Makroblöcke zusammenpassen. Die GUI hält die rekonstruierten Quellen im Speicher und speichert sie als gekennzeichnete SaveAsText-Darstellung im SQLite-Projekt. Die MDB bleibt unverändert. Der Import ergänzt leere Einträge der passenden Quelle, überspringt identische Quellen und bricht bei Konflikten die Transaktion ab.

Die native Rekonstruktion deckt das geprüfte, unbedingte Jet-4-Aktionsraster ab. Unbekannte Raster, unklare Zuordnungen oder Lücken führen zur Ablehnung. Der Textparser liest außerdem unterstützte klassische SaveAsText-Quellen mit Gruppen und Bedingungen. Er prüft alle Aktionen vor dem Start. XML-Makros und die Makroaktion `SendKeys` bleiben ausgeschlossen. Die VBA-Anweisung `SendKeys` besitzt einen separaten Adapter für native Steuerelemente.

Der Testbestand enthält vier benannte Makros mit acht Aktionen. Zwei Makros setzen die Fenstergeometrie über `MoveSize`. Ein Makro ruft eine Funktion mit `RunCode` auf. Das vierte enthält `SendKeys` und wird nur als Quelle angezeigt. Der vorhandene Bridge-Export enthält keine Makroquellen und hat einen anderen Quellfingerabdruck. Beide Stände bleiben getrennt prüfbar.

## Rechnen und Speichern

Ein als `CURRENCY_TICKS` deklariertes Feld speichert den Betrag in Einheiten von 0,0001 als vorzeichenbehaftete 64-Bit-Ganzzahl. Beispielsweise ergibt die Addition von 1 zu 0,0001 den Betrag 1,0001 und den Speicherwert 10001. Der SQL-Compiler prüft die Quelltypen auch bei Aliasnamen, qualifizierten Feldern, verschachtelten Joins, Sternprojektionen und unterstützten Unterabfragen. Ein unbewiesener Ausdruck in einer fremden SQL-View über Tickfeldern kann Fehler 3251 auslösen.

Addition, Subtraktion und Multiplikation mit belegten ganzzahligen Operanden behalten den Currency-Typ. Bei Division und unterstützten gemischten Rechnungen mit Gleitkommafeldern werden zunächst Beträge in der richtigen Einheit gebildet. Das Ergebnis ist dann Double und unterliegt dessen Genauigkeitsgrenzen. Für Vergleiche an den Grenzen des Currency-Bereichs sollten beide Seiten als Currency gebunden werden. Bestehende `CURRENCY_REAL`-Projekte behalten ihre bisherigen Speichergrenzen.

Gespeicherte Abfragen binden Ergebnisinformationen an das tatsächliche SQLite-Schema. Nach externen Schemaänderungen können die Ansichten neu installiert werden. Eine geänderte View darf keinen früheren Typnachweis verwenden. Die Regressionstests prüfen auch veränderte Abhängigkeiten, Rückabwicklung, Überläufe, Parameter, DAO, VBA, ComboBox und ListBox, die Zwischenablage und laufende Berichtssummen.

## Was die Verkaufstests belegen

Die unveränderte Bridge allein reproduziert weiterhin für zwei Eingabeereignisse Fehler 2485 an der Anweisung zum Öffnen des Zielformulars. Im zweiten Szenario wird nur das zu diesem Formular gehörige, geprüfte `MoveSize`-Makro innerhalb eines SQLite-Savepoints ergänzt. Das neue Fenster ist beim ersten `OnCurrent` das aktive Dokument. Die Formulare, das VBA und die gespeicherten Abfragen bleiben unverändert.

Der Test setzt auf der Arbeitskopie einen technischen Artikelpreis von 1,2345. Beide Tastaturabläufe verarbeiten je eine Einheit. Die Prüfung erwartet für Preis und Summe einmal exakt −12345 und einmal +12345 in der Datenbank. Nach jedem Durchlauf werden Preisänderungen, Buchung und Makroergänzung zurückgerollt. Ein kompletter Kassenabschluss mit Zahlung und Belegdruck ist damit noch offen.

Im separaten Abfragetest laufen 73 Abfragen direkt und fünf mit gebundenen Testparametern. Mit geöffneten Formularen kommen fünf direkte und drei davon abhängige Abfragen hinzu. Sie werden über DAO und die installierten SQLite-Ansichten auf Zeilen- und Spaltenzahl verglichen. Damit sind 86 der 100 Originaldefinitionen in mindestens einem geprüften Kontext ausführbar. Bei neun fehlen Quellen, bei drei fehlen referenzierte Spalten und zwei verknüpfte Änderungen bleiben blockiert. Mehrdeutige Werte für dieselbe Zielzeile werden abgewiesen.

## Einordnung

Die Prüfungen nutzen Qt unter Linux, synthetische technische Jet-4- und ACE-Dateien und Kopien der vorhandenen Originaldateien. Ein unabhängiger Ergebnisvergleich mit Microsoft Access 2003 steht weiterhin aus. Die offenen Anforderungen F014, F055, F067, F075, F088 und F129 bleiben im [festen Katalog](FIXED_WORK_CATALOG.md) geführt.

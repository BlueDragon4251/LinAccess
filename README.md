# LinAccess Native (C++20 / Qt 6) — Version 0.7.0, Entwicklungsstand

Native Linux-Desktopanwendung mit Tabellen-, Abfrage-, Formular- und
Berichtsentwurf sowie einer eigenen C++-VBA-/DAO-Teillaufzeit.
**Kein Python-Runtimebedarf.** Aktuelles Entwicklungsziel ist
Microsoft Access 2003 (Jet 4); neuere ACE-/ACCDB-Teilfunktionen
sind nicht der Maßstab für die aktuelle Freigabe.

> **Wichtig:** LinAccess ist eine Teilimplementierung, kein vollständiger
> Microsoft-Access-Ersatz für den Produktiveinsatz. Originalformulare können
> mit annähernder Originalanordnung unterstützt werden; VBA-/Jet-Verhalten,
> Layout und vollständige Originalabläufe sind noch nicht allgemein
> äquivalent. Lies vor einem Import [COMPATIBILITY.md](docs/COMPATIBILITY.md).

## Aktueller, geprüfter Umfang

- Der atomare Jet-4-Gesamtimport übernimmt nachgewiesene Schlüssel,
  Indizes, Beziehungen und Zellwerte. Weitere begrenzte native Typ-,
  Standardwert-, AutoWert- und Validierungsfunktionen sind separat getestet.
  Das ist keine Garantie für beliebige MDB-Objekte oder alle OLE-Inhalte.
  [Import](docs/MDB_IMPORT_REGRESSION.md),
  [AutoWert](docs/AUTONUMBER_IMPORT.md),
  [Original-Standardwerte](docs/ORIGINAL_TABLE_DEFAULTS.md).
- Eigene native Tabellen, gespeicherte Abfragen, Formulare und Berichte
  besitzen echte Designer und eine echte eingebundene VBA-/DAO-Laufzeit.
  Nachgewiesene physische Abfrageprojektionen und native Formular-Datenblätter
  können bearbeitet werden; andere Quellen bleiben schreibgeschützt oder
  werden ausdrücklich abgelehnt.
  [Abfrageprojektionen](docs/EDITABLE_QUERY_PROJECTIONS.md),
  [Formular-Datenblätter](docs/FORM_DATASHEET_VIEW.md),
  [freie Formulare](docs/FREE_FORM_CONTROLS.md).
- Die jüngere, passende Access-11-Testübergabe erweitert die historische
  Kassa-Regression: 29 Tabellen, 100 gespeicherte QueryDefs, 47 originale
  Formdefinitionen und ein Originaljournal mit 59.960 geprüften Zeilen.
  Native Einzel-/Gebinde-Barverkäufe mit Original-VBA und physischem
  Journal-/Rechnungsnachweis sowie Bon-Parken/Zurückholen sind auf
  wegwerfbaren Kopien verifiziert. Das gesamte Kassensystem einschließlich
  Anmeldung, Belegdruck, OP-Zahlung und Tagesabschluss ist noch nicht
  nachgewiesen vollständig lauffähig. Fehlende Originalquellen werden
  nicht durch erfundene Tabellen ersetzt.
  [Aktuelle Originalregression](docs/KASSA_ACCESS2003_BRIDGE_TEST.md).
- Lange Memo-Inhalte bleiben in den geprüften tatsächlichen Texteditoren
  erhalten (synthetische Regression mit über 40.000 UTF-16-Einheiten,
  Unicode und Zeilenumbrüchen).
  Formular-Datenblatt-Zoom, sichtbare Feldwahl, F2 und getrenntes
  Feld-/Datensatz-Undo sind in begrenzten nativen Kontexten geprüft.
  Suchen nach sichtbaren Feldern und formatierten Beträgen ist im echten
  schreibgeschützten Kassenjournal geprüft, einschließlich Treffern
  jenseits der früheren 10.000-Zeilen-Grenze. Native Tabellen,
  Abfrageergebnisse und beide Formularansichten unterscheiden Null und
  leere Zeichenketten im Suchdialog. Begrenztes Einzel- und Mehrfachersatz-
  Verhalten in nachgewiesenen bearbeitbaren Formularen benutzt die
  gewöhnliche Feld- und Datensatzprüfung; Testdaten bleiben getrennt
  von Originalbeständen. Keine vollständige Windows-Ereignisparität.
  [Formular-Datenblätter](docs/FORM_DATASHEET_VIEW.md).

Die folgenden Funktionsbeschreibungen und späteren Entwicklungsnotizen
enthalten auch ältere, abgegrenzte Implementierungsschritte. Maßgeblich
sind die jeweils verlinkten überprüften Teilumfänge, nicht ein pauschaler
Kompatibilitätsgrad.

Der [feste Arbeitskatalog mit 456 Punkten](docs/FIXED_WORK_CATALOG.md) ordnet
die Entwicklung in fünf Kategorien und 14 Unterkategorien. IDs und Gesamtzahl
bleiben fest; bestätigte Teilumfänge sind keine Access-2003-Paritätsquote.

[Geldbeträge und benannte Jet-4-Makros](docs/CURRENCY_AND_JET_MACROS.md)
beschreibt die Speichergrenzen, den MDB-Makroimport sowie den geprüften
Barverkauf. Die native Berichtslaufzeit bietet begrenzte
[Seitenvorschau, PDF und direkte Ausgabe](docs/OPEN_REPORT_RUNTIME.md).

## Build unter Ubuntu / Debian

Dieses Repository enthält zwei Access-2003-Testdatenbanken samt originalen
Bridge-Exporten in einem komprimierten, verlustfrei wiederherstellbaren
Git-Testpaket. Vor den vollständigen Regressionstests ausführen:

```bash
sudo apt install xz-utils unzip
./scripts/restore-fixtures.sh
```

Die Original-MDBs werden anhand von SHA-256 überprüft; nähere Hinweise zur
Vertraulichkeit und Pfadstruktur stehen unter [fixtures](fixtures/README.md).
Die vorhandene App ist **noch nicht Access-kompatibel genug, um das komplexe
Kassensystem vollständig auszuführen**. Der konkrete Entwicklungsauftrag an
Codex steht in [CODEX_HANDOFF.md](CODEX_HANDOFF.md).
Der Gesamtimport ist jetzt atomar und übernimmt exportierte Schlüssel, Indizes
und Beziehungen. Die Kassen-Regression fordert 29/29 Tabellen und prüft sämtliche
exportierten Zellwerte. Der Schema-Parserfehler mit MDBTools 1.0.1 ist behoben;
die früheren intermittierenden MDBTools-1.0.0-/EOF-Fehler sind hier bislang nicht
reproduziert. Details und verbleibende Grenzen:
[Import-Untersuchung](docs/MDB_IMPORT_REGRESSION.md).

Abhängigkeiten (je nach Distribution können die Paketnamen abweichen):
Boost.Multiprecision ab1.74 wird nur als Header beim Bauen benötigt; eine
zusätzliche Boost-Laufzeitbibliothek ist nicht erforderlich.

```bash
sudo apt update
sudo apt install build-essential libboost-dev cmake qt6-base-dev libqt6sql6-sqlite mdbtools mdbtools-dev pkg-config dpkg-dev file zlib1g-dev

cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build -j
./build/linaccess
```

Der GUI-Build kompiliert SQLite 3.54.1 aus dem mitgelieferten, per SHA3-256
geprüften offiziellen Quellarchiv. Dafür ist kein Download beim Build nötig.
Die private Bibliothek ersetzt kein Systempaket. Qt-SQL-Treiber und native
Adapter werden vor Verwendung auf dieselbe Backend-Identität geprüft;
Hintergrund und Aktualisierung: [SQLite-Backend](third_party/sqlite/README.md).
Auch ohne grafische Sitzung prüfbar: `./build/linaccess --check-sql-backend`.

VBA-Eingabedialoge `InputBox(...)`/`InputBox$(...)` verwenden einen echten
Qt-Dialog mit Text-/Abbruchrückgabe. Geprüfter Umfang und verbleibende Grenzen:
[InputBox-Laufzeit](docs/INPUT_BOX_RUNTIME.md).

DAO-Clone-/Bookmark-/Find-Suche kann den nativen Formulardatensatz wechseln,
einschließlich Validierung und zweier originaler generierter Suchhandler auf
vorbereiteten Testdaten. Ein weiterer Originalhandler enthält einen fehlenden
Controlverweis. Umfang und verbleibende Grenzen:
[DAO-Cursor und Formularsuche](docs/DAO_CURSOR_RUNTIME.md).

Kombofelder unterstützen zusätzlich native Wertlisten und Feldlisten aus
Abfragemetadaten, einschließlich mehrspaltiger Auswahl und gebundener Speicherung:
[dynamische Quelltypen](docs/DYNAMIC_COMBO_RUNTIME.md).

`Eval` und `Application.Eval` führen begrenzte native Access-Ausdrücke und
öffentliche VBA-Funktionen aus, einschließlich echter Formularverweise:
[Eval-Laufzeit und Grenzen](docs/EVAL_RUNTIME.md).

Öffentliche Standardmodulfunktionen können außerdem in tatsächlichen nativen
SQL-SELECTs und UPDATE-Berechnungen ausgeführt werden, mit geteiltem Modul-/Static-
Zustand. Deklarierte Geld-/Datumsrückgaben werden in unterstützten Projektionen
typisiert und gegen veraltete Funktionsdeklarationen geprüft. GUI-/DAO-Kontext,
allgemeiner Objekt-/Varianttransport und vollständige Jet-Typweitergabe bleiben offen:
[SQL-/VBA-Ausführung und Grenzen](docs/NATIVE_VBA_SQL.md).


Native Datensatzauswahl und begrenztes Löschen verwenden echte Transaktionen,
Bestätigungs-/Abbruchereignisse und `AllowDeletions`. Ein unveränderter
Original-Löschhandler ist auf synthetischen Zeilen direkt und per Button geprüft:
[Datensatz-Löschlaufzeit](docs/RECORD_DELETE_RUNTIME.md).

Neue Access-Importe erhalten AutoNumber-Markierungen und gespeicherte
Quellzählerstände auch nach gelöschten Zeilen. Neue Tabellen im Designer verwenden
dieselbe verwaltete 32-Bit-Vergabe. DAO reserviert die Nummer bei `AddNew`;
Abbruch und Workspace-Rollback geben sie nicht wieder frei. Der nachgewiesene
signed-Long-Übergang ins Negative ist implementiert. Genaue Grenzen und verbleibende
Jet-Abweichungen:
[AutoNumber-Import](docs/AUTONUMBER_IMPORT.md).

Begrenztes natives Datensatz-Kopieren/Anfügen verwendet die echte Zwischenablage
und erzeugt neue Schlüssel nur für tatsächliche AutoNumber-Felder. Der originale
Kopierhandler behandelt seinen manuellen Schlüsselfehler im Test:
[Clipboard-Laufzeit und Grenzen](docs/RECORD_CLIPBOARD_RUNTIME.md).

Eine `.deb`-Datei lässt sich nach dem Build erzeugen mit:

```bash
cpack --config build/CPackConfig.cmake -G DEB
./scripts/check-deb.sh ./linaccess-0.7.0-Linux.deb build/linaccess
```

Die Datei `.github/workflows/build-linux.yml` prüft Ubuntu 24.04 sowie Debian
12/13 und installiert die erzeugten Pakete. Nachweise erfolgreicher Läufe müssen
zum jeweils geprüften Commit passen; commitbezogene Ergebnisse und Grenzen
stehen im [Fortschrittsprotokoll](docs/PROGRESS.md).

`mdbtools` ist optional, aber zum Lesen von `.mdb` und versuchsweise `.accdb`
im Access-Inspektor erforderlich. Die Unterstützung ist je nach MDBTools-Version
und Dateiformat unterschiedlich. Access-Dateien werden dabei nie überschrieben.

Nur die C++-Parser-Tests (ohne Qt) mit GCC:

```bash
g++ -std=c++20 -Wall -Wextra -pedantic -Isrc \
    tests/core_tests.cpp src/vba_analyzer.cpp src/vba_runtime.cpp \
    src/vba_expression.cpp src/vba_currency.cpp src/vba_decimal.cpp \
    src/vba_round.cpp src/vba_calendar.cpp src/vba_array.cpp src/csv.cpp -o core_tests
./core_tests
```

Oder, wenn CMake verfügbar ist, ohne Qt:

```bash
cmake -S . -B build-core -DLINACCESS_BUILD_GUI=OFF
cmake --build build-core
ctest --test-dir build-core --output-on-failure
```

## Funktionen in dieser Entwicklungsstufe

Selbst angelegte Berichte öffnen jetzt dieselbe native Report-Laufzeit mit SQL,
VBA-Ereignissen, Seitenansicht und PDF. Der automatische Spaltenentwurf bleibt
begrenzt; siehe [eigene Berichte](docs/NATIVE_STORED_REPORTS.md).
Im Berichtsentwurf bietet **Gruppieren und sortieren** bis zu zehn Feldstufen mit
Gruppenkopf, Gruppenfußberechnung und getrennter Berichtssumme; der
[geprüfte native Umfang und seine Grenzen](docs/NATIVE_REPORT_GROUPING.md) gelten
für beliebige eigene Datenquellen. Vollständige Access-Druckparität bleibt offen.

Die native klassische Oberfläche ist unter **Ansicht → Klassische Oberfläche**
umschaltbar; die Auswahl wird gespeichert. Sie bildet eine klassische Qt-Grundlage,
keine nachgewiesene pixelgenaue Access-2003-Oberfläche. Details: [Darstellung](docs/CLASSIC_INTERFACE.md).

- Neue `.linaccess`-Datei als SQLite-Projekt, oder bestehendes SQLite-Projekt öffnen
- Tabellen mit einfachen Datentypen erstellen, Datenansicht mit manueller Speicherung
- Auf geschlossenen Tabellen über **Ansicht → Tabellenfelder bearbeiten** normale Felder mit Typ, Textgröße und Standardwert ergänzen oder nach Bestätigung löschen; [Umfang und Grenzen](docs/DAO_TABLEDEF_FIELDS.md)
- Auf ausgewählten Tabellen über **Ansicht → Tabellenindizes bearbeiten** normale/Unique-Indizes mit geordneten ASC-/DESC-Feldern anlegen und löschen; [Umfang und Grenzen](docs/DAO_INDEXES_RUNTIME.md)
- Über **Ansicht → Beziehungen bearbeiten** numerische Beziehungen mit echter Integritätsprüfung/Kaskaden oder ausdrücklich ohne Integritätsprüfung verwalten; [Umfang und Grenzen](docs/DAO_RELATIONS_RUNTIME.md)
- Gespeicherte SQL-SELECT-Abfragen mit [visuellem Datenquellenentwurf](docs/VISUAL_QUERY_DESIGNER.md): echte Tabellen/gespeicherte Auswahlabfragen, Felder und Aliase, Kriterien, Parameter, berechnete Felder, TOP mit Gleichständen, Gruppierung/Aggregate und begrenzte INNER-/LEFT-/RIGHT-Verknüpfungen mit Quellenaliasen, Selbstverknüpfungen und zusammengesetzten Schlüsseln. Tabellenerstellungs-/Anfügeabfragen sowie begrenzte Aktualisierungs-/Löschabfragen für einzelne Tabellen werden ebenfalls visuell erstellt und erst über Ausführen gestartet. Derselbe Entwurf erstellt Formular- und Berichtsquellen. Schreibbare Abfrageformulare sind nur über [nachgewiesene physische Projektionen](docs/EDITABLE_QUERY_PROJECTIONS.md) und die dokumentierten [Formular-Datenblatt-Kontexte](docs/FORM_DATASHEET_VIEW.md) unterstützt; andere Abfrageformulare bleiben schreibgeschützt.
- Abfragen im Navigator per Doppelklick oder Enter als Datenblatt öffnen (bearbeitbar nur bei nachgewiesener physischer Projektion, sonst schreibgeschützt); Aktionsabfragen öffnen den Entwurf ohne Ausführung. Kontextmenü und Ansicht-Menü bieten Entwurf, schreibgeschütztes Datenblatt und Objektverwaltung.
- [Objektabhängigkeiten](docs/NATIVE_OBJECT_DEPENDENCIES.md) im Navigator: direkte gespeicherte Datenquellen und fehlende/mehrdeutige Namen sehen, ohne Abfragen auszuführen oder Quelltext umzuschreiben.
- Native Aktionsmakros erstellen, speichern und über `DoCmd.RunMacro` ausführen;
  Umfang und Grenzen: [Makrolaufzeit](docs/NATIVE_MACROS_RUNTIME.md).
  [Formularereignisse zuordnen](docs/NATIVE_FORM_EVENT_DESIGNER.md) geht im nativen Designer.
- [Eigene Standardmodule](docs/NATIVE_STANDARD_MODULES_RUNTIME.md) erstellen und bearbeiten;
  unterstützte öffentliche Funktionen aus VBA und SQL verwenden;
  [Application.Run](docs/NATIVE_APPLICATION_RUN.md) ruft öffentliche Funktionen und Subs dynamisch auf.
- Einfache tabellengebundene Formulare definieren und Datensätze damit bearbeiten
- Pro Formular VBA-Quelltext speichern; `.bas`/`.cls`-Textdateien laden und auf
  Prozeduren bzw. Abhängigkeiten statisch untersuchen. Originalbytes importierter
  Module werden zusätzlich als Base64 gesichert; die Editoransicht geht noch
  von UTF-8 aus.
- **VBA-Teilinterpretation** für native Formulare und importierte VBIDE-Module:
  `Form_Load`, `btnSpeichern_Click`, `btnAktion_Click`, `MsgBox`,
  `If/Else/End If`, `Dim`, Variablen, Rechenausdrücke und Vergleiche,
  `For/Next`, `For Each`, `Exit For`, `Exit Sub/Function`, `Me!Feld = ...`, `&`-Verkettung,
  einige Standardfunktionen (`IsNull`, `Nz`, `Len`, `CStr`, `CLng`,
  `CDbl`, `UCase`, `LCase`, `Abs`), `DoCmd.RunCommand acCmdSaveRecord`,
  `DoCmd.Maximize` und `DoCmd.GoToRecord , , acLast`.
  Das Ereignis `Form_Open(Cancel As Integer)` wird unterstützt und kann
  durch Setzen von `Cancel` die Formularöffnung abbrechen.
  **Keine vollständige Microsoft-VBA-Runtime; DAO nur als Teilmenge, COM nicht implementiert.**
- SQL-basierte Tabellenberichte als HTML-Vorschau und PDF
- Microsoft Access-Dateien über MDBTools **lesend** untersuchen: Tabellen,
  gespeicherte SQL-Abfragen, sichtbare Formular-/Bericht-/Modulnamen und Beziehungen
  aus dem Jet-Katalog `MSysObjects`. Abfragen werden auf mögliche fehlende
  Tabellenreferenzen geprüft.
- Begrenzter Tabellenimport als native SQLite-Projektkopie mit typisierten
  Feldern und echten NULL-Werten. Nachgewiesene Primärschlüssel und Indizes
  werden erhalten; Beziehungen werden beim Gesamtimport berücksichtigt.
  Vollständige Access-Standardausdrücke, beliebige OLE-Nutzdaten und
  Originaldatei-Rückschreiben bleiben nicht allgemein unterstützt.
  Siehe [MDB-Import](docs/MDB_IMPORT_REGRESSION.md) und die verlinkten Typgrenzen.
- Im MDB-Inspektor können **alle Tabellen auf einmal** atomar ins
  LinAccess-Projekt kopiert werden. Gleichnamige vorhandene Zieltabellen
  oder ein fehlgeschlagener Import führen zum Abbruch ohne Teiländerungen.
  Das Access-Original wird nicht überschrieben.
- Objekt-Metadaten als `metadata_only` mit Ursprungsdatei-Hash im eigenen
  Projekt katalogisieren (ohne ausführbaren VBA-/Formulardesigner-Import).
- Importprotokoll `_la_import_log` für nachträgliche Nachvollziehbarkeit
- Access-Bridge-Import für Quellartefakte aus einer separaten Windows/Access-
  Exportbrücke mit SHA-256-Prüfung und transaktionaler SQLite-Speicherung
- Importierte VBA-Module können im Objektkatalog auf Prozeduren untersucht
  und per Klick mit dem eingeschränkten C++-Interpreter
  ausgeführt werden. Der Import eines VBIDE-Moduls und anschließende Ausführung
  seiner `Form_Load`-Prozedur sind automatisiert getestet.
- Die Bridge zeigt nach dem Import eine statische VBA-Zusammenfassung mit
  Prozeduranzahl und erkannten Access-/Windows-Abhängigkeiten. Deutsche
  VBA-Ereignisnamen mit Umlauten werden dabei erkannt; einfache Prozeduren
  mit solchen Namen können in der eingeschränkten Laufzeit starten.
- VBA aus einem Bridge-Paket kann in ein natives LinAccess-Formular übernommen,
  dem Formularereignis zugeordnet und dort mit Feld-/Speicher-Host ausgeführt werden.
  UTF-8/UTF-16LE und Windows-1252 werden in der Editoransicht unterstützt;
  Originalbytes bleiben separat gespeichert.
- Access-2003-`SaveAsText`-Formulare können jetzt im ursprünglichen
  **TWIP-Koordinatensystem** als Qt-Layout geöffnet werden. Unterstützte
  Controlarten: Textfelder, Labels, Buttons, Kombinationslisten, Checkboxen,
  Unterformular-Startschaltflächen und einfache Rahmen. Gebundene direkte
  SQLite-Tabellen können über diese Ansicht gelesen, bearbeitet und gespeichert
  werden. Für direkt gebundene Tabellen dient SQLite-`rowid` als Schlüssel.
- Klicks auf importierte Schaltflächen rufen `Name_Click` im originalen
  `Form_...`-VBA-Modul auf. `Form_Open`, `Form_Load` und `Form_Current` werden
  beim Öffnen versucht, ohne zusätzliches VBA-Zustimmungsfenster. Neben den
  bisherigen Befehlen kennt der Interpreter nun `DoCmd.RunSQL`,
  `CurrentDb.Execute`, `DoCmd.OpenForm`, `GoToRecord acNext/acNewRec`,
  `DoCmd.Requery`, `Me.Control.Visible`, `.SetFocus`, `.Requery`,
  native `Filter`/`FilterOn`-Eigenschaften mit Filterleiste ([Nachweise](docs/NATIVE_FILTERS.md)),
  parameterisierte Sub-/Function-Aufrufe, ByVal/ByRef, lokale Fehlerhandler
  mit Labels/Resume und VBA-Zeilenfortsetzung `_`. Gebundene Update-/Dirty-/
  Navigations-/Schließereignisse samt Cancel werden getestet; siehe
  [Ereignisse](docs/FORM_EVENTS.md).
  **SQL-Aktionen wirken direkt auf die geöffnete SQLite-Projektkopie**, auch
  bei `DELETE`, `UPDATE`, `DROP TABLE` und `INSERT`. Es erscheint keine
  LinAccess-spezifische Sicherheitsabfrage vor jeder VBA-Anweisung.
- Begrenzte native Date-Variants mit typisierten VBA-/DAO-/Formularwerten,
  CDate, DateSerial, TimeSerial und DateAdd sowie geprüften Datumsprojektionen
  in SQL; regionale Formate und vollständige Datumsparität bleiben offen.
  Siehe [Datumslaufzeit](docs/DATE_RUNTIME.md).
- Importierte Access-Abfragen laufen im Navigator über einen begrenzten Jet-SQL-
  Adapter mit Parameterdialogen, DAO-QueryDefs, TOP-Sortiergleichständen, eager
  IIf und begrenzter nativer Datumsformatierung für SQL/VBA-Format$. Gespeicherte Abfragen können Formular-Datenquellen sein, mit begrenzter Bearbeitung bei nachgewiesener physischer Projektion.
  78/100 Kassenabfragen werden ausgeführt (73 ohne zusätzliche Parameter, fünf mit
  Datenparametern und geprüften positiven Ergebnissen), bisher ohne Access-Referenzergebnis;
  SQL-Verweise auf geöffnete Forms/Formulare und Reports/Berichte lesen echte
  Controlwerte, auch in gespeicherten Abfragen; [Umfang und Tests](docs/SQL_OBJECT_VALUES.md).
  siehe [Abfrageadapter](docs/QUERY_ADAPTER.md). Der native Berichtspfad bietet
  begrenzte Mehrdatensatz-Paginierung, PDF-Ausgabe, Abschnittsseitenwechsel und
  Aggregate; vollständige Access-Berichts-/Druckkompatibilität fehlt weiterhin.
  Grenzen: [Aggregate](docs/REPORT_AGGREGATES.md),
  [Textwachstum](docs/REPORT_CANGROW.md) und [Fußbereichsentwurf](docs/NATIVE_REPORT_FOOTER_DESIGN.md).
  Drei originale Open-/Close-Paare laufen
  automatisch. Sechs von neun Originalquellen binden 54 nicht-NULL-Textfelder;
  siehe [Berichtsereignisse](docs/REPORT_EVENTS.md). Der native CommandBars-
  Adapter ist in [Druckvorschau](docs/PRINT_PREVIEW_ADAPTER.md) beschrieben.
- Importierte Formulare bieten native `Forms`-/`Controls`-Sammlungen einschließlich
  `Me.Controls`, tatsächlicher formulierübergreifender Datenänderungen und
  geprüfter Qt-Objektlebensdauer. Die Implementierung bleibt eine Teilmenge;
  siehe [Formular-Objektmodell](docs/FORM_OBJECT_MODEL.md).
- Für ein per Windows-Bridge importiertes Formular gibt es die Aktion
  **Als natives Formular übernehmen (Teilkonvertierung)**. Sie liest
  `RecordSource` und gebundene `ControlSource`-Felder aus `SaveAsText`, gleicht
  sie mit einer bereits in SQLite importierten Tabelle ab und verknüpft das
  gleichnamige importierte `Form_...`-VBA-Modul mit dem neuen Formular.
  Die ältere **Teilkonvertierung** übernimmt weiterhin nicht das
  Access-Layout; hierfür die neue gesonderte Access-Layoutansicht benutzen.
- Native Formulare können auch auf importierten SQLite-Tabellen ohne `id`-Spalte
  arbeiten (SQLite-`rowid`-Fallback).
  Der Formulardesigner unterstützt außerdem gespeicherte Abfragen und einzeilige,
  parameterfreie SELECT-Datenquellen; Feldlisten stammen aus vorbereiteten
  Abfragen. Schreibzugriff erfordert die [nachgewiesene physische Projektion](docs/EDITABLE_QUERY_PROJECTIONS.md)
  und den [geprüften Formular-Datenblatt-Kontext](docs/FORM_DATASHEET_VIEW.md),
  sonst bleibt der Zugriff lesend. [Älterer Entwurfsumfang](docs/NATIVE_QUERY_FORM_DESIGN.md).
  Eigene Startformulare sind über **Extras → Projekt-Startoptionen**
  konfigurierbar; beim externen Dateistart werden AutoExec und das
  Startformular nicht ausgeführt. [Native Startoptionen](docs/CLASSIC_INTERFACE.md#native-project-startup-form).
- Eigene Abfragen/Formulare/Berichte und unterstützte eigenständige
  native Tabellen (inklusive Daten und AutoWert-Stand) lassen sich im
  aktuellen Projekt kopieren; Formulare und Berichte auch umbenennen/löschen. Native
  DoCmd-/Makro-Befehle verwenden dieselben geprüften Katalogoperationen.
  [Umfang](docs/NATIVE_DOCUMENT_CATALOG.md).
- **Freie Formularerstellung:** Ungebundene und leere Formulare sowie eigene
  Textfelder, Labels, Schaltflächen, Checkboxen, Kombinations- und Listenfelder
  mit tatsächlicher VBA-/SQL-Laufzeit und Designer-Undo.
  [Umfang und Grenzen](docs/FREE_FORM_CONTROLS.md).

**Nicht implementiert:** vollständige Original-VBA-Ausführung, wirklich
pixelidentische Form-/Report-Rekonstruktion, eingebettete Access-Makros,
vollständige DAO-/ADO-Unterstützung, ActiveX, Windows-COM, Jet/ACE-SQL und 1:1-Konvertierung.

## Reale Access-2003-Regression

Mit einer echten Access-2003-Datei `Keksrezepte.mdb` (JET4) wurde der neue
Adapter getestet: **2 Tabellen mit 4 + 35 Zeilen, 4 Formulare, 1 Bericht,
3 Benutzerabfragen und 1 Beziehung**. Der typisierte Import, NULL-Erhaltung,
ein fehlgeschlagener Doppelimport und der unveränderte SHA-256-Fingerabdruck
der Originaldatei sind automatisiert geprüft. Weitere 16 versteckte
Access-Systemabfragen wurden katalogisiert.

Details: [Testbericht](docs/KEKSREZEPTE_2003_TEST.md).

Der vom Nutzer mit Access 365 erzeugte **echte** Bridge-Export dieser Access-2003-
MDB wurde zusätzlich erfolgreich auf Linux eingelesen: **26 Quellobjekte**, davon
**4 Formulare, 1 Bericht, 19 Abfragen und 2 VBA-Klassenmodule**. Der Quelltext
enthält **8 Ereignisprozeduren**. Eine der beiden Prozeduren mit ausführbaren
Anweisungen (`Form_Open`) wurde in der C++-Laufzeit mit ihren zwei realen
`DoCmd`-Hostaktionen getestet. Die andere (`Menge__g__AfterUpdate`) verwendet
noch nicht implementierte Access-Formreferenzen, `SetFocus`, `Close` und
`OpenForm`. Sie läuft **nicht** originalgetreu. Siehe
[Bridge-Regression](docs/KEKSREZEPTE_BRIDGE_TEST.md).

Der neuere, SHA-geprüfte Access-11-Handoff enthält für Keksrezepte 26
Quellobjekte und zwei zusätzliche Metadatenobjekte. Der tatsächliche
Bridge-Import und die Originalöffnung von `3_frm_Rezepte` mit vier
Rezeptdatensätzen sind geprüft. Drei Original-TextBoxen besitzen
`EnterKeyBehavior=True`, ihre gebundenen Felder `Anleitung`,
`Anmerkungen` und `Anleitung1` fehlen allerdings in der übergebenen
physischen Tabelle `3_tbl_Rezepte`. Auch die beiden fehlenden
Unterformularquellen werden nicht erfunden oder ersetzt. Die echte
Rezeptbearbeitung ist daher nicht vollständig bestätigt.

Ein historischer umfangreicher Realtest aus **Access 2003 selbst** liegt ebenfalls
vor: `Kassa_CSE_V2.0.mdb`. Die damalige Windows-Bridge hat **192 Objekte** fehlerfrei
exportiert, alle Hashes wurden überprüft. Auf Linux wurden 47 Formulare,
9 Berichte, 100 Abfragen, 4 Access-Module und 32 VBA-Dateien importiert.
Der statische Analyzer erkennt **187 VBA-Prozeduren**, führt beim Import
jedoch **keinen** fremden Code aus. 23 Formulare nutzen direktes SQL als
Datenquelle, lediglich 10 sind unmittelbar tabellengebunden.
Die Bestandsanwendung ist **noch nicht lauffähig**, insbesondere wegen
der weiterhin unvollständigen VBA-/Objekt-/SQL-Semantik. Elf originale
Tastatur-Schaltflächen samt Parameterhelfer sowie ein DAO-Einfügehandler
werden inzwischen separat gegen Testkopien ausgeführt; siehe
[DAO-Laufzeit](docs/DAO_RUNTIME.md).
In Version 0.7 wurden alle **47 realen Access-2003-Formdefinitionen** mit
dem Layout-Parser geprüft: Nach Korrektur der Blockzuordnung werden 879 Controls
und 86 sichtbare CommandButtons erkannt. Unterstützte Widgets aller 47 Formulare
werden in der Strukturregression instanziiert. Ein echter Qt-Klick mit VBA-`CurrentDb.Execute` wird gegen eine
separate SQLite-Testtabelle ausgeführt. Das belegt **nicht**, dass die
Original-Kassenaktionen bereits laufen.
Auch der tabellarische MDB-Import wurde direkt an der originalen Kassen-MDB
getestet: **29 von 29 Tabellen** konnten als typisierte SQLite-Kopien angelegt
werden. Die vorhandene `Foto`-BLOB-Spalte enthielt im Test keine nicht-NULL-
Werte. Die Regression prüft exportierte Schlüssel/Indizes, Beziehungen und
sämtliche Zellen einschließlich NULL. Exakte Jet-Typen, Standardwerte und
OLE-Nutzdaten sind weiterhin nicht allgemein erhalten.
Details: [Kassen-Regression](docs/KASSA_ACCESS2003_BRIDGE_TEST.md).

Die ausdrücklich zur Veröffentlichung freigegebenen synthetischen Testdaten
liegen getrennt im Testdatensatz-Bereich. Weitere bereitgestellte MDB-Dateien
werden nicht automatisch mit dem Entwicklungscode veröffentlicht. Für eigene
lokale Regressionstests:

```bash
cmake -S . -B build -DLINACCESS_REAL_MDB_FILE=/pfad/zu/Keksrezepte.mdb
cmake --build build -j2
ctest --test-dir build --output-on-failure
```

Der echte Windows-Bridge-Regressionstest lässt sich mit
`-DLINACCESS_REAL_BRIDGE_DIR=/pfad/zu/Keksrezepte-Bridge` aktivieren.
Für das komplexe Projekt gibt es den weiteren optionalen Pfad
`-DLINACCESS_COMPLEX_BRIDGE_DIR=/pfad/zu/Kassa_CSE_V2.0-Bridge-2003-Retry`.
Die Original-MDB lässt sich über
`-DLINACCESS_COMPLEX_MDB_FILE=/pfad/zu/Kassa_CSE_V2.0.mdb` zusätzlich als
vollständiger Tabellenkopie-Regressionstest verwenden.

## Access Bridge: Metadaten auf Windows exportieren

Auf einem Windows-PC **mit Microsoft Access**:

```powershell
powershell.exe -NoProfile -File .\bridge\Export-LinAccessBridge.ps1 `
    -DatabasePath "C:\Data\Kunden.accdb" `
    -OutputDirectory "C:\Data\LinAccessExport"
```

Mit zwei installierten Access-Versionen verwendet `Access.Application` den
als Standard registrierten COM-Server, auf dem Nutzerrechner war das **Access
365**. Für einen neuen, tatsächlich mit **Access 2003** durchgeführten Export:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\bridge\Export-LinAccessBridge.ps1 `
    -DatabasePath "C:\Data\Keksrezepte.mdb" `
    -OutputDirectory "C:\Data\LinAccessExport-2003" `
    -AccessProgId "Access.Application.11" `
    -RequiredAccessMajorVersion 11
```

Die Version wird nach COM-Aktivierung geprüft, **vor** dem Öffnen der
temporären MDB-Kopie. Bei fehlender Registrierung oder Rückgabe von Version
`16.x` bricht das Skript ab, statt behauptete Access-2003-Daten auszugeben.
Eine Zweitinstallation registriert ihre COM-Version nicht zwangsläufig
separat. `-ExecutionPolicy Bypass` gilt nur für diesen Prozess; Skripte vor
Ausführung prüfen und ausschließlich aus vertrauenswürdiger Quelle starten.

- Der Zielordner muss leer sein. Das Skript öffnet eine temporäre **Kopie** der
  Access-Datei und prüft den SHA-256-Fingerabdruck des Originals vor und nachher.
- Es versucht, Automatisierungsmakros vor dem Öffnen zu deaktivieren und bricht
  ab, wenn diese Sicherheitsbedingung nicht bestätigt werden kann. Trotzdem
  ausschließlich eigene oder vertrauenswürdige Access-Dateien verwenden.
- `SaveAsText` ist keine zugesicherte, stabile Access-Konvertierungs-API.
  Formulare und Berichte können je nach Version fehlschlagen. Fehler werden
  im `manifest.json` sichtbar, nicht stillschweigend ignoriert.
- VBIDE-Modul-Export benötigt gegebenenfalls vertrauenswürdigen Zugriff auf
  das VBA-Projekt. Das Skript verändert keine Trust-Center-Einstellungen.
- Wenn `VBComponents.Export` für ein Modul fehlschlägt, versucht die Bridge
  als Fallback die tatsächlichen `CodeModule.Lines` als UTF-8-Quelltext zu sichern.
  Das erhält den ausführbaren Quelltext, aber keine Designer-/Klassen-Binärdaten.
- In Linux: `.linaccess`-Projekt erstellen → **Access untersuchen** →
  `.mdb` auswählen → **Alle Tabellen in Projektkopie übernehmen** →
  **Bridge-Export öffnen** → Exportordner wählen.
  Artefakte werden zunächst nur kopiert und geprüft. Anschließend können
  importierte Formulare über **Access-Formular öffnen** mit den positionsgetreu
  gelesenen Standardcontrols aufgerufen und unterstützte VBA-Events ausgeführt
  werden; nicht unterstützte Access-Funktionen melden weiterhin Fehler.
- Für formgebundene Ereignisse: Formulardesigner öffnen →
  **VBA aus Bridge übernehmen** → Modul auswählen → speichern → Formular öffnen.
  Bei einfachen tabellengebundenen Formularen alternativ das importierte
  Formular öffnen und **Als natives Formular übernehmen** wählen. Ein
  vorheriger Import seiner Tabelle ist nötig; der Export reproduziert
  ausdrücklich nicht dessen ursprüngliche UI.
- Die Bridge wurde mit einem **vom Anwender unter Microsoft Access 365**
  exportierten echten Access-2003-Projekt auf der Linux-Importseite getestet.
  Der Windows-seitige Export wurde dabei nicht selbst instrumentiert; aus
  einem fehlerfreien Manifest folgt keine allgemeine VBA-Kompatibilität.
- Für die Linux-Importoberfläche liegt unter `examples/bridge_sample` ein
  **synthetisches**, SHA-256-konsistentes Testpaket. Es enthält **keine echte**
  Access-Datei und testet deshalb keine Microsoft-Access-Kompatibilität.

## Native DAO-Teilmenge

Tabellenrecordsets können jetzt per VBA geöffnet, durchlaufen und mit
`Edit`/`AddNew`/`Update`/`Delete` verändert werden. Ein echter Qt-Klick führt den
unveränderten Kassenhandler `SF_Ende_Kassa_Click` gegen eine SQLite-Testkopie aus.
Das belegt einen Originalhandler, keine vollständige Kassen-/VBA-Kompatibilität.
Unterstützung, Tests und offene Grenzen stehen unter [DAO-Laufzeit](docs/DAO_RUNTIME.md).
Der lesende [Beziehungskatalog](docs/DAO_RELATIONS_RUNTIME.md) erschließt originale
Beziehungsnamen und geordnete Primär-/Fremdfelder aus realen Importen; vollständige
DAO-Katalogmutation und Jet-Parität bleiben offen.
`Recordset.GetRows(Anzahl)` liefert bei ausdrücklich positiver Zeilenzahl echte
zweidimensionale Variant-Arrays mit typisierten Feldwerten; VBA-Indizierung,
Dimensionsgrenzen und mehrdimensionales `ReDim Preserve` sind nativ angebunden.
`ReDim ... As Typ` prüft außerdem primitive Elementtypen in vorhandenen
Variant-Variablen; `Set` erhält native Objektverweise in Array-Zellen, und
`As Object` initialisiert sie mit `Nothing`. Feste/typisierte Array-Deklarationen
sind noch nicht vollständig.
Optionale Defaults und vollständige DAO-/Array-Parität bleiben offen;
siehe [Datenübergabe](docs/DAO_GETROWS_RUNTIME.md).


## Experimentelle VBA-Ausführung

Dieser Code wird vom neuen C++-Teilinterpreter in einem LinAccess-Formular
unterstützt:

```vb
Private Sub Form_Load()
    MsgBox "Formular geöffnet"
End Sub

Private Sub btnSpeichern_Click()
    If IsNull(Me!Nachname) Then
        MsgBox "Bitte Nachnamen eingeben"
        Exit Sub
    End If
    DoCmd.RunCommand acCmdSaveRecord
End Sub
```

Die native Laufzeit führt die dokumentierte Teilmenge mit echten Formular- und
DAO-Effekten aus. Normale SQL-Aktionen benötigen keine zusätzliche Zustimmung
pro Aktion. Nicht unterstützte Syntax wird vor dem Prozedurstart gemeldet;
Laufzeitfehler können nach bereits ausgeführten Anweisungen auftreten.
**Generische COM-/ActiveX-/Windows-API-Ausführung fehlt; DAO ist eine Teilmenge.**
Der [Kalenderadapter](docs/CALENDAR_RUNTIME.md) und
[With, Tastatureingaben und SELECT INTO](docs/WITH_KEYBOARD_RUNTIME.md) sind mit
Originalartefakten getestet. Positionsparameter, begrenztes ByRef/ByVal und
Label-Fehlerhandler sind implementiert. Arrays, Select Case, While/Wend,
allgemeine Klassen, vollständige Typkonvertierung und ein vollständiger
VBA-Parser fehlen weiterhin. Die gesamte Kassen-Verkaufskette läuft noch nicht.

Ein zusätzlich unterstütztes Beispiel:

```vb
Public Function Summe() As Long
    Dim i As Long
    Dim wert As Long
    wert = 0
    For i = 1 To 4
        wert = wert + i
    Next i
    Summe = wert
End Function
```

Diese Funktion liefert im eingeschränkten Interpreter `10` zurück.

## Build-Status

Letzter vollständiger lokaler Lauf (Debian 13 / GCC 14 / Qt 6.8,418719d):
**48/48 Tests**, einschließlich vollständigem 29-Tabellen-Zellvergleich und
originalem Kassen-DAO-Buttonereignis. Separate unveränderliche e2d64c9-Kopien
bestehen lokal Debian12/Qt6.4 und Ubuntu24.04/Qt6.4 ebenfalls mit jeweils48/48,
Paketinstallation, Build-ID, SQLite und Fixture-Hashes. Der folgende kleine
OpenRecordset-Modus-Fix ist gezielt geprüft; exakte Grenzen und neueste Belege
stehen in [PROGRESS.md](docs/PROGRESS.md). GitHub startet die aktuellen Jobs wegen
Kontozahlungs-/Ausgabenlimits nicht. Lokale Containerprüfungen sind keine neuen
GitHub-CI-Erfolge und kein Windows-Access-/Gesamtparitätsnachweis.

Früherer Referenzstand:

**Verifiziert:** Ubuntu 24.04 / GCC 13 / Qt 6.4 / CMake 3.28:

- Native GUI und C++-Kern wurden erfolgreich kompiliert.
- `ctest` besteht mit 8 Tests (bei Vorliegen beider privaten MDB-/Bridge-Testdateien): VBA-/CSV-Kern, echte JET4-MDB mit typisiertem
  Import, echter MDB-Katalogimport über eine Qt-Offscreen-Oberfläche sowie
  Bridge-Import und Manipulationsschutz und realer Bridge-Export mit
  Ausführung von `Form_Open` und komplexer Bridge-Import mit 192 Quellen
  **ohne** Ausführung von Original-Kassen-VBA (Qt-Offscreen),
  47 reale Layouts/Qt-Eventausführung und **29/29** kopierte Kassen-Tabellen.
- Die App startet mit `QT_QPA_PLATFORM=offscreen` ohne Absturz.
- Ein installierbares Paket `linaccess-0.7.0-Linux.deb` wurde gebaut und sein
  Inhalt mit `dpkg-deb` geprüft. Die benötigten Qt-Bibliotheken werden über
  Paketabhängigkeiten installiert.

**Noch nicht verifiziert:** interaktive Desktop-Bedienung auf einem echten
Linux-Desktop, reale `.accdb`-Dateien, reproduzierbarer Windows-
PowerShell-Bridge-Build an allen Access-Versionen, volle VBA-Kompatibilität.

## Debian- und Ubuntu-Pakete

Der Quellcode baut mit C++20, CMake und Qt 6.4+ auf beiden Systemfamilien.
GitHub Actions enthält getrennte Jobs für **Ubuntu 24.04**, **Debian 12**
und **Debian 13**: jeder Job erstellt ein auf seiner Distribution gebautes
`.deb`-Paket. Die aktuellen bestätigten Läufe sind im Fortschrittsprotokoll verlinkt.

Ein unter Ubuntu 24.04 erzeugtes `.deb` ist wegen der Qt-6-`t64`-Paketnamen
ausdrücklich **nicht** als Debian-12-Paket freigegeben. Für Debian ist ein
separat auf Debian gebautes Paket bzw. Selbstkompilierung notwendig.

## Architektur

```text
Qt Widgets GUI
  ├─ SQLite-Projekt / Tabellen / Abfragen
  ├─ Native Formulare und Berichte (neue LinAccess-Objekte)
  ├─ Access Inspector → MDBTools (Typkopie / Objektkatalog / Jet-SQL)
  ├─ Access Bridge → Quellobjektkatalog und SHA-256-Prüfung
  └─ VBA-Modulkatalog → Analyse + experimentelle Teilinterpretation
                          └─ später vollständige VBA-Laufzeit + Access-Objektmodell
```

Neue `.linaccess`-Dateien sind SQLite-Datenbanken mit reservierten
Metadatentabellen `_la_objects`, `_la_import_log` und `_la_access_artifacts`.

Unter Linux ist der Dateityp `.linaccess` in der Desktop-Datei und MIME-
Definition des DEB-Pakets registriert. Eine vorhandene native Projektdatei
kann direkt per Doppelklick (wenn der Desktop LinAccess als Handler verwendet)
oder mit `linaccess "/Pfad/Projekt.linaccess"` geöffnet werden. Beim externen
Dateistart wird AutoExec absichtlich übersprungen; für den normalen Start
eines vertrauenswürdigen Projekts kann es in LinAccess über Datei → Öffnen
erneut geöffnet werden. Mit `linaccess --check-project "/Pfad/Projekt.linaccess"`
lässt sich der native Projektkatalog ohne GUI und ohne Datenänderung prüfen.
Neue Projekte werden nur über Neu angelegt; explizites Öffnen einer
vorhandenen allgemeinen SQLite-Datenbank in LinAccess bleibt möglich.


## Nächste, in dieser Reihenfolge geplante Schritte

1. Weitere echte Testdateien (insbesondere ACCDB) und interaktive UI-Tests
2. Den typisierten Import um Schlüssel, Beziehungen, Indizes, Standardwerte
   und Jet/ACE-Abfragekonversion erweitern
3. Windows-Export-Brücke mit weiteren Access-Versionen testen und die bereits
   begonnene `SaveAsText`-Teilkonvertierung auf mehr Formelemente erweitern
4. Drag-and-drop-Formular-/Berichtdesigner mit Ereignisbindung
5. VBA-Laufzeit systematisch erweitern (Parameter, Prozeduraufrufe, weitere
   Schleifen/Fehlerbehandlung und vor allem DAO/Access-Objektmodell)
6. Systematische Kompatibilitätstests anhand realer `.accdb`-/`.mdb`-Projekte
7. Linux-Binaries und Distributionspakete (AppImage, `.deb`)

Die Windows-Export-Brücke wäre ein optionales **Importwerkzeug**, nicht die
Linux-Laufzeit. Vollständige VBA-/Access-Kompatibilität ist auch damit nicht
automatisch erreicht; besonders COM, ActiveX und Windows-API-Aufrufe bleiben
problematisch.

Ein komplexer originaler `Form_Load` läuft jetzt mit echten eingebetteten
Unterformularen; 15 dynamische Tags sind gegen die tatsächlichen Datensätze
geprüft. Berechnete Grundausdrücke, Error-Variants und ComboBox-Spalten sind
teilweise unterstützt. Ein anfänglicher Null-Konvertierungsfehler und vollständige
Kassenabläufe bleiben offen: [Details und Regressionen](docs/NATIVE_FORM_RUNTIME.md).


[OpenForm mit WhereCondition](docs/OPEN_FORM_RUNTIME.md) lädt im begrenzten
nativen Laufzeitpfad echte gefilterte Datensätze. Ein unveränderter Kassen-Handler
öffnet sein originales Zielformular. Dessen zuvor roter OptionGroup-Test wird
mit nativen Auswahlknöpfen und numerischem Gruppenwert erfüllt. Weitere
Access-Fenstermodi und vollständige Ereignissemantik bleiben offen.


[Unabhängige Dokumente und Quit](docs/DOCUMENT_LIFETIME_RUNTIME.md) erhalten
OpenForm-Ziele nach dem Schließen und Zerstören des Aufrufers. Der unveränderte
originale Kassenöffner und seine Zielereignisse werden ausgeführt; Projektwechsel
und Quit prüfen native Unload-Abbrüche. [Dynamische ComboBox-Eigenschaften](docs/DYNAMIC_COMBO_RUNTIME.md)
verwenden echte mehrspaltige Qt-Modelle mit getrennten Anzeige-/Bindewerten und
Spaltenbreiten. Das ist keine vollständig geprüfte ursprüngliche Verkaufskette.

[Native Tastaturbefehle und Tastaturereignisse](docs/KEYBOARD_RUNTIME.md) umfassen
einen begrenzten, tatsächlich ausgeführten Pfad für Escape, Umschalt+Enter,
F9/Umschalt+F9, F2, Enter sowie Strg+W/Strg+F4. KeyPreview und gebundene VBA-
KeyDown/KeyPress/KeyUp-Ereignisse können Eingaben abbrechen oder ASCII-Zeichen
ersetzen. Vollständige Access-2003-Oberflächen- und Tastaturparität ist weiterhin offen.

[Currency in einfachen UPDATE-Anweisungen](docs/CURRENCY_UPDATE_RUNTIME.md)
prüft Zielspalten vor dem Schreiben und erhält vier Dezimalstellen. Native
DAO-/VBA-/Qt-Tests prüfen auch den vollständigen Rollback bei Konvertierungsfehlern;
komplexe Aktionsabfragen und vollständige Jet-Semantik bleiben offen.

[Currency in einfachen INSERT-VALUES-Anweisungen](docs/CURRENCY_INSERT_RUNTIME.md)
konvertiert Geldbeträge vor dem Einfügen. DAO-/VBA-/Qt-Regressionen prüfen
Spaltenreihenfolge, Parameter, Rundung und Fehler ohne teilweise eingefügte Zeile.
INSERT-SELECT und vollständige Jet-Semantik bleiben offen.

[Form.CurrentRecord](docs/CURRENT_RECORD_RUNTIME.md) liefert für gebundene native
Formulare die aktuelle Position als schreibgeschützten VBA-Long, auch nach
Navigation und Filterung. Entwurfsansicht und vollständige Windows-Semantik
bleiben offen.

[Native Datumsfunktionen](docs/CALENDAR_FUNCTIONS_RUNTIME.md) umfassen DateDiff,
Year/Month/Day, Hour/Minute/Second und Weekday für eindeutige ISO-Werte in VBA
und SQL. Date-Variants, regionale Datumskonvertierung und vollständige
Kalendersemantik bleiben offen.

[Native Formularsortierung](docs/FORM_ORDER_RUNTIME.md) setzt OrderBy/OrderByOn
gegen echte Tabellen- und Abfragequellen um. Tabellenzeilen behalten beim
Umsortieren ihre Identität; vollständige Jet-Sortier- und Kollationssemantik
bleibt offen.

[Native Tabellen- und SQL-Editoren](docs/APP_EDITORS_RUNTIME.md) verwenden jetzt
geprüfte Access-Feldtypen, vierstellige Currency-Konvertierung und vollständige
lange Memo-Texte. Der SQL-Editor führt Access-Abfragen mit Parametern und
DAO-Aktionsabfragen aus. Vollständige Datenblatt-, Designer- und Jet-Parität
bleibt offen.


## Weitere native Laufzeit- und Datenblattfunktionen (2026-11-04)

- [Native Dictionary-Objekte und typisierte Bindungen](docs/SCRIPTING_DICTIONARY_RUNTIME.md),
  [qualifizierte DAO-Bindungen](docs/DAO_OBJECT_BINDINGS.md), explizite
  [Static-Variablen](docs/STATIC_LOCAL_RUNTIME.md) und
  [Standardwert-Zuweisungen mit Let](docs/OBJECT_DEFAULT_ASSIGNMENT_RUNTIME.md)
  nutzen echte native Werte und Referenzen.
- [Strg+H: ganze Textfeldwerte ersetzen](docs/TABLE_REPLACE_RUNTIME.md) nutzt
  den vorhandenen Entwurf-/Save-/SQL-Pfad.
- [Esc: aktuelle Datensatzänderungen verwerfen](docs/TABLE_RECORD_UNDO_RUNTIME.md)
  erhält andere Entwürfe und macht gespeicherte SQL-Daten nicht rückgängig.
- [For Each über Byte-Arrays](docs/VARIANT_ARRAY_RUNTIME.md) liefert echte
  Byte-Werte, auch bei mehrdimensionalen Arrays.

Die verlinkten Dokumente nennen die jeweiligen Grenzen. Diese Ergänzungen
belegen weiterhin keine vollständige Access-2003-Kompatibilität.

[Geprüfte Datenblatt-Navigation](docs/TABLE_KEYBOARD_RUNTIME.md) umfasst außerdem
begrenzte tatsächliche Speicher-/Navigationspfade für Pfeil hoch/runter,
Tab/Umschalt+Tab zwischen Nachbarzeilen und Strg+Pos1/Strg+Ende. Die jeweiligen
Kontext-, Zeilen-, Editor- und Tastaturgrenzen bleiben ausdrücklich dokumentiert.

[Native Finanzberechnungen](docs/NATIVE_FINANCIAL_FUNCTIONS.md) umfassen begrenztes
NPer und DDB in VBA/SQL sowie NPV/MIRR mit tatsächlichen eindimensionalen
Double-Arrays in VBA. Typ-, Perioden- und Fehlergrenzen bleiben ausdrücklich
dokumentiert; ein Access-Referenzlauf steht weiterhin aus.

[Berechnete Abfragespalten](docs/QUERY_COLUMN_LABELS.md) zeigen für unterstützte
Ausdrücke lesbare Quellbezeichnungen statt interner SQL-Hilfsnamen. Eigene
Spaltenaliase bleiben erhalten; Access-spezifische Expr1000-Regeln sind weiterhin
nicht durch einen Referenzlauf bestätigt.

[Native FileSystemObject-Adapter](docs/NATIVE_FILE_SYSTEM_OBJECT.md) arbeiten mit
tatsächlichen Dateien und Ordnern: Lesen von Metadaten, Auflisten, Anlegen,
Kopieren, Umbenennen, Verschieben und Löschen innerhalb dokumentierter Grenzen.
[Native TextStreams](docs/NATIVE_TEXT_STREAM.md) lesen und schreiben ASCII oder
ausdrücklich gewähltes UTF-16LE mit BOM; Anhängen und Surrogatgrenzen sind
abgegrenzt. Vollständige COM-, Windows-Pfad-, Kodierungs- und Freigabeparität
bleibt offen.

[Strg+P für native Dokumente](docs/FORM_PRINT_SHORTCUT_RUNTIME.md) nutzt den
echten Druckdialog: Formulare geben das aktuelle Layout aus, Berichte ihren
unterstützten Seitenumfang. Formular-KeyDown kann den Aufruf abbrechen;
vollständige Access-Druck- und Tastaturparität bleibt offen.

[Tabellen-/Abfragedatenblatt drucken und als PDF ausgeben](docs/DATASHEET_PRINT_RUNTIME.md)
verwendet echte sichtbare, gefilterte/sortierte Daten und atomare PDF-Speicherung.
Ungespeicherte Entwürfe und nicht unterstützte Inhalte werden ausdrücklich gemeldet;
vollständige Access-Druck-/Formatparität bleibt offen.

Die Datenblatt-Seiteneinrichtung verwendet echte Papier-/Randgeometrie für Vorschau, Druck und PDF. Einstellungen gelten je geöffnetem Dokument und lassen sich ausdrücklich im nativen Projekt speichern; Details und Grenzen stehen in der verlinkten Druckdokumentation.

[Begrenzter Jet-Rohbinärimport](docs/JET_BINARY_IMPORT.md) kopiert ausdrücklich hexexportierte Binärwerte als echte SQLite-BLOBs. OLE-Anzeige, ACE-Anhänge und Originalformat-Roundtrip bleiben offen; Java/Jackcess dienen ausschließlich der optionalen technischen Referenzerzeugung.

Originale Indexnamen und Feldrichtungen werden bei neuen MDB-Importen über einen
lesenden nativen Helfer geprüft; Umfang und Grenzen: [Indexmetadaten](docs/SOURCE_INDEX_METADATA.md).

Der lesende [DAO-Indexkatalog](docs/DAO_INDEXES_RUNTIME.md) verwendet diese Originalnamen
und prüft Felder, Richtungen und Schlüssel gegen den vollständigen nativen Indexbestand.

Bei tatsächlichen MDB-Importen werden bestätigte endliche Single-Werte direkt aus
den ursprünglichen Bits übernommen: [Präzisionsumfang und Grenzen](docs/SOURCE_SINGLE_PRECISION.md).

Auch ursprüngliche Double-Bitmuster werden bei tatsächlichen MDB-Kopien erhalten;
Umfang, unabhängiger Originaldatenvergleich und Grenzen: [Double-Präzision](docs/SOURCE_DOUBLE_PRECISION.md).

Der native Tabellenfeld-Editor kann bestehende Felder anlegen/löschen, Textgröße,
Pflichtfeld und Literalstandard gemeinsam ändern sowie normale Felder umbenennen.
Datenwerte bleiben bei Eigenschaftsänderungen erhalten; unzulässige Änderungen
werden zurückgerollt. Umbenennungen erfordern das Anpassen gespeicherter
Access-Abfragen und Formularbindungen. [Umfang und Grenzen](docs/DAO_TABLEDEF_FIELDS.md).

Eigene native Tabellen lassen sich unter Ansicht → Tabelle umbenennen auch mit
AutoNumber, Indizes und Beziehungen tatsächlich umbenennen; Counterstände und
gespeicherte Seiteneinstellungen bleiben erhalten. Gespeicherte Access-Abfragen
und Formularbindungen müssen anschließend auf den neuen Namen angepasst werden.
[Umfang und Grenzen](docs/DAO_TABLEDEF_FIELDS.md).

Neue native Tabellen und Felder unterstützen auch Single (32-Bit-Gleitkomma),
einschließlich quantisierter Datenblatt-/DAO-Werte und Literalstandardwerte.
[Unterstützte Schreibpfade und Grenzen](docs/DAO_TABLEDEF_FIELDS.md).

Gespeicherte native Makros lassen sich im Datenbankfenster auswählen und über
**Ansicht → Ausgewähltes Makro ausführen** starten; [Umfang](docs/NATIVE_MACROS_RUNTIME.md).

Native VBA-Debugger im Modul-Editor: F9-Haltepunkte, F5/F8 und echte lokale Werte/Aufrufrahmen sowie Fehlerfortsetzung; [Umfang und Grenzen](docs/NATIVE_VBA_DEBUGGER_RUNTIME.md).

Unter Extras ist der [Projektbericht zu Fähigkeiten und Ausführungsbeobachtungen](docs/PROJECT_CAPABILITY_REPORT.md) mit geschütztem JSON-Export verfügbar. Syntaxannahme, fehlender Kontext und tatsächliche Aufrufergebnisse bleiben getrennt.

Native [Boolean-Bedingungen und strukturierte If-Fortsetzung](docs/VBA_BOOLEAN_CONDITIONS.md) verwenden gemeinsame geprüfte Konvertierung; vollständige VBA-/Access-Parität bleibt offen.


Typisierte Function-/Property-Get-Arrayrückgaben sind implementiert: geschlossene
native Elementtypen, vorhandene Array-Typ-/Rang-/Grenz-/Wertkopiesemantik und echte
Leseindizierung mit einmaliger Erzeugerausführung. Auch Variant-Arrayergebnisse,
mehrdimensionale Getter und separate Indexqueue nach parametrisiertem Aufruf.
Bekannte typisierte Array-SQL-Funktionen vor Bodyeffekten3251; keine erfundenen
SQLite-Skalarwerte. Reale Formularfassade und gemeinsamer SQL/Modul-Zustandszähler
beweisen Lesezugriff bzw. fehlende SQL-Seiteneffekte. Details NATIVE_VBA_PROPERTIES.md.
Anwendung gebaut; erstes bestehendes Kern-/GUI-Bündel2/2 (16,91s) bestanden, keine
neuen CTests/Original-/Windows-/Gesamtsuitennachweise. Vorstufe1313196 privat
veröffentlicht und frischeDEB1313196 samt Build-ID/Payload/Permissions und gepinnten
SQLite/MDBTools geprüft. Aktuelle Array-Erweiterung liegt nach diesem Paket.
Katalog456/386/70 unverändert; Array-Ergebniszuweisungen/Klassen-/UDT-/COM-Typen
bleiben begrenzt. Direkt weiter: For Each über tatsächliche Array-Funktions-/Getter-
ergebnisse mit einmaliger Ausdrucksauswertung und erhaltenen Named-Root-Guards.


For Each akzeptiert echte Array-Ausdrücke einschließlich typisierter/Variant-
Funktions- und Getterergebnisse. Quelle nach MS-VBAL5.4.2.4 genau einmal auswerten,
Ergebniswert während Schleife halten; bisherige intrinsische Namensliste entfällt.
Benannte Wurzeln behalten vorhandene Live-Elementänderungen und Austausch-/Resize-
Guards. Erstes bestehendes Kern-/GUI-Bündel2/2 (17,83s) und Anwendung erfolgreich:
Erzeugerzähler, Matrix-Reihenfolge, Objektinhalte, ByRef-Input/Wertkopieunabhängigkeit,
verschachtelte Schleifen/Exit For. Details VARIANT_ARRAY_RUNTIME.md. Keine neuen
CTests/Original-/Windows-/Gesamtsuiten-/Paketnachweise; letzte geprüfteDEB1313196.
Arrayrückgabe-Vorstufe2ce6323 privat veröffentlicht/Remote-Baum verifiziert.
Katalog456/386/70 unverändert. Direkt weiter: native Def-Typdirektiven statt der
bisherigen pauschalen Verweigerung, mit konsistenter Typauflösung und Grenzen.


Native DefBool/Byte/Cur/Date/Dbl/Int/Lng/Obj/Sng/Str/Var-Typdirektiven sind integriert:
aktive Moduldeklarationen, ASCII-Einzelbuchstaben/auf- und absteigende Bereiche,
A-Z als universelle Vorgabe einschließlich Unicode-Identifier. Dieselbe Auflösung
für Modul-/Lokalskalare und Arrays ohne As, Parameter, Function/Get-Rückgaben,
Setterwerte und gewöhnliche/statische implizite Locals; explizites As gewinnt,
Const bleibt aus Ausdruck typisiert. Option Explicit bleibt wirksam. Fehlerhafte/
überlappende/64-Bit-/prozedurinterne Direktiven vor Bodyeffekten abweisen. Implizite
Currency-For-Zähler exakt und neue ReDim-Ziele bei Def-Vorgabe typisiert; keine
Behauptung vollständigen Deklarations-Hoistings oder Suffix-/Klassenparität.
Details VBA_DEF_TYPES.md. Erste GUI-Prüfung erfolgreich, erster Kernblock fand
leere DefInt-Spezifikation; genau diesen Parserfehler behoben und fehlende Schleifen-/
ReDim-Bindung ergänzt. Final bestehendes Kern-/GUI-Bündel2/2 (17,68s; Kern4,33s),
Anwendung gebaut; alle7 Upload-/Fixturehashes unverändert. Keine neuen CTests,
Original-/Windows-/Gesamtsuitennachweise. Vorstufe a6b2429 privat veröffentlicht und
Remote-Baum verifiziert. Letzte geprüfteDEB1313196; Paket jetzt aktualisieren.
Katalog456/386/70 unverändert; ohne Zwischenabschluss weitere offene Umfänge umsetzen.


Echtes Tabellen-Datenblatt: Dialogbereich Alle sichtbaren Textfelder und atomare
Mehrfeld-Alle-ersetzen-Aktion implementiert. Vorbereitete Zellen über mehrere
Spalten/einen SQL-Transaktionsblock; späterer Feld-/Datensatzfehler rollt frühere
Schreibzugriffe zurück und entfernt nur eigene Ersetzungsentwürfe. Primärschlüssel,
generierte/ausgeblendete/numerische/Binärfelder ausschließen, Nullwerte erhalten,
generierte Werte normal ableiten. Aktuell-Ersetzen bleibt Entwurf am aktuellen
Textfeld und behält Allfeld-Suchbereich. Validierungszeitliche Quell-/Feld-/Sicht-
Änderungen vor Schreiben2501; sortierten aktuellen Schlüssel/Spalte wiederherstellen.
Details LITERAL_REPLACE_RUNTIME.md. Anwendung gebaut, erstes bestehendes GUI-/Modell-
Bündel2/2 (16,60s): reale Buttons/SQL, vier Feldwerte, später CHECK-Rollback, fremder
Entwurf, Scopewechsel und doppelte Spalten geprüft. Keine neuen CTests/Original-/
Windows-/Gesamtsuitennachweise. Def-Typ-Vorstufe cd0cd59 privat veröffentlicht/Remote-
Baum verifiziert; frischeDEBcd0cd59 samt Payload/Rechten/Build-ID und gepinnten
SQLite/MDBTools erfolgreich geprüft. Dieses Paket liegt vor Mehrfeld-Ersetzen.
Katalog456/386/70 unverändert; ohne Zwischenabschluss weitere offene Umfänge umsetzen.


Bearbeitbare vollständige Einzeltabellen-Abfragen erweitert: SELECT */alias.*,
explizite/implizite Aliasnamen, qualifizierte WHERE-Felder und bis10 unterschiedliche
physische ORDER-BY-Felder mit ASC/DESC. Nur geprüfte Quelltabelle/-felder; Alias-
Filterqualifikation kanonisch umsetzen, Literale erhalten. Nativer Tabellenmodell-
Sortierpfad verwendet geprüfte Index-/Richtungsmetadaten, escaped SQL und behält
sekundäre Reihenfolge bei Select/Save/Requery. Kopf zeigt erstes Feld, andere
Benutzersortierung ersetzt Quellsortierung; vorhandene Draft-/Editor-Guards bleiben.
Echte gespeicherte Abfrage schreibt Basisdatensätze, erhält Schlüssel bei Sortier-
bewegung und entfernt nicht mehr passende Zeilen aus Filteransicht. Keine pauschale
Join-/Projektions-/Parameter-/Nullschlüssel-/Shadow-Updatebarkeit. Details
OPEN_QUERY_RUNTIME.md. Anfangs bestehendes GUI/Modell2/2 (16,82s); anschließend
Mehrfeldsortierung und echte neue GUI-/Modellfälle komplettiert, fehlendes Modell-
Test-Include korrigiert und nur dessen Ziel neu gebaut. FinalGUI/Modell2/2 (16,59s,
Modell0,09s), Anwendung gebaut. Keine neuen CTests/Original-/Windows-/Gesamtsuiten-/
Paketnachweise. Mehrfeld-Ersetzungs-Vorstufe1c66d81 privat veröffentlicht/Baum
verifiziert; letzte geprüfteDEBcd0cd59 liegt vor beiden Datenblatt-Erweiterungen.
Katalog456/386/70 unverändert; F079/F373-Beschreibungen bestehenden Umfängen
zugeordnet. Ohne Zwischenabschluss weiter, danach Paket aktualisieren.


Native eigene Klassenmodule und echte Instanzen implementiert: Klasseneditor/
Explorer/kind=class, gespeicherte CLASS/VB_Name-Quelle, gemeinsamer kollisionsgeprüfter
Modulkatalog/AllModules mit echter Editor-IsLoaded-Erkennung, keine Registrierung
von Klassenmethoden als freie SQL-Funktionen. New erzeugt getrennte Feld-/Array-/
Static-Zustände und führt privaten parameterlosen Class_Initialize einmal aus.
Öffentliche Felder/Konstanten/Sub/Function/Get/Let/Set, Me-/Objektidentität,
Arrayrückgaben, native Default-Weiterleitung und echte private Aufruferscopes.
Reentrant fremde Prozeduren/Ausdruckshosts erben keine privaten Klassenrechte.
Kontextdienste verwenden echte Projekt-/DAO-Hosts ohne erfundenes Formular;
Instanzen überleben aufrufende Editor-/Formfenster im lebenden Projekt. Beobachtete
Quellrevision-/Lösch-/Projektänderungen invalidieren dauerhaft. Grenzen ausdrücklich:
Object/Variant-Referenzen statt benannter Custom-As-Typen, externe Argumente ByVal,
kein importierter generischer Klassenbau/As New/Implements/WithEvents/Default-
Instanzen/COM; Class_Terminate vor Konstruktion verweigert. Details NATIVE_VBA_CLASSES.md.
Erster Kern/DAO bestanden; Original fand Def-Vorprüfung gewöhnlicher Kontrollnamen,
GUI erreichte20s-Watchdog im parallelen Block. Def-Bindung auf echte typisierte Ziele
und anwendbare Def-Namen begrenzt, Fehler kontrolliert transportieren; New-Prüfung
verwechselt rohe Kontrollnamen nicht mit Konstruktoren. Private Reentry-Scope-Lücke
vor Veröffentlichung geschlossen. Final Kern/GUI/Original3/3 (143,28s:4,08/17,58/
121,62s), DAO vorher3,49s. Anwendung gebaut, KernQt-frei, alle7 Original-/Uploadhashes
unverändert. Keine neuen CTests/Windows-/Gesamtsuitennachweise; Original bleibt am
bekannten fehlenden Makroquelltext statt positiver Verkaufsausführung begrenzt.
Vorstufe3fe7245 privat veröffentlicht/Remote-Baum verifiziert; frischeDEB3fe7245 mit
beiden Datenblatt-Erweiterungen vollständig geprüft, liegt vor Klassen-Erweiterung.
Katalog456/386/70 unverändert; ohne Zwischenabschluss weitere offene Umfänge umsetzen.


Eindeutig gewöhnliche importierte Klassen können jetzt mit New aus der neuesten
wirklichen VBA-Archivrevision konstruiert werden. CLASS/VB_Name und kanonischer
Archivname müssen passen; VB_Base und tatsächlich zugeordnete Form_/Report_-Module
bleiben Dokument-CodeBehind. Unbelegter Präfix allein wird nicht zum Dokumenttyp
geraten. AllModules enthält nachgewiesene gewöhnliche Importklassen. UTF8/BOM,
UTF16LE und vorhandener CP1252-Ausführungsview ohne Änderung der Rohbytes;
verlustbehaftete undefinierte Fallbackbytes3251. Herkunft, Archiv-ID und rohe
Revision dauerhaft gebunden, auch semantisch gleiche anders kodierte Neuversion
invalidiert alte Instanz. Namespacekollisionen, TEMP-/Lösch-/Kontextguards bleiben.
Details NATIVE_VBA_CLASSES.md. Erstes bestehendes GUI/DAO-Bündel2/2 (20,44s:
17,74/2,70s), App gebaut: tatsächliche Konstruktion/Methoden/SQL, Kodierung/
Versionen, Metadaten, Dokumentausschlüsse und Originalarchivhash auf Testkopie.
Keine neuen CTests/Original-/Windows-/Gesamtsuitennachweise. Original-Bridge nur
aggregiert geprüft:28 Klassendateien/28 deklarierte Dokumentmodulnamen/0 gewöhnliche
Kandidaten; technische Quellen sind kein Windows-Exportoracle. Klassenkern bleibt
auf voriger geprüfter Umsetzung. Vorstufe7f40893 privat veröffentlicht/Baum geprüft,
frischeDEB7f40893 samt Payload/Rechten/Build-ID/gepinnten SQLite/MDBTools bestanden.
Katalog456/386/70 unverändert. Ohne Zwischenabschluss mit benannten Klassen-
Typbindungen und weiteren offenen Anforderungen fortfahren.


Benannte Projektklassen-Typbindungen: eigene/gewöhnliche archivierte echte Klassen
in skalaren Dim/Feldern/Parametern/Rückgaben/GetSet/TypeOf; optionalNothing und
owning-ByRef, Typfehler13, unbekannte Bindung3251 vor Body. Selbsttypen ohne
rekursive Instanziierung; direkte Formularfelder und SQL-Klassenresultatgrenze
geprüft. Details NATIVE_VBA_CLASSES.md. Klassenarrays/AsNew/Interfaces/externes
ByRef bleiben offen. Katalog456/386/70 unverändert; keine Paritätsbehauptung.

Nachweise dieses Blocks: native Kernprüfung nach If-Typbindungsfix1/1 (4,15s),
mit OptionExplicit-Fixture erneut1/1 (4,04s); Original-Ereignispfad1/1 (123,33s)
für die native VM, anschließend nur noch Qt-Formularfeld-Set ergänzt. Finales
vorhandenes GUI-Ziel1/1 (17,80s), App gebaut. Erster GUI-Basisblock17,88s bestand;
Erweiterungen korrigierten technische SQL-Registrierung/Deklarationsreihenfolge
und fanden den fehlenden echten Formularfeld-Set-Pfad. Betroffene Ziele gezielt
wiederholt; keine neue CTest-ID oder Vollsuite. Sieben Upload-/Fixturehashes
unverändert. Kein neuer Windows-/Distributions-/DEB-Nachweis; letzter geprüfter
DEB-Stand7f40893 liegt vor archivierten und typisierten Klassenerweiterungen.


## Benannte Projektklassen-Arrays (2026-11-09)

Feste/dynamische lokale und Modul-/Klassenfelder, ReDim/Preserve, geprüfte Set-
Elementzuweisungen, gleiche ByRef-Arrayparameter und Function-/Get-Rückgaben
verwenden jetzt die reale gebundene Projektklasse als Elementtyp. Initialisierte
und durch Erase zurückgesetzte Plätze enthalten Nothing; falsche Objekt- oder
Arraytypen scheitern13. Kopien behalten getrennte Arraywerte und gemeinsame reale
Objektreferenzen. Klassenname/Enum-Grenzen werden einschließlich expliziter ReDim-
Typangaben vor Effekten gebunden. Ein Array wird nicht als skalares Klassenobjekt
behandelt. VarType ist8201; VBA-TypeName löst den kanonischen tatsächlichen Namen
im Projekt auf, auch für undimensionierte Rückgaben. Debugger-/C++-Typanzeigen
behalten die normalisierte Deklarationsschreibweise, ohne interne Typpräfixe.

For Each behält die normativ erforderliche Variant-Schleifenvariable für Arrays;
die Klassentypisierung der Elemente hebt diese Regel nicht auf (MS-VBAL5.4.2.4).
Reale Rückgabearrays werden einmal enumeriert. Bestehende Rang-/Bounds-/Preserve-/
Speicher-/ByRef-Element- und Mutationsgrenzen bleiben erhalten. Keine allgemeinen
Collection-/DAO-Typarrays, AsNew, Interfaces oder vollständige Referenzparität.
Dies ersetzt die vorherige Klassenarray-Grenze für den beschriebenen Umfang.

App gebaut; vorhandenes Kern-/GUI-Bündel nach Fixture-/Binderkorrektur2/2 bestanden
(22,53s:4,01/18,52s). Erste Prüfung fand die falsche ForEach-Fixture-Deklaration;
danach war der skalare Objektbindungszweig für ganze Klassenarrays zu korrigieren.
Nur betroffene bestehende Ziele wiederholt, keine neue CTest-ID/Original-/Windows-
oder Vollsuite. Der GUI-Archivtest umfasst gewöhnliche importierte Klassen mit
solchem Arrayfeld und erhält den ursprünglichen Archivhash. Kein neuer DEB-Nachweis.
F042/F043 bleiben offen; Katalog456/386/70 unverändert. Ohne Zwischenabschluss an
nachgewiesenen benutzerdefinierten Klassen-Standardmitgliedern und weiteren offenen
Anforderungen weiterarbeiten.


## Deklarierte Klassen-Standardmitglieder (2026-11-09)

Ein tatsächlich vorhandenes Memberattribut VB_UserMemId=0 bindet jetzt einen
öffentlichen Property Get oder eine öffentliche Function als Klassenstandard.
Die ursprünglichen Attributzeilen/Zeilennummern bleiben erhalten; der Parser
überspringt nur den passenden geschlossenen0-Attributsatz der gewählten Prozedur.
Unbekannte/private/nicht lesbare Standardmitglieder, widersprüchliche Namen und
nicht implementierte andere Member-IDs/Enumeratoren werden vor Konstruktion
abgewiesen. Ein unannotiertes Item wird nicht zum Klassenstandard erfunden.
Ohne deklarierten Standard schlägt ein direkter Standardzugriff438 fehl.

Implizite skalare Auswertung verwendet nur einen Standardleser, der ohne
Pflichtargument aufrufbar ist. Getterfehler und die vorhandene16-stufige Grenze
rekursiver Standardwerte bleiben erhalten. Explizite Positions-/Namensargumente,
Missing/optionale Indizes und vorhandene Property-Schreibbinder werden verwendet;
Standardargumente bekommen die echte Signatur, unabhängig von einem anderen
öffentlichen Item-Member. Namensfehler448 werden vor Getteraufruf erkannt.
Standard-Schreiben verwendet tatsächliche Let/Set-Accessoren beziehungsweise
vorhandene geprüfte Rückgabeweiterleitung. Benannte Setterindizes, Klassen-Bang-
Syntax, vollständiges externes ByRef, allgemeine COM-Attribute/-IDs und
Enumeratoren bleiben offen; objektwertige Standard-Set-Kombinationen sind kein
separater Windows-Nachweis. Diese Umsetzung ersetzt die frühere pauschale
Standardmitglied-Attributgrenze nur für den beschriebenen0-Pfad.

App gebaut, erstes Laufzeitbündel der vorhandenen Kern-/GUI-Ziele2/2 bestanden
(22,36s:4,07/18,29s). Gemeinsame technische Quellen prüfen Default-Get/Let,
impliziten Skalarwert, optionale/namentliche Indizes, unverwechselbares Item,
private Zustände und widersprüchliche/andereIDs. Der echte Projektpfad sowie eine
gewöhnliche archivierte Defaultklasse und die unveränderte ursprüngliche
Archivsignatur sind geprüft. Keine neue CTest-ID/Original-/Windows-/Vollsuite.
Katalog456/386/70 unverändert, F042/F043 bleiben offen. Nach privater Veröffentlichung
aktuelles Paket prüfen und ohne Zwischenabschluss weitere Anforderungen bearbeiten.


## Skalare automatische Klassenvariablen As New (2026-11-09)

AsNew ist nun für skalare lokale/statische Variablen, Modul-/Klassenfelder und
öffentliche Formularfelder gebunden: gewöhnliche tatsächliche Projektklassen
sowie die schon vorhandenen nativen Collection/Dictionary/FileSystemObject-
Konstruktoren. Prüfung bindet die reale konstruierbare Klasse vor Effekten,
führt aber keine Initialisierung aus. Erst tatsächliches Lesen erzeugt eine
Instanz; Set auf Nothing erzeugt keine Zwischeninstanz, späteres Lesen eine neue.
Normbasis MS-VBAL5.2.3.1.4/5.3.1.6. Eigene Parameter bleiben normale ByRef-Parameter;
eine Rücksetzung durch sie erhält die automatische Eigenschaft des Aufrufers.

Statische/Modulzustände und gewöhnliche Felder behalten tatsächliche Referenzen.
Direkter Me-/öffentlicher Feldzugriff und lokale Aliasansichten werden bei AsNew
synchronisiert, ohne ausstehenden lokalen Set-Wert zu überschreiben. Metadaten-
und Debuggeranzeigen lesen den Zustand ohne Erzeugung. Skalare Standardzuweisung
verwendet den realen Default-Setter. Direkte Formularzugriffe halten den Modulframe
bei Initialisierungs-Reentry fest und prüfen Schließen; Zielobjekte werden während
Default-Aufrufen gehalten. Arrays mit AsNew/automatischen Elementen, WithEvents,
Defaultinstanzen und komplette Terminierung/GC bleiben offen, keine allgemeine
AsNew- oder Vollklassen-Parität behauptet. Unbekannte/nicht konstruierbare Klassen
werden nicht als leere Scheinobjekte angelegt.

App gebaut; erstes bestehendes Kern-/GUI-Bündel2/2 (22,90s:4,40/18,49s). Nach
abschließendem Aliasabgleich ergänzt und geprüft:2/2 (22,46s:4,25/18,20s).
Gemeinsame technische Quellen zählen tatsächliche Initialisierungen, prüfen
verzögerten ersten Zugriff/SetNothing/Identität, ByRef-Reset, Static-/Modul-Erhalt,
Native-Collection/Dictionary-Neuanlage, echte Default-Zuweisung, Me-/unqualifizierte
Feldsicht und echte öffentliche Formularfelder. Kein neues CTest/Original-/Windows-
oder Gesamtsuite-Orakel. Katalog456/386/70 unverändert, vollständige F042/F043 offen.

Vorstufe dced5e6 privat remote/Baum geprüft; aktuelles DEB dieses Stands unter
/workspace/work/class-default-members/package/linaccess-0.7.0-Linux.deb besteht
Payload/Build-ID/Rechte/keineFixtures, MDBTools1.0.1 und SQLite3.54.1 samt
NestedJOIN/NULL-/Counter-Prüfung; bestehendes DAO-Ziel1/1 (2,65s). Dieses Paket
enthält die zuvor geprüften Klassen-/Array-/Default-Stufen, noch nicht AsNew.
Ohne Zwischenabschluss mit belegten weiteren Deklarations-/Laufzeitbindungen
fortfahren; keine pauschale Referenzanforderung oder Etappen-Abschlussanruf.


Enum-Typbindungen (2026-11-09): tatsächliche quelllokale Enum-Namen werden gemäß
MS-VBAL5.2.3.4 in As-Deklarationen als Long gebunden, einschließlich Parametern/
Rückgaben, Feldern/Static, Arrays, GetLet und typisierten Konstanten. Einzeilige
If-Pläne erben den echten Deklarations-/Options-/Konstantenkontext; Cache vermischt
keine fremden Typbindungen. Details VBA_ENUM_TYPE_BINDINGS.md. Bestehendes Kern-/
GUI-Bündel nach Fixturekorrektur2/2 (23,08s:4,60/18,48), App; Original-Ereignispfad
1/1 (121,37s), bekannte Makrogrenze beibehalten. Sieben Hashes unverändert. Kein
neues CTest/Windows-/Vollsuite-/DEB-Orakel. Crossmodule-/qualifizierte Typreferenzen,
UDTs und vollständige Unicode-/Compilersemantik offen;456/386/70 unverändert.
Vorstufe455abfa privat remote/Baum geprüft. Ohne Zwischenabschluss mit echten
editierbaren einzelnen Tabellenfeldprojektionen in Abfragedatenblättern fortfahren.


Editierbare einzelne Abfragefelder: EDITABLE_QUERY_PROJECTIONS.md beschreibt die
geprüfte physische Feldzuordnung mit Alias/Subset/Reihenfolge, verborgenem echtem
Schlüssel, SQL-Speichern unveränderter ausgelassener Felder, Sortierung nach
Ausgabealias sowie Layout-/Header-Erhalt nach Requery. Nur angeforderte Projektion
wird erweitert; andere Stern-Caller bleiben unverändert. App/GUI1/1 (18,42s),
nach Aliasnormalisierung/Unicode-Namensschutz nur betroffenes Modellziel1/1 (0,11s).
Keine neuen CTests/Original-/Windows-/Vollsuite-/Paketbehauptungen. Mehrspaltige
umgeordnete Zwischenablage zunächst geschützt3251; als nächste zusammenhängende
Etappe echte sichtbare Spaltenabbildung für Kopieren/Ausschneiden/Einfügen/Undo
implementieren. F079/F340/F373/456/386/70 bleiben offen/unverändert. Vorstufe03b3de2
privat veröffentlicht, Remote/Baum geprüft; ohne Zwischenabschluss weiterarbeiten.


Sichtbare Zwischenablage-Spaltenabbildung: PROJECTED_GRID_CLIPBOARD.md ersetzt die
vorherige mehrspaltige Projektionsverweigerung. Kopieren/Ausschneiden/Einfügen und
Undo/Redo verwenden dieselben geprüften realen Spalten, verborgene Schlüssel/
ausgelassene Werte bleiben geschützt; mapped Append bewahrt tatsächliche SQL-
Defaults. Vorhandenes GUI/Currency-Feld/Modell-Bündel im ersten Lauf3/3 (18,69s:
18,11/0,48/0,11), App gebaut. Reale SQL-/Undo-/Cut-/MIME-/Negativfälle, keine neuen
CTest-/Original-/Windows-/Vollsuiten-/Paketbehauptungen.456/386/70 unverändert;
vollständige F079/F340 bleiben offen. Vorstufe2d95062 privat remote/Baum geprüft.
Ohne Zwischenabschluss den tatsächlichen Makroreferenz-Blocker über die bestehende
Codex-Call-Schnittstelle prüfen und unabhängig weitere Anforderungen implementieren.


Native Objektarrays (2026-11-09): NATIVE_OBJECT_ARRAYS.md beschreibt die geschlossene
DAO-/Access-/Scripting-/VBA-Typbindung für Deklarationen, ByRef, Rückgaben, Preserve
und Set-Elemente mit echter Schnittstellenprüfung statt Klassenname. Reale lokale
Forms-Arraybindung hat Vorrang vor globaler Sammlung. Nach gezielter Korrektur
bestehendes Kern-/GUI-Bündel2/2 (24,46s:4,85/19,61), DAO zuvor1/1 (2,83s), App.
Keine neuen CTests/Original-/Windows-/Vollsuiten-/Paketbehauptungen.456/386/70
unverändert; vollständige F042/F043 offen. Vorstufe9bc07b2 privat remote/Baum geprüft.
Gespeicherten Makro-Codex-Call einmal ohne neuen Anruf fortgesetzt: failed, keine
Antwort/Entscheidung; Ende vor Agent-Abschlussverarbeitung. Makroreferenz bleibt
offen; unabhängig ohne Zwischenabschluss weiterprogrammieren.


ReDim-Deklarationswirkung: REDIM_DECLARATIONS.md beschreibt echte prozedurweite
Arraydeklaration bei ungebundenem Namen (auch OptionExplicit/übersprungene Zweige),
Def-/Elementtyp, ByRef/Rückgaben/Static und Schutz bestehender Modulbindungen.
App; bestehendes Kern-/GUI-Bündel2/2 (22,96s:4,74/18,22). Gemeinsame Integration
mit nativen Objektarrays: DAO2,71s + Original-Ereignispfad119,91s,2/2 in122,62s.
Bekannte Makrogrenze beibehalten; sieben Hashes unverändert. Keine neuen CTests/
Windows-/Vollsuiten-/Paketbehauptungen;456/386/70 unverändert. Vorstufe58b1723
privat remote/Baum geprüft. Ohne Zwischenabschluss mit belegten Err-Reset-
Grenzen nach MS-VBAL6.1.3.2.1.1 weiterprogrammieren.


Automatisches Err.Clear: VBA_ERROR_CLEAR_BOUNDARIES.md dokumentiert echte aktive
OnError-/ExitSub-/ExitFunction-/ExitProperty-Grenzen nach MS-VBAL6.1.3.2.1.1,
alle fünf Eigenschaften, übersprungene Anweisungen und zurückbehaltene ErrObject-
Referenzen. App; bestehendes Kern-/GUI-Bündel im ersten Lauf2/2 (23,07s:4,76/18,30).
Keine neue CTest-ID/Windows-/Vollsuitenbehauptung. Vollständige umgebungsweite
Err-Identität und Fehlerhistorie bleiben offen;456/386/70 unverändert. Vorstufe
113b829 privat remote/Baum geprüft; Original zuletzt119,91s und sieben Hashes
unverändert vor dieser begrenzten Reset-Korrektur. Ohne Zwischenabschluss ein
aktuelles Debian-Paket erstellen und weitere echte Laufzeitlücken bearbeiten.


Projektweite native Err-Instanz: VBA_ERROR_ENVIRONMENT.md beschreibt echte
Host-/Projektbindung statt pro-Prozedur-Neuanlage, gemeinsame Referenzen über
Modul/Formular/Klasse, lokale Handler, tatsächliche Fehlerweitergabe und getrennte
Datenbanken. Reset invalidiert alte Referenzen; geschlossene Verbindung verweigert
Eigenschaftszugriff3420. App; initial GUI18,42s/DAO2,75s/Original118,10s bestanden.
Eine alte Kernfixture benötigt für ihren Null-Start ausdrücklich Err.Clear; nur
Kern wiederholt, bestanden5,03s. Sieben Hashes unverändert; bekannte Makrogrenze.
Keine neue CTest-ID/Windows-/Vollsuitenbehauptung;456/386/70 unverändert. Vorstufe
55096a7 privat remote/Baum geprüft. Dessen aktuelles DEB unter
/workspace/work/error-clear-boundaries/package/linaccess-0.7.0-Linux.deb geprüft
(Build-ID/Payload/Rechte/keineFixtures, MDBTools1.0.1, SQLite3.54.1 JOIN/NULL/Counter),
noch ohne diese Projektbindung. Ohne Zwischenabschluss mit echter CVErr-
Fehlerwertübernahme/Let-Konvertierung nach MS-VBAL6.1.2.3.1.14 weiterprogrammieren.


CVErr-Fehlerwertübernahme: CVERR_CONVERSION.md beschreibt unveränderte echte
Error-Argumente und sonstige Long-Let-Konvertierung, typisierte Rundung und
Grenzfehler. App; bestehendes Kern-/GUI-Bündel im ersten Lauf2/2 (22,83s:4,65/18,17).
Echte gespeicherte skalare SQL-VBA-Funktionen lesen denselben Projekt-Err.Number907
und liefern CVErr(Error2015) als Text, ohne einen neuen Fehler auszulösen. SQL-
Objekt-/Array-Schutz bleibt. Keine neue CTest-ID/Original-/Windows-/Vollsuiten-/
Paketbehauptung;456/386/70 unverändert. Vorstufe725b4bd privat remote/Baum geprüft.
Aktuell geprüftes DEB55096a7 liegt vor Projekt-Err/CVErr. Ohne Zwischenabschluss
mit nativen Error/Error$-Funktionen und getrennter zuletzt-ausgelöster Fehlernummer
nach MS-VBAL6.1.2.3.1.15 weiterprogrammieren.


Native Error/Error$: VBA_ERROR_TEXT.md beschreibt optionale/benannte/qualifizierte
und nackte Aufrufe, Long-Konvertierung, begrenzte invariante englische Meldungen
und getrennte zuletzt-ausgelöste Fehlernummer. Err.Number-Zuweisung und Clear/
OnError/Exit ersetzen diese Historie nicht. Echte SQL-VBA-Funktionen unterscheiden
Err.Number907 von zuvor ausgelöstem91. Projektfunktion/lokales Array Error haben
unqualifiziert Vorrang; VBA.Error bleibt Intrinsik, Access-Feld Error bleibt Feld.
App; initial bestehendes Kern-/GUI-Bündel2/2 (23,15s:4,81/18,33). Nach Feldnamens-
Schutz nur betroffenes Kernziel wiederholt1/1 (4,87s). Keine neue CTest-ID/Windows-/
Vollsuitenbehauptung;456/386/70 unverändert. Vorstufe2d3e8db privat remote/Baum
geprüft. Letztes Original118,10s/Hashes vor CVErr/Errortext; DEB55096a7 vor Projekt-
Err/CVErr/Errortext. Ohne Zwischenabschluss aktuelles Paket prüfen, danach echte
ByRef-Arraysperren nach MS-VBAL5.4.3.3 weiterbearbeiten; Erase-/ForEach-Grenzen
nicht ungeprüft als vollständige native Semantik deklarieren.


Echte ParamArray-Aliase/Arraysperren: PARAMARRAY_ALIASES.md dokumentiert skalare/
Objektvariablen und unterstützte Arrayzellen, eigene Literal-/Klammerwert-Slots,
doppelte Aliase, echte ByRef-Weitergabe, typisierte Rückschreibfehler und Schutz
unaufgelöster/Fassaden-/Arraywertfälle. Aktive ByRef-Arraywurzel liefert10 statt
3251 und wird nach Aufrufende freigegeben. App; initial GUI18,94s/DAO2,78s/
Original118,62s bestanden. Alte Literalpack-Erwartung angepasst und gewöhnliche
Aliaswerte geliehen statt Byte/Memo-Kopie; nur betroffenes Kern-/DAO-Bündel
wiederholt2/2 (7,97s:5,06/2,90), GUI/Original nicht erneut. Sieben Hashes unverändert;
bekannte Makrogrenze. Keine neuen CTests/Windows-/Vollsuitenbehauptungen;456/386/70
unverändert. Vorstufe9affc5a privat remote/Baum geprüft, dessen frisches DEB unter
/workspace/work/error-text-functions/package/linaccess-0.7.0-Linux.deb besteht
Build-ID/Payload/Rechte/keineFixtures, MDBTools1.0.1 und SQLite3.54.1 JOIN/NULL/Counter;
Paketintegration DAO2,76s/Original120,25s,2/2 in123,02s. Noch ohne diesen Aliasumfang.
Ohne Zwischenabschluss mit echten benannten Property-Setter-Indexargumenten
weiterprogrammieren; keine Getter zur Metadatenentdeckung ausführen.


Benannte Property-Setter-Indizes: NAMED_PROPERTY_SETTERS.md beschreibt echte
Let-/Set-Metadaten (auch ohne Get), optionale/Objektindizes und gemeinsame
Namens-/ByRef-Adresszuordnung einschließlich ParamArrayzellen. Projektklasse,
Default-Property und echte Formularfassade geprüft; externe ByRef-Grenze bleibt.
Getter werden nicht zur Entdeckung ausgeführt. App/Kern5,02s; GUI-Watchdog zeigte
fehlende Bereinigung der eingeführten NamedWriter-Testklasse vor späterer TEMP-
Katalogprüfung. Klasse scoped bereinigt, Katalogschutz unverändert; nur GUI
wiederholt, zuletzt18,54s bestanden. Sprach-Doppelmatrizen bleiben im Kern; GUI
behält echte Qt-/SQL-/Klassen-/Formularprüfungen und präzise20s-Schranke. Keine
Nachrichteninhalte in dauerhaftem Watchdoglog, keine neuen CTests/Windows-/
Vollsuitenbehauptungen;456/386/70 unverändert. Vorstufe859d2ef privat remote/Baum
geprüft. Letztes Original118,62s/DAO2,90s/Hashes liegen vor diesem Umfang; geprüftes
DEB9affc5a unter /workspace/work/error-text-functions/package/linaccess-0.7.0-Linux.deb
liegt vor ParamArray/benannten Settern. Ohne Zwischenabschluss Set-RHS-Auswertung
nach MS-VBAL5.4.3.9 vor dynamischer Zielauflösung weiterimplementieren.


Set-RHS-Reihenfolge: SET_EVALUATION_ORDER.md beschreibt einmalige Objektauswertung
vor dynamischem Empfänger/Index und Alias-Aktualisierung nach MS-VBAL5.4.3.9.
Echter Empfängerwechsel, Default, ReDim durch RHS, eigener/echter Formularsetter,
RHS-Fehler ohne Zielaufruf und danach Nothing→91 geprüft. Fixtureobjekte/Klassen
scoped bereinigt. App; erstes bestehendes Kern-/GUI-/DAO-/Original-Bündel4/4 in
145,89s (5,53/19,19/2,75/118,41), sieben Hashes unverändert. Bekannte Makrogrenze
bleibt; keine neuen CTests/Windows-/Vollsuiten-/Paketbehauptungen;456/386/70
unverändert. Vorstufe d618eaf privat remote/Baum geprüft. Letztes geprüftes
DEB9affc5a unter /workspace/work/error-text-functions/package/linaccess-0.7.0-Linux.deb
liegt vor ParamArray/benannten Settern/Set-Reihenfolge. Ohne Zwischenabschluss
mit echtem Undo/Redo vorgemerkter nativer Mehrfachlöschungen weiterprogrammieren.


Undo/Redo vorgemerkter Mehrfachlöschungen: TABLE_DELETE_HISTORY.md beschreibt die
bestehende Einzelaktionshistorie für saubere gespeicherte Schlüsselzeilen.
Strg+Z/Strg+Y ändern nur den Cache; genaue nicht zusammenhängende Löschmarkierungen
und Rücknahme/Wiederholung nach transaktionalem Fremdschlüsselfehler geprüft.
App gebaut; bestehendes GUI-/Währungsfeld-Bündel2/2 in19,17s (18,68/0,49).
Keine neuen Tests/IDs, keine Aussage zu Windows-Ereignissen oder committed SQL
Undo.456/386/70 unverändert. Vorstufe ba256ac privat remote/Baum geprüft.
Letztes Original118,41s/DAO2,75s/7Hashes liegt vor diesem Modellumfang; geprüftes
DEB9affc5a bleibt älter. Ohne Zwischenabschluss mit sauberer gespeicherter
Einzeldatensatzlöschung und Invalidierung der Aktionshistorie weiterarbeiten.


Saubere gespeicherte Einzeldatensatzlöschungen nutzen ebenfalls die geprüfte
Cache-Aktionshistorie aus TABLE_DELETE_HISTORY.md. Zelländerungen invalidieren
alte Wiederholungen; doppelte/ungültige Zeilen und schreibgeschützte Quellen
bleiben unverändert. Dirty-/schlüssellose Einzelpfade behalten bestehendes
Verhalten. App gebaut; bestehendes GUI-/Währungsfeld-Bündel2/2 in19,88s
(19,39/0,49), keine neuen CTests;456/386/70 unverändert. Vorstufe22a29fa privat
remote/Baum verifiziert. Weiter ohne Zwischenabschluss: native VarP/StDevP
in Berichts-/SQL-Aggregaten und DVarP/DStDevP in echten Domainaufrufen ergänzen.


Native Populationsstatistik: POPULATION_STATISTICS.md beschreibt VarP/StDevP in
SQL und Berichtssteuerelementen samt PDF/Requery, DVarP/DStDevP für echte Domains
inklusive benannter/Application-Aufrufe und die realen visuellen QBE-Funktionsmodi.
Null/leer/Einzelwert, große Offsets, Gruppen/DISTINCT/Parameter und Fehler geprüft.
App gebaut; erstes Bündel Kern5,32s/Bericht12,97s bestanden. Neue SQL-Testannahme
StDevP-Überlauf korrigiert (StDevP kann1e308 liefern, VarP überläuft): nur betroffenes
Abfragemodell erneut0,13s. Designer-Fixture erwartet zusätzlich verborgene Where-
Quellfelder; nur GUI erneut18,41s. Keine neuen CTests/Vollsuiten-/Windowsbehauptung;
456/386/70 unverändert. Sieben Hashes unverändert; Vorstufe c119f5e privat remote
und Baum geprüft. Anschließend aktuelles Debianpaket bauen/gegen echte Binärdatei
prüfen und unabhängige Implementierung fortsetzen; kein Zwischenabschluss.


Native Folder.Name-Zuweisung in NATIVE_FILE_SYSTEM_OBJECT.md: tatsächlicher
Ordner wird mit vorhandenem atomarem No-Replace-Helfer im bisherigen Elternpfad
umbenannt; gehaltene Objektidentität/Alias und Pfad erst nach Erfolg aktualisiert.
Unicode, Dateiinhalt, zweimaliges Umbenennen und unveränderte Pfade bei Ziel58,
Traversal3251 und Null94 geprüft. App gebaut; bestehender Kern im ersten Lauf1/1
in5,20s; keine weiteren Tests/IDs. F091 und456/386/70 bleiben offen/unverändert.
Vorstufe c8bd82b privat remote/Baum geprüft. Dessen aktualisiertes DEB liegt in
/workspace/work/population-statistics/package/linaccess-0.7.0-Linux.deb: tatsächliche
Build-ID, MDBTools1.0.1, SQLite3.54.1/nestedJOIN/NULL/counter, Rechte/Desktop/keine
Fixtures geprüft; danach DAO2,81s+Original120,75s,2/2 in123,57s. Bekannte Makrogrenze
bleibt. Sieben Hashes vor Paketlauf unverändert. Paket liegt vor Folder.Name.
Ohne Zwischenabschluss weitere allgemeine native Objekt-/Entwurfsanforderungen
implementieren; keinen Abschlussanruf für diese Etappe auslösen.


Native Ordnerverlagerung: Folder.Move und FileSystemObject.MoveFolder benutzen
den vorhandenen atomaren No-Replace-Helfer für einzelne tatsächliche Ordner und
exakte Zielpfade; Name-/Alias-Pfad erst nach Erfolg. Benannte Source/Destination,
Unicode, tatsächliche Unterdatei, frische Collections und unveränderte Pfade nach
58/3251/94 geprüft. App gebaut; bestehender Kern erster Lauf1/1 in5,26s. Keine
neuen Tests/IDs; F091/456/386/70 unverändert. Vorstufe1d8f606 privat remote/Baum
verifiziert. Geprüftes DEBc8bd82b unter /workspace/work/population-statistics/package
liegt vor Name/Move; letztes Original120,75s/DAO2,81s ebenfalls davor. Weiter ohne
Zwischenabschluss: feste numerische TRANSFORM-Kreuztabellen um Avg/Var/StDev/
VarP/StDevP mit nachgewiesener Double-Ausgabetypisierung erweitern.


Feste statistische Kreuztabellen: STATISTICAL_CROSSTABS.md dokumentiert tatsächliche
TRANSFORM Avg/Var/StDev/VarP/StDevP über nachgewiesene numerische physische Felder,
inklusive Aliase, Parameter, Null/fehlende Spalten und stabile Double-Metadaten.
Zuerst gemeinsames Schema-/Abfragemodell-Bündel; Modell0,12s bestand. Zwei konkrete
Implementierungslücken geschlossen: Feldkonverter REAL/DOUBLE und tatsächliche
DAO-Zuordnung nachgewiesener DOUBLE→Typ7. Danach nur betroffenes Schema+DAO2/2 in
2,98s (0,13/2,85); App gebaut. Vorhandene Count/Min/Max-Währungs-/Datums-/Ganzzahl-
Fälle bleiben im gleichen Schemafall geprüft. Keine neuen Tests/Katalogpunkte;
F068/F122 und456/386/70 unverändert. Vorstufe8cbf0af privat remote/Baum geprüft.
Geprüftes DEBc8bd82b und Original120,75s liegen vor diesen späteren Änderungen.
Ohne Zwischenabschluss weitere allgemeine SQL-/Objektmodellanforderungen umsetzen.


Feste Kreuztabellensummen: FIXED_CROSSTAB_SUMS.md beschreibt TRANSFORM Sum mit
nachgewiesenen Double/REAL- oder nativen Currency-Quellen. Geld verwendet den
vorhandenen exakten Currency-Akkumulator, keine rohe SQLite-Gleitkommasumme.
Tatsächliche Double-/Currency-Werte, Dezimalkompensation, Null und DAO-Typ7/5 im
bestehenden Schemafall geprüft: erster Lauf1/1 in0,13s; App gebaut. Integer/Single/
Decimal-Promotion und größere physische MONEY-Bereiche bleiben ausdrücklich offen.
Keine neuen Tests/IDs;456/386/70 unverändert. Vorstufe103af93 privat remote/Baum
geprüft. Geprüftes DEBc8bd82b bleibt älter. Ohne Zwischenabschluss weiter an echten
festen Pivot-Auswahlen First/Last arbeiten, ohne nichtpassende Null-Zeilen als
falsche erste/letzte Pivotwerte einzubeziehen.


Feste First/Last-Pivots: FIXED_CROSSTAB_SELECTORS.md beschreibt tatsächliche
Filterung passender Pivotzeilen vor der Auswahl, inklusive echter passender
Nullwerte. INTEGER2/Currency/Datum und reale DAO-Typen/Variantwerte gegen separate
native Zeilenscans geprüft; keine Behauptung über identische Windows-Besuchsfolge.
App gebaut; vorhandener Schemafall erster Lauf1/1 in0,17s. Nach zusammenhängenden
SQL-Erweiterungen originales Abfrageinventar einmal geprüft1/1 in47,83s:100
klassifiziert,78 ausgeführt (73 gewöhnlich/5 mit technischen Parametern ohne
Access-Ergebnisoracle),22 Grenzen (3 Quellspalten/9 Abhängigkeiten/10 Jet-Bindung).
Alle sieben Upload-/Fixturehashes unverändert. Vorstufe49a60c7 privat remote/Baum
geprüft. Keine neuen Tests/IDs; F068/456/386/70 unverändert. Geprüftes DEBc8bd82b
liegt vor späteren Ordner-/Kreuztabellenänderungen. Ohne Zwischenabschluss
weitere allgemeine DAO-/SQL-Metadatenlücken implementieren.


Nachgewiesene Boolean-DAO-Ergebnisse: DAO_BOOLEAN_RESULTS.md dokumentiert die
fehlende Abbildung tatsächlicher BOOL/BOOLEAN-Deklarationen auf dbBoolean1 und
Size1. Echte QueryDef.Fields ohne Modulausführung sowie Recordset-True/False-
Varianten, vorhandene Currency/Date/Long- und Identitätsgrenzen im gleichen DAO-
Ziel geprüft. App gebaut; Test-Compilerfehler (fehlender Namensraum) präzise
korrigiert, erster tatsächlicher DAO-Lauf1/1 in2,78s. Keine neuen Tests/IDs und
keine Boolean-Inferenz aus beliebigen Integern. F121/F122/456/386/70 unverändert.
Vorstufeff933a1 privat remote/Baum geprüft. Letztes Originalinventar100/78/22 und
sieben Hashes liegen vor diesem kleinen Metadatenumfang; geprüftes DEBc8bd82b
bleibt älter. Ohne Zwischenabschluss allgemeine native SQL-Funktionen fortsetzen.


Native SQL-Zahlenkonvertierung: SQL_NUMERIC_CONVERSIONS.md dokumentiert tatsächliche
CBool/CByte/CInt/CLng/CSng/CDbl-Callbacks über vorhandene VBA-Konvertierung sowie
Boolean/Byte/Integer/Long/Single/Double-Abfrage-/DAO-Metadaten. Rundung, Grenzen,
Verschachtelung, Parameter, WHERE und präzise Fehler im gemeinsamen bestehenden
Bündel geprüft. DAO erster Lauf2,92s bestand; SQLite-BLOB-Literal war im neuen
Test keine Access-SQL-Grammatik: durch tatsächliches Binärfeld ersetzt, nur
Abfragemodell erneut1/1 in0,12s. App gebaut. Keine neuen Tests/Katalogpunkte;
Datums-/Objekt-/Decimal-Transport, CStr und vollständige Regionalsemantik bleiben
offen.456/386/70 unverändert. Vorstufebc7cbf9 privat remote/Baum geprüft. Ohne
Zwischenabschluss nachgewiesene Count-Ergebnistypen in DAO/SQL ergänzen und danach
aktuelles Debianpaket bauen; geprüftes DEBc8bd82b liegt noch vor späteren Umfängen.


Count-Ergebnistypen: COUNT_RESULT_TYPES.md dokumentiert nachgewiesene Long/
INTEGER4-Metadaten tatsächlicher Count-Ausdrücke, QueryDef.Fields und echter DAO-
Felder (Typ4/Size4/Long-Variante). Gesamt-/Null-/Feld-/Gruppen-/Parameter-/leere
Counts und metadatenreine Projektzustandserhaltung im ersten bestehenden Bündel
2/2 in3,12s (DAO2,99/Abfragemodell0,13) geprüft; App gebaut. Keine neuen Tests/IDs,
keine Ableitung aus beliebigen Integerwerten; F068/F121/F122/456/386/70 unverändert.
Vorstufe3fa14b9 privat remote/Baum geprüft. Anschließend ohne Zwischenabschluss
aktuelles Debianpaket bauen und prüfen, GUI/Originalpfad nach zusammenhängenden
SQL-/DAO-Änderungen einmal integrieren; geprüftes DEBc8bd82b bleibt bis dahin älter.


Direkte deklarierte Parameterprojektionen: PARAMETER_RESULT_TYPES.md dokumentiert
Byte/Short/Long-Integer/Single/Double/Boolean-YesNo-Metadaten einschließlich
normalisierter Aliase, kompletter Klammern, echter DAO-Typen/Größen/Varianten und
Null. Nur direkte Parameter annotiert; Byte-Negation erhält keinen falschen Byte-
Typ. App gebaut; erstes bestehendes DAO-/Abfragemodell-Bündel2/2 in3,02s
(2,89/0,13), keine neuen Tests/IDs;456/386/70 unverändert. Vorstufecc19000 privat
remote/Baum geprüft. Dessen aktualisiertes DEB /workspace/work/count-result-types/
package/linaccess-0.7.0-Linux.deb besteht echte Build-ID/MDBTools1.0.1/SQLite3.54.1/
nestedJOIN/NULL/counter/Rechte/Desktop/keine-Fixtures-Prüfung; danach GUI19,32s und
Original119,69s,2/2 in139,02s, alle sieben Hashes unverändert. Bekannte Makrogrenze
bleibt. Paket und Integration liegen vor dieser Parameterannotation. Ohne
Zwischenabschluss native SQL-Potenzoperatoren mit echter VBA-Präzedenz fortsetzen.


Nativer SQL-Potenzoperator: SQL_POWER_OPERATOR.md dokumentiert tatsächliche
^→VBA-Auswertung mit strukturellen Atomen, Linksassoziativität/Vorzeichen nach
MS-VBAL5.6.9.1, Klammern/Funktionen/Parametern/Feldern/WHERE, Double-/DAO-Typen und
Null. Quotierte/literale ^ bleiben intakt, Originalüberschriften bleiben sichtbar.
App gebaut; erstes bestehendes DAO-/Abfragemodell-Bündel2/2 in3,17s (3,02/0,15).
Vorhandene Zero-negativ-/Unterlaufgrenze3251 beibehalten; kein Windows-/voller SQL-
AST-/Datum-/Decimal-Anspruch. Keine neuen Tests/Katalogpunkte;456/386/70 unverändert.
Vorstufeca0ebc0 privat remote/Baum geprüft. Geprüftes DEBcc19000 unter
/workspace/work/count-result-types/package/linaccess-0.7.0-Linux.deb und GUI19,32/
Original119,69/7Hashes liegen vor Parameterannotation/Potenz. Ohne Zwischenabschluss
weiter echte typisierte numerische SQL-Arithmetik und Divisionsfehler umsetzen.


Typisierte numerische SQL-Arithmetik: TYPED_SQL_ARITHMETIC.md beschreibt echte
Double-Operationen, gebrochene Ganzzahldivision, nachgewiesene Feld-/Parametertypen,
Null, WHERE/HAVING und reale SQLite-Ursprünge auch bei Sternprojektionen. Read-only
Treiber-Cache prüft Schema/Katalog/Definition/Speicher; keine Werte/VBA-Module.
0/0 und numerischer Überlauf melden normgemäß6, sonstige Division durch0 meldet11;
SQL-Fehler11 jetzt korrekt weitergereicht. Core5,55s/GUI18,91s bestanden vor letzten
SQL-Verfeinerungen; zuletzt DAO3,00s und Abfragemodell0,19s. Import-Cachefixture
verwendet tatsächlichen REAL-Import mit Double-Metadaten samt normaler Logtabelle;
DAO erstellt physisch DOUBLE. Metadatenänderung ohne Schemaversion, TEMP-Schatten,
reale Untertypen und unveränderte Überschriften geprüft. Normale indizierte
ID-Prädikate bleiben unverpackt, tatsächlicher Scan-Zähler0 bestätigt. Keine
neuen Tests/IDs; F041/F067/F068/F071/F121/F122/456/386/70 unverändert. Vorstufe2fdd9dc
privat remote/Baum geprüft. Geprüftes DEBcc19000 liegt vor späteren Umfängen.
Danach ohne Zwischenabschluss aktuellen Paket-/Original-/Inventarlauf ausführen
und weitere native Zahlentyp-/Operatorschritte fortsetzen. Kein Abschlussanruf.

Native SQL string conversion: [CStr and checked source types](docs/NATIVE_SQL_CSTR.md).

Laufende Berichtssummen je Gruppe oder über alle Datensätze: [Umfang und Ausgabe](docs/REPORT_RUNNING_SUM.md).

SQL-Zeichenfolgen mit nativen VBA-Regeln: [Str, Left/Right/Mid und Replace](docs/NATIVE_SQL_STRINGS.md).

Native SQL-Suche und Leerzeichenbehandlung: [InStr, StrComp und Trim](docs/NATIVE_SQL_SEARCH_TRIM.md).

Gruppenköpfe auf Folgeseiten und native Abschnitts-API: [Umfang](docs/NATIVE_REPORT_REPEAT_HEADER.md).

Typisierte ASCII-Schreibweise und Rückwärtssuche in SQL: [LCase/UCase, StrReverse/InStrRev](docs/NATIVE_SQL_CASE_REVERSE.md).

VBA-Standardmodule modelllos öffnen und bearbeiten: [DoCmd.OpenModule](docs/MODELESS_MODULE_EDITOR.md).


Begrenzte exakte Decimal-Feldbearbeitung (2026-11-11):
[NATIVE_DECIMAL_FIELD_WRITES.md](docs/NATIVE_DECIMAL_FIELD_WRITES.md).
Physische Felder mit belegtem p/s und tatsächlichem passendem CHECK erlauben
DAO Edit/AddNew/Update/GetRows sowie Datenblatt-Eingabe/Paste/Undo/Redo/NULL/Save.
Rundung erfordernde Werte verweigern Fehler6 vor Pufferänderung. Originalwerte
für gebundene UPDATE/DELETE kommen aus dem unveränderten Query-Speicher statt
aus Qt-EditRole-Text; eindeutiger Treffer erforderlich, Dubletten unverändert.
App/Helper gebaut; bestehendes GUI-/Import-Bündel2/2 in17,78s (17,52/0,25),
einschließlich unabhängiger Jet-Datei, bestanden. Keine neue CTest-ID.
Formularschreiben, Erstellung, NichtNULL-Defaults, volle DAO-/Locale-/Rundungs-
und MDB-Roundtripparität bleiben offen. F014/F017/F055/F067/F068/F340 offen;
feste456/386 bestätigte Teilumfänge/70 offene Vollanforderungen unverändert.
Aktueller Gesamtpaket-/Originalbeleg: Quelle e666d576064bf0976175dbc0fdb78aa23a21a5bf,
Baum4624e67ce04b00e31652d2016b44169f248bc330, Integrationsbau/DEB/Paketprüfung
bestanden, Inventar/Original2/2 in183,33s (54,43/128,89), alle7 Hashwerte gleich.
Dieses Paket enthält den exakten Jet-Import, noch nicht die Feldbearbeitung.
Bekannte Original-Makrogrenze unverändert; keine vollständige Access-Parität.


Exakte physische Decimal-Formularbearbeitung (2026-11-11):
NATIVE_DECIMAL_FORM_WRITES.md. Controls/Value, direkte Datensatzfelder, Save und
Dirty-Vergleich nutzen belegtes p/s und tatsächlichen CHECK; Konvertierung vor
Pufferänderung. App/Helper gebaut; bestehender Import bestanden (0,24s), nach
Korrektur der technischen GUI-Formulardefinition ausschließlich betroffene GUI-
Prüfung wiederholt: bestanden18,62s. Exakte Speicherung >2^53, ungültige Skala
Fehler6 ohne Wert-/Dirty-Verlust, NULL-Speicherung. Keine neue CTest-ID.
F014/F055/F056 offen; feste456/386 Teilumfänge/70 Vollanforderungen unverändert.
Vorstandd68581f2/Baumc94b77ed32a48a980a8390bed20131b8ea191a7c privat/exakt
veröffentlicht; Paket-/Originalbeleg e666/183,33s liegt vor Schreibwegen.


Exakte native Decimal-Suche und physische Formularfilter (2026-11-11):
NATIVE_DECIMAL_FIND_FILTER.md. Gemeinsamer FindRecord-Payload und numerisch
exakter Vergleich für Tabelle/Abfrage/Formular; belegte Schlüssel nicht als
beliebige BLOBs überspringen. Direkte Formulare nutzen explizite Feldprojektion
und typisierte Filter nach physischer/TEMP-Prüfung. Tatsächliche Texteingabe mit
zusätzlicher Nachkomma-Null bleibt exakt; numerische Gleichheit statt erfundener
Skalen-Textidentität. Navigation der Prüfung über RecordsetClone/Bookmark.
App/Helper gebaut, bestehendes Modell bestanden0,47s; nach Projektionskorrektur
nur betroffene GUI wiederholt: bestanden18,18s. Keine neueCTest-ID/Windows-
Referenz. F014/F056/F067/F068/F373 offen, feste456/386/70 unverändert.
Vorstand69bceb60/Baum5ff24c1e3f55fc77938d770f241ee74ae6e11ec4 privat/exakt
veröffentlicht. Paket-/Originalbeleg e666/183,33s liegt vor diesen Schreibwegen.


Physische Formularidentität und typisierte SQL-Aktionen (2026-11-11):
PHYSICAL_FORM_ROW_IDENTITY.md / NATIVE_TYPED_SQL_ACTIONS.md. Formulare wählen
belegt unüberdecktes rowid/_rowid_/oid für Lesen/Save/Insert-RETURNING/Delete;
Alias kollidiert nicht mit eigenen Feldern, DataEntry filtert diese Identität.
Geänderte Identitätsauflösung verlangt Requery; ohne verfügbare Identität3251.
Echte GUI-Prüfung mit gleichen benutzerdefinierten rowid-Werten, Speichern,
bestätigtem Löschen, DataEntry und vollständig überdeckten Namen bestanden18,36s.
Physische UPDATE-Ausdrücke und DELETE-Kriterien nutzen bekannte native Typen/
Aliase. Aufgelöster Aktionskontext verweigert unbelegte Date/NichtDate-Mischung
statt SQLite-Text/Zahl-Fallback; Prüfung bleibt auf Schreibausdrücke begrenzt.
Date/Date und Date/NULL erhalten bestehenden Pfad. Decimal-Zielkonvertierung
weiter3251. App/Helper/DAO/Modell/GUI gebaut; nach Korrektur nur betroffene DAO/
Modell wiederholt:2/2 in6,19s (5,74/0,45). Alle7 geschützten Hashwerte gleich.
Keine neueCTest-ID/Windows-Referenz oder Gesamtparitätsbehauptung. F056/F057/
F067/F068 offen; feste456/386 bestätigte Teilumfänge/70 Vollanforderungen.
Vorstandc09a7182/Baum17a2e5e40019adaa150298ac0a3dda5262d9e85a privat/exakt
veröffentlicht; nächster gemeinsamer Paket-/Originalbeleg folgt für Schreibwege.


Begrenzter exakter ACE2010-Numeric-Import (2026-11-11): ACE2010_DECIMAL_IMPORT.md.
MDBTools MDB_VER_ACCDB_2010 nutzt gegen unabhängige Datei belegtes17-Byte-Layout;
p28/s4 und p28/s28, ±28stelligeWerte, >2^53,1e-28,Null ohneDouble. Optionaler
Jackcess-Generator V2000/V2010 kompiliert und V2010-Datei wiedergeöffnet/geprüft.
App/Helper/Import gebaut, bestehende Importprüfung mit echter Jet4-Datei0,46s
und ACE2010-Datei0,26s bestanden; Roh-/CSV-/Wert-/DAO-/Constraint-/Quellhashwege.
Andere ACE-Versionen/Properties/AutoNumber/Complex/VBA/Originalformat-Schreiben
bleiben offen; keine Windows-Ausführung/neueCTest-ID/Katalogpunkte.456/386/70fest.
Gemeinsamer Paket-/Originalbeleg der vorherigen Schreib-/Such-/Identitätswege:
Quelle234057bb69b26e01ec5b5f606a09be32806c9f91,
Baum7e3fb9b65cabbdb6e1f0904ed73d30b7de97c2fc, privat/exakt veröffentlicht.
Integrationsbau/DEB/Paketprüfung bestanden, Inventar/Original2/2 in187,30s
(55,73/131,58), alle7 geschützten Hashwerte gleich. Inventar unverändert78/100
ausführbar,22 offen; bekannte Original-Makrogrenze bleibt, kein initialisierter
Geschäftsablauf/volleAccess-Parität behauptet. Paket liegt vor ACE-Erweiterung:
/workspace/work/decimal-forms-actions-package/package/linaccess-0.7.0-Linux.deb.


Exakte physische Decimal-SQL-Aktionen und DELETE-Stern (2026-11-11):
NATIVE_DECIMAL_SQL_ACTIONS.md / SQL_DELETE_STAR.md. INSERT VALUES, ein expliziter
physischer INSERT SELECT und direktes UPDATE konvertieren mit belegtem p/s und
tatsächlichem CHECK. Ausdruckstyp wird mitgeführt; nur belegtes Decimal darf
internen BLOB-Schlüssel liefern. Binärquellen13, Skalen-/Präzisionsüberschreitung6,
Null exakt. CDec-Aktionssyntax wird bis zum belegten physischen Adapter aufgeschoben;
kein ungeprüfter Fallback. MakeTable ohne Ziel-p/s und bareDecimal-Kriterien3251;
explizite Bool-Konvertierung möglich. DELETE * FROM wird für einzelne Tabellen
normalisiert und durch denselben typisierten Alias-/Kriterienweg geführt.
App/Helper/DAO/Modell/Import gebaut; bestehendes Bündel3/3 in6,86s (5,96/0,43/0,46)
mit echterJet-Datei bestanden; identische Import-/Aktionsprüfung für echteACE2010-
Datei0,36s bestanden. Exakte >2^53-/1e-28-Werte, arithmetisches UPDATE, VALUES/
SELECT-Anfügen,Null, typisiertesDelete, Typ-/Skalen-/Präzisions-/MakeTable-Abweisung
und unveränderteWerte. Alle7 geschützten Hashwerte gleich. Keine neueCTest-ID oder
Windows-Referenz; keineRundungs-/Join-/Subquery-/Gesamtparität.456/386/70fest.
Vorstandeb0b2771/Baumef90bc148d38ee58399926164a091d5a56559353 privat/exakt
veröffentlicht. Letzter Gesamtpaket-/Originalbeleg234057bb/187,30s vorACE/SQL-
Erweiterung; nächster gemeinsamer Beleg folgt. Direkt weiterentwickeln.


Native SetWarnings-Zustände (2026-11-11): NATIVE_SETWARNINGS.md. Tatsächliche
Modul-/Formular-DoCmd-Member mit WarningsOn-Namensbindung und einmaliger Boolean-
Konvertierung/Owner-Nachprüfung vor Mutation; appweiter Zustand standardmäßigOn.
VBA-Zustand bleibt über Fehler bestehen; native Makroaktion stellt nach eigenem
Aufruf/Stop/Fehler On wieder her. Datensatz-Löschbestätigung nutzt Zustand bei
bestehenden Events/Cancel/Transaktionen. Explizite MsgBox/InputBox/Fehler behalten
bestehenden Pfad; keine zusätzlichen SQL-Zustimmungsdialoge. Öffentliche Microsoft-
Verträge zu persistentemVBA und automatischemMakroende vollständig herangezogen,
keine Windows2003-/beliebigeNested-/alleSystemdialog-Parität behauptet.
App/Helper/Core/GUI gebaut; bestehendes Bündel2/2 in19,11s (0,52/18,58) bestanden,
inklusive realem VBA-Err.Raise, benannterBindung, unverändertem Zustand nach
ungültigen Argumenten, tatsächlichemDelete, MakroStop/Error und expliziterMsgBox.
Alle7 geschützten Hashwerte gleich. Keine neueCTest-ID; F059 offen,456/386/70fest.
Aktueller gemeinsamer Paket-/Originalbeleg: Quellstand
a4f8ef4d4754a98511f303f5d11b82c15c54e83c,
Baume1907968dd6cde178da5080241aa5b04414f2844, privat/exakt veröffentlicht.
Integrationsbau/DEB/Paketprüfung bestanden, Inventar/Original2/2 in185,44s
(54,91/130,53),7Hashesgleich; Inventar unverändert78/100 ausführbar,22offen.
Bekannte Original-Makrogrenze unverändert; kein initialisierterGeschäftsablauf.
Paket /workspace/work/decimal-actions-package/package/linaccess-0.7.0-Linux.deb
enthält ACE/Decimal-SQL/DELETE-Stern, liegt vor SetWarnings. Direkt weiterarbeiten.


Exakte Full-Range-Currency-Abfragesnapshots (2026-11-11):
EXACT_CURRENCY_QUERY_SNAPSHOTS.md. Pure signed64-Parameterbindung bleibt durch
geprüfte Filter-/Sort-Wrapper erhalten, Original-Bindungs-SQL gehasht; Änderungen
an SQL oder gleichlangem Originalausdruck3251. DAO-Snapshots/verketteteKopien/
Find, exakte Currency-/expliziteDecimal-Vergleiche, CVar/CCur/CStr/VarType und
bekannte Tick-Quelltypen erhalten letzte1e-4-Stelle/Typ5/Size8 ohneDouble.
Unbelegte Zahlenmischung/Feldarithmetik/Negation/CAST/SUM und physische SQL-
Tickziele verweigert; bestehende Parameterarithmetik bleibt. Bestehender
Parametertest erwartete nochSQLiteTrue1; tatsächlicher schonimplementierter
AccessBool-Wert-1 bestätigt und Erwartung korrigiert, kein Produkt-Boolcode geändert.
Prüfung fand ungebundenenTick-SUM-Pfad, nun3251; anschließend Quellbindungs-Hash
gegenausgetauschteOriginalausdrücke gesichert. App/Helper/DAO/Modell/Parameter
gebaut, DAO/Modell5,58/0,61s bestanden; ausschließlich betroffeneParameterprüfung
wiederholt, abschließend0,27s bestanden. Keine neueCTest-ID/Windows-Ausführung.
F014/F054/F055/F067/F068 offen; feste456/386 Teilumfänge/70 Vollanforderungen.
Vorstand83c6e0c8/Baumb3953096aaef66ae517f93425c6ff19168a3f6b9 privat/exakt
veröffentlicht. Letzter Gesamtpaket-/Originalbeleg a4/185,44s vor SetWarnings/
Currency-Erweiterungen. Unmittelbar weiterentwickeln; keine Gesamtparität.


Exakte Currency-Quellarithmetik/SUM (2026-11-11):
EXACT_CURRENCY_FIELD_ARITHMETIC.md. Belegte Currency-Operanden mit Tickquelle
rechnen +,-,* im bestehenden VBA-Currency-Kern und liefern signed64-Ticks/Typ5;
Negation geprüft bisMIN-Überlauf6. Tick-SUM verwendet bestehende geprüfteCurrency-
Akkumulation mitInteger-Ein-/Ausgabe,Nullskip/Nullfürleer und Fehler6beiÜberlauf,
auchbeiZwischenüberlauf. Keine ungemesseneJet-Aggregatreihenfolge behauptet.
LegacyREAL-SUM behält Transport/Grenzen. UnbelegteZahlenmischung/AVG/Statistik/
CAST/physischeTick-SQL-Zielkonvertierung bleiben offen/gesperrt.
App/Helper/Parameter/DAO/Modell/SUM gebaut; bestehendes Bündel3/3 in6,89s
(0,13/6,30/0,45), bestehender Legacy-SUM-Bereich0,09s bestanden. Tatsächliche
64-Bit-Grenzen/1e-4-Stellen, Grundrechenarten, Negation, Null, SUM und Überlauf,
Arithmetik in gehashtem abgeleitetemFilter geprüft. Alle7 geschütztenHashesgleich.
Keine neueCTest-ID/Windows-Referenz;456/386 bestätigteTeilumfänge/70 Vollanforderungen.
Vorstand1631a03b/Baum6519c5d6d0dd9ab93a220e16f85fb05419b09959 privat/exakt
veröffentlicht. Gemeinsamer Paket-/Originalbeleg folgt nach dieserEtappe;
letzter a4/185,44s liegt vor SetWarnings und Currency-Snapshot/Quellarithmetik.
Direkt weiterentwickeln, keineGesamtparitätbehaupten.


Currency-SQL-Zielkonvertierung (2026-11-11):
EXACT_CURRENCY_SQL_TARGETS.md. Geprüfte INSERT VALUES/einzelne INSERT SELECT/
direkte UPDATE übertragen belegte Eingabetypen in Tick-/LegacyREAL-Currencyziele.
Signed64/letzte1e-4-Stelle, Tickkopie nachREAL, Decimal-Rundung, Null/Defaults,
Überlauf6/Binary13/Legacygrenze3251 und atomarer Abbruch geprüft. Nichtadaptierte
Tick-Joins verweigert; SQLiteRETURNING vor Schreibwirkung3251. Parametertest
fand lokaleTick-Inferenz trotz äußererREAL-Bindung; Optimierung im Aktionsausdruck
unterbunden. App/Helper/Parameter/Insert/Update/DAO/Modell gebaut; Insert/Update/
DAO/Modell0,13/0,14/6,25/0,50s bestanden, nur betroffeneParameterprüfung wiederholt:
0,18s bestanden. Keine neueCTest-ID/Windows-Referenz.456/386Teilumfänge/70offen.
Gemeinsamer Paket-/Originalbeleg vor dieserEtappe: bb7e08fc276da8b239330c74687eef91ca7e7303,
Baum03dbb085759ce528e42d49c20ef8fcf9efad4c9c, privat/exakt veröffentlicht.
Integrationsbau/DEB/Paketprüfung bestanden, Inventar/Original2/2 in183,19s
(53,14/130,05),7Hashesgleich; Inventar78/100 ausführbar,22offen, bekannte
Original-Makrogrenze unverändert. Paket currency-warnings-package enthält
SetWarnings/Currency-Snapshots/Quellarithmetik, noch nicht dieseZielkonvertierung.
Direkt weiterarbeiten; keine vollständigeAccess-Parität.


Exakte Currency-Datenblattbearbeitung (2026-11-11):
EXACT_CURRENCY_GRID.md. Tickfelder zeigen/bearbeiten exaktenCurrencytext;
typisierteZwischenablage und Undo/Redo behalten Tickeinheiten ohneZweitskalierung.
Vorbereitete physische UPDATE/DELETE benutzen roheOriginalwerte statt Qt-Textcache.
App/GUI gebaut, bestehender gebündelterGUI-Bereich1/1 in18.46s bestanden:
Signed64-Grenzen/echterEditor/Kopie/Undo/Redo/Rundung/Überlauf/NULL-Speichern.
Prüffallmarkierung nach Save korrigiert, nurbetroffenenBereich wiederholt.
Keine neueCTest-ID/Windows-Beobachtung;456/386Teilumfänge/70offen.
Currency-SQL-Zielkonvertierung bereits4ee2dafe1d0a3ed6606225a83eafe34de66989eb,
Baumab93422991a81abeec2cf451d2795a53e7608550 privat/exaktveröffentlicht.
Letzter Gesamtpaket-/Originalbeleg bb7/183,19s liegt vor diesenbeidenEtappen.
Direkt weiterentwickeln; Original-MONEY-Import/volleParität bleibenoffen.


Exakte Currency-Selektoraggregate (2026-11-11):
EXACT_CURRENCY_SELECTORS.md. Min/Max/DISTINCT und First/Last erhaltenTicktransport,
Typ5 und volleCurrencygrenzen, auch gruppiert und inVarType/CStr. Bestehende
NULL-/Ausführungsreihenfolgegrenzen bleiben. App/Parameter/DAO/Modell gebaut,
Bündel3/3 in6,73s (0,20/6,07/0,45) bestanden. Keine neueCTest-ID/Windows-Referenz.
456/386Teilumfänge/70offen. VorigeDatenblattetappe4ce175841213d0a83dda7c14b090dd53e18f4d3e,
Baum94832e55adfc5b66322a952fdf4d73eb25a9ce73 privat/exaktveröffentlicht.
Gesamtpaket-/Originalbeleg für gemeinsameSQL-/Datenblatt-/Selektoretappen folgt.
Direkt weiterarbeiten; keinevollständigeParitätbehaupten.


Exakte Decimal-Literalstandardwerte (2026-11-11):
EXACT_DECIMAL_DEFAULTS.md. Belegte p/s-Decimalspalten übernehmen passende numerische
Standardwerte direkt als24Byte-Schlüssel ohneDouble-SQL-Auswertung. Quellenlexik
bleibtMetadatum; DAO.DefaultValue kanonisch, AddNew/Datenblattneuzeilen/Formulardraft
exakt, reineAnzeige schreibtkeineZeile. FehlerhafteSkala/Bereich/Nichtzahl vorDDL
verweigert. RohesDefaultliteralnurmitbelegterDecimalspalte/echtemCHECK interpretiert.
UnabhängigerJet-Generator prüftp/s/Werte/Defaults/NULL nachWiederöffnung;
Jackcess-DefaultbehandlungimGenerator nachexplizitenNULL-Zeilen gesetzt. Fehlenden
Decimal-Header vorPrüfung ergänzt. App/Helper/Import/DAO/GUI gebaut;
Bündel3/3 in25,62s (18,97/6,33/0,32) bestanden, alle7geschütztenHashesgleich.
Keine neueCTest-ID/Windows-Referenz; F014/F015/F055 offen,456/386Teilumfänge/70offen.
LetzterGesamtpaket-/Originalbeleg dbd87ce1009e199e89d92437262c22bcb1c71f1f,
Baumec121029cfc544f90849d65ea998fbc6387fe11f, privat/exaktveröffentlicht:
Bau/DEB/Paketprüfung bestanden, Inventar/Original2/2 in184,50s (54,79/129,70),
7Hashesgleich. Paket currency-exact-package enthältSQL-/Datenblatt-/Currency-
Selektoretappen, liegtvorDecimal-Defaults. Inventar weiterhin78/100 ausführbar,
22offen; bekannteOriginalmakrogrenze bleibt, keinevollständigeParität.
Direkt weiterarbeiten.


WählbarerTabellenprimärschlüssel (2026-11-11):
TABLE_AUTOMATIC_KEY_CHOICE.md. NeuerTabellendesigner kann automatischesid-PK-Feld
abwählen; manuellesid bleibt dannnormalesFeld ohneGenerator/erfundenenPK.
AusgewähltesAutoid reserviertNamennurfürdiesenModus; Konflikt erhältEingaben.
Autoid-alleinigeTabelleerlaubt, ohneAutoid mindestens einFelderforderlich.
VorhandenenDAO-Katalog/Savepoints/Indexpfad wiederverwendet. App/GUIgebaut,
gebündelterbestehenderGUI-Bereich1/1 in19.29s bestanden. Keine neueCTest-ID/
Windows-Beobachtung; F080offen, feste456/386Teilumfänge/70offen.
Decimal-Defaults53ff703d64e17d2e08fb072bbd2ca5ea44b9f334,
Baumdf3b4972f7cea8bf675be7626fd0065a494839af privat/exaktveröffentlicht.
LetzterPaket-/Originalbeleg dbd87ce/184,50s liegtvorDecimal-Defaults/Schlüsselwahl.
Direktweiterarbeiten; keinevollständigeAccess-Parität.


CurrencymitbelegtenGanzzahloperanden (2026-11-11):
EXACT_CURRENCY_INTEGRAL_OPERANDS.md. +,-,*, Vergleiche/IN/BETWEEN akzeptieren
belegteByte/Integer/Long/Boolean-Felder odertypisierteSkalarergebnisse nebenTicks.
VorhandenerVBA-Currency-Kern, signed64-Ergebnis/Boolean-1/NULL erhalten. SQL-UPDATE
nutztgleichenZieladapter, Überlauf6 rolltauchvorherigeZeilenänderungenzurück.
UnbelegteLiterale/ungeprüfteSQLiteinteger/Floatingmischung unverändertverweigert;
keine erfundeneJet-Promotion/Windows-Referenz. App/Parameter/DAO/Modellgebaut,
Bündel3/3 in7,05s (0,22/6,32/0,51) bestanden,7geschützteHashesgleich.
Keine neueCTest-ID;456/386Teilumfänge/70offen. Schlüsselwahl6a8da8714dc291a384b183b39655690064a57093,
Baumc25c09c7301045c1b7ba8b7212950a1e965a6f92 privat/exaktveröffentlicht.
LetzterGesamtpaket-/Originalbeleg dbd87ce/184,50s liegtvorDecimal-Defaults/
Schlüsselwahl/dieserOperandenetappe. Direktweiterarbeiten.


CurrencyinbedingtenSQL-Ergebnissen (2026-11-11):
EXACT_CURRENCY_CONDITIONALS.md. Nz/IIf/Choose/Switch vereinheitlichenbelegteCurrency-
Tick-/REAL-Wertzweige zuTicks; typisierteWiederanalyse verwendetgleichenTyp.
Bedingung/Auswahlindex/Round-PräzisionmitTicks bestimmtjetztnichtfälschlichdas
REAL-Ergebnisencoding. BestehendeeagerAuswertung/Mischtypgrenzen bleiben.
App/Core/Parameter/DAO/Modellgebaut, Bündel4/4 in7,36s (0,53/0,32/5,93/0,57)
bestanden,7geschützteHashesgleich. Keine neueCTest-ID/Windows-Referenz;
456/386Teilumfänge/70offen. VorigeGanzzahletappefad7b1ae7e1472eaf6ea7b1c42591d93ad1b12c5,
Baum0a5d9a4227a4897a163954c9e583e769004b9013 privat/exaktveröffentlicht.
LetzterPaket-/Originalbeleg dbd87ce/184,50s liegtvorDecimal-Defaults/
Schlüsselwahl/Ganzzahloperanden/Bedingungen. Direktweiterarbeiten.


ExakteTypeninUNION (2026-11-11):
EXACT_TYPED_UNION.md. ParameterloseUNION/ALL bereitetSELECT-Arme einzelnvor;
Currency-REAL/Ticks vorVergleich/Deduplizierung/Sortieren einheitlichsigned64,
physischeDecimalspalten behaltenSchlüssel. ErsteArmnamen/Typ5/read-onlyDAO,
NULL/ALL-Multiplizität/einfacheglobaleSortierung erhalten.32Arme/256Spalten,
eindeutigeArmnamen/kompatibleExacttypen; unsupportedExactformen3251.
BestehendeCDec-Mehrfach-SELECT-Grenze bleibt; Decimalbelegmitwirklichimportierten
Spalten. App/Parameter/DAO/Modellgebaut; DAO/Modell5,98/0,47s bestanden;
nurbetroffeneParameterprüfungwiederholt:0.29s bestanden. Keine neueCTest-ID/
Windows-Referenz,7geschützteHashesgleich;456/386Teilumfänge/70offen.
Bedingungsetappea00b4ffdc48b547a65224a273ce43d8bcf68fd80,
Baumdb870b2d11863291148a895e3c9f9a5a8771ea7f privat/exaktveröffentlicht.
GemeinsamerPaket-/Originalbeleg nachdieserEtappe; letzterdbd87ce/184,50s liegt
vorDecimal-Defaults/Schlüsselwahl/Ganzzahloperanden/Bedingungen/UNION.
Direktweiterarbeiten, keinevollständigeParität.

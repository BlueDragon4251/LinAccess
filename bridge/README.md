# Access-2003-VBA aus einer MDB exportieren

Die originale `.mdb` enthält VBA gegebenenfalls in Formular-/Berichtsmodulen.
LinAccess kann diese *eingebetteten VBA-Streams* derzeit **nicht direkt unter
Linux** extrahieren. Der portable VBA-Quelltext muss zunächst auf einem
Windows-Rechner mit installiertem Desktop-Microsoft-Access exportiert werden.

1. LinAccess-Quellarchiv auf dem Windows-Rechner entpacken.
2. Die `.mdb` dort bereitstellen. Nur mit eigenen/vertrauenswürdigen Datenbanken
   arbeiten; die Exportbrücke öffnet eine temporäre Kopie.
3. In PowerShell (5.1+) aus dem entpackten Quellordner ausführen:

   ```powershell
   powershell.exe -NoProfile -File .\bridge\Export-LinAccessBridge.ps1 `
       -DatabasePath "C:\Daten\Keksrezepte.mdb" `
       -OutputDirectory "C:\Daten\Keksrezepte-Bridge"
   ```

   Wenn **ausdrücklich Microsoft Access 2003** und nicht das meist als
   Standard registrierte Access 365 verwendet werden soll:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\bridge\Export-LinAccessBridge.ps1 `
       -DatabasePath "C:\Daten\Keksrezepte.mdb" `
       -OutputDirectory "C:\Daten\Keksrezepte-Bridge-2003" `
       -AccessProgId "Access.Application.11" `
       -RequiredAccessMajorVersion 11
   ```

   `Access.Application.11` bezeichnet den COM-Eintrag von Access 2003;
   in Mehrfachinstallationen kann die Registrierung dennoch anders liegen.
   **Darum prüft die Bridge zusätzlich die tatsächliche Versionsnummer und
   bricht bei Abweichung ab, bevor sie die MDB öffnet.** Falls das COM-Objekt
   nicht registriert ist, kann das Skript Access 2003 nicht erzwingen.
   Ein neuer, leerer Ausgabeordner ist für jeden Versuch notwendig.

4. Im Ausgabeordner `manifest.json` prüfen. Jedes Modul hat einen Status:
   `source_only`, `failed` oder `unavailable`. Ein Export kann wegen
   Office-Sicherheitseinstellungen oder projektgeschützter VBA-Quellen scheitern;
   das Skript ändert diese Einstellungen **nicht**.
5. Den gesamten Exportordner auf Linux übertragen, LinAccess-Projekt öffnen,
   `Bridge-Export öffnen` wählen und den Ordner importieren.
6. Importierte VBA-Module sind im Explorer als Quellobjekte sichtbar.
   Doppelklick, Prozedur auswählen, zur **eingeschränkten** Ausführung bestätigen.
   Für `Me!Feld` und `DoCmd` ein eigenes natives LinAccess-Formular erstellen
   und dessen Designerfunktion `VBA aus Bridge übernehmen` benutzen.

Der Import prüft SHA-256 jedes Artefakts, erhält Originalbytes und führt beim
Import **keinen** VBA-Code aus. Vollständige VBA-/Access-/DAO-/COM-Kompatibilität
ist auch nach erfolgreichem Export **nicht** gegeben. `.mdb` selbst und
Formulare/Berichte werden nicht 1:1 in ausführbare Qt-Layouts übersetzt.

Ein vom Nutzer mit Microsoft Access 365 exportiertes Access-2003-Projekt
mit 26 Quellobjekten wurde erfolgreich in LinAccess importiert. Das beweist
**keine** Access-2003-COM-Exportfunktion und keine allgemeine VBA-Kompatibilität.
Für neue Exporte stehen Version und ProgID im Manifest. Maßgeblich bleiben
die tatsächlichen `manifest.json`-Statusangaben.

## Macro sources and read-only query metadata

The regular exporter now includes actual `AllMacros` / `SaveAsText(acMacro=4)`
artifacts. `-MacrosOnly` excludes form/report/module/query SQL and VBIDE source
exports. `-IncludeQueryMetadata` adds existing local SELECT/crosstab/UNION
QueryDef field/parameter types and source relationships, with individual failures
and SQL fingerprints. It never opens recordsets or executes action queries;
projects with attached tables and nonlocal/action query types are classified as
uninspected. Connection strings and record values are not exported.

`START.cmd` / `Start-Makroexport.ps1` offer an Access 2003 file picker, force the
registered version 11 and disabled automation macros, operate on a temporary
copy, compare original SHA-256, and package results even after export failures.
The returned macro definitions contain private actions/conditions/arguments;
keep them outside Git. No MDB or VBA source is included in this mode. Native
execution of imported Access macro text is not yet claimed.

Both scripts passed the official PowerShell 7.4.6 syntax parser on Linux.
Windows PowerShell 5.1 / Access 2003 COM execution remains to be observed from
the actual returned result; syntax validation is not that execution proof.

## Referenzprüfung mit Access 2003

`Test-LinAccessReference.ps1` prüft drei offene Verhaltensfragen in einer
neu erzeugten temporären MDB. Es verarbeitet keine Quelldatei und benötigt
keinen Zugriff auf ein VBA-Projekt. Voraussetzung ist eine Windows-Installation
mit Microsoft Access 2003 und der COM-Registrierung `Access.Application.11`.
Die Prüfung bricht bei einer anderen Hauptversion ab.

```powershell
powershell.exe -NoProfile -File .\bridge\Test-LinAccessReference.ps1
```

Der Test erzeugt eine Tabelle mit einer technischen Zeile, eine Abfrage mit
elf Ergebnisfeldern und ein Formular mit einem leeren Textfeld sowie einem
Kombinationsfeld. Die Ausgabe ist JSON. `currency_plus_one` muss 1,0001 ergeben.
Die Spaltenindizes beginnen bei null. Bei fünf konfigurierten Spalten muss
`column_4_of_5` den Wert 50 liefern, bei elf Spalten `column_5_of_11` den
Wert 60. Schlägt eine dieser Kontrollen fehl, wird die Ausgabe verworfen.

`column_5_of_5` dokumentiert die Abfrage der sechsten Spalte bei nur fünf
konfigurierten Spalten. `ccur_empty_control` erfasst den Ausdruck `CCur` für
ein leeres Textfeld über Access Eval. Die Messung unterscheidet einen
zurückgegebenen Wert, Null und einen COM-Fehler. Ein HRESULT ist keine
VBA-Fehlernummer. Das Ergebnis dient dem Vergleich der Komponenten. Die
ursprüngliche Anmeldung und der Kassenablauf werden dabei nicht ausgeführt.

Auf Linux wurden Syntax, Plattformprüfung und Ergebnisumwandlung geprüft.
Der Lauf mit Access 2003 steht noch aus. Das Skript löscht zum Schluss die
erzeugte MDB und ihre Sperrdatei. Geöffnete Office-Sicherheitsdialoge und
lokale Richtlinien können die Ausführung verhindern.

## Optional report design metadata

For a **trusted** database, pass `-IncludeReportMetadata` with a normal complete
export (not `-MacrosOnly`). The bridge inspects report GroupLevel properties in
hidden Design view on the temporary copy, after checking automation security.
It neither requests report preview/printing nor executes the report query or
sets group properties. It closes the design with `acSaveNo`. Every unsuccessful
level is explicitly unavailable; it does not mean the level is absent. This
mode is opt-in because it opens report designs through the installed Access COM
server, and real Access 2003 operation still needs verification.

The manifest hashes the metadata JSON just like other artifacts. The JSON is
also bound to the exact original MDB/ACCDB SHA-256, report name and SaveAsText
bytes. Import the whole export into a fresh native project. Alternatively, for an
existing project, use `-ReportMetadataOnly` instead: report text is included
only as matching evidence, not reimported. LinAccess checks every successful
pair against the existing original bytes and database fingerprint, refuses
conflicts and ambiguous sources. A retry can add previously absent metadata,
fill an empty failed slot or extend a valid receipt by obtaining previously
unavailable active groups while preserving every previous successful read.
Identical evidence and diagnostic-only changes are no-ops;
failed pairs are reported and skipped. A changed SaveAsText export is not a
match, even if it is from the same MDB. LinAccess can
recover missing properties on matching existing BreakLevel records at runtime.
It rejects contradictory, missing, ambiguous or mismatched evidence without
changing the preserved original source. Existing section-link, type, grouping
and pagination bounds still apply; successful recovery alone does not establish
Access output equivalence.

### Targeted retry of wholly unavailable report groups

Keep `Export-LinAccessReportRetry.ps1` and the matching
`Export-LinAccessBridge.ps1` in the same folder. Run in 32-bit Windows
PowerShell on the Access 2003 machine with the existing reviewed test handoff
ZIP and its verified SHA-256. No new full database export is needed:

```powershell
& "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File .\Export-LinAccessReportRetry.ps1 `
    -HandoffZip "C:\Test\LinAccess-Handoff.zip" -ExpectedArchiveHash "<verified SHA256>"
```

The default database directory is `database-002` (override with
`-DatabaseDirectory`). It verifies the whole ZIP and the selected MDB,
selects only original report metadata receipts with no successfully read level,
uses the original Access 11.0 read-only design inspection, and produces a
report-only local ZIP on the Desktop. Matching report source bytes are included
as evidence, and mismatches are diagnostic failures, not replacement content.
No database files or unrelated objects are included; no credentials are
explicitly collected and no Git upload is performed. Review the report sources
before sharing; actual Access 11.0
COM success is still required. A failed retry remains a useful diagnosis and is
not evidence of an absent group.


## Unified Access 2003 test handoff

The standalone `Export-LinAccessHandoff.ps1` presents a multiple-file picker
for explicitly selected test MDBs (include the linked database files, if
available). Run in 32-bit Windows PowerShell with Access 11.0 installed:

```powershell
& "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File .\Export-LinAccessHandoff.ps1
```

The exporter verifies matching MDB and bridge hashes, uses copied databases
with automation macros disabled, and gathers original MDB bytes, the full
Bridge (form/report design, VBA, macro, SQL, query and report group metadata),
read-only DAO table/field/index/relationship and startup inventories, linked
source filenames, and the synthetic Access 11 reference result. Missing
links and unreadable reference/Bridge items remain explicitly recorded.
No database macros, original workflows, external connections or action
queries are executed. This is not a guarantee of all future Access behavior.
The existing helpers are fetched from a fixed revision and SHA-256 checked
before execution.

The verified ZIP is saved on the desktop under LinAccess-Handoff. Only select
synthetic test databases, not personal/production data or credentials. The
MDB can contain hidden data and saved connection information. The script
skips public upload on detected external or credential-bearing connections;
it does not claim to detect every possible credential or personal record.
After reviewing the ZIP and explicitly confirming `PUBLIC TEST ONLY`, Git
uses the existing authenticated Git client to push to the separate
`fixtures/access2003-handoff` branch, preserving existing history and never
force-pushing. No tokens are requested or stored by the script. Archives over
90 MiB are split into ordered 45 MiB parts with SHA-256 manifest; no LFS.
Use `-NoUpload` for local export only. A Git failure leaves the ZIP intact.
`-SelfTest` verifies archive integrity and successive pushes to a disposable
local bare Git repository without Access or a remote network.

### Recover after an Access reference-test crash

The optional Access 11 reference runs in a separate 32-bit process with a
90-second bound. Its failure is recorded as unavailable without losing the
completed database exports. For an already interrupted export, pass the
specific timestamped output folder (or its `payload` directory):

```powershell
& "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File .\Export-LinAccessHandoff.ps1 -ResumeExport "C:\path\to\LinAccess-Handoff\timestamp-id"
```

Recovery does not open Access or rerun the reference. It checks Access 11
inventory, Bridge manifest and raw MDB SHA-256, copies only the verified
manifest objects to a fresh output folder, recalculates missing linked
sources and retains the original interrupted export unchanged. The optional
`-SkipReference` also allows a fresh export without the reference process.
An unavailable reference remains explicitly unavailable; it is not a pass.

### Access 2003: dirty saved row deleted before closing a form

**Do not rerun version 1 (commit 58361b4).** The real Access 11 machine
executed the original form's Open event despite the automation security
property; it displayed error 2450 because the calling form was absent.
The recorded positive control failed at OpenForm (HRESULT 0x800A09C5),
so no dirty/delete/close result exists from that version.

**Version 2 is also suspended for live execution.** The actual Access 11
machine terminated the 32-bit PowerShell process with an unhandled
System.AccessViolationException at the two-argument
`ApplicationClass.NewCurrentDatabase(filepath, FileFormat,...)` call,
before any form or dirty-record test. The original source was not opened.
Changing Windows or Access security settings is not indicated. Do not retry
either pinned live version; the current script accepts `-ValidateOnly`
only. Existing screenshots and console receipts establish no Access behavior
for the deleted dirty record.

The intended version 2 procedure enters **two entirely new
empty Jet 4 databases**, not a copy of the original application. The only
handoff member extracted is the SHA-256-pinned eventless one-textbox design
from the actual Access 11 export. The archive and exact design are checked,
including absence of executable event definitions. A new synthetic local
table supplies its original source name. After LoadFromText (no
CreateControl), the imported design is checked for a module or macros and
rebuilt against the synthetic table. No original MDB, VBA, macros, original
data, startup form, closeout button, print or shutdown action is opened
or executed. Close existing Access windows first.

```powershell
& "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -File .\Test-LinAccessCloseReference.ps1 -HandoffZip "C:\Test\LinAccess-Handoff.zip" -ValidateOnly
```

The positive control seeds a single previously persisted synthetic coin
record, changes its bound control and verifies the unsaved value remains
buffered. It must close successfully and persist the synthetic value before
the second scenario runs. The second repeats this state, deletes exactly that
record through DAO and calls Close with the default object-save argument.
JSON distinguishes a returned Close from an HRESULT, form-loaded/dirty
state and physical row existence. A failed operation is unavailable
evidence, not a successful Access reference measurement. Original event
behavior and full closeout are not measured here. If Access presents a
dialog or fails to finish, stop and report that fact; do not lower security
settings. No automatic upload or database content is returned.
`-ValidateOnly` checks the pinned archive and eventless form design without
starting Access, including on Linux. The actual Access 11 live execution failed before database creation;
only input validation is available until a different automation path is verified.

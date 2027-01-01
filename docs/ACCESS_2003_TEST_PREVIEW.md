# Erste Access-2003-Testvorschau: Kassa auf einer Testkopie

Vorbereitung für eine spätere Testübergabe. Diese Liste ist **keine
Produktionsfreigabe**, kein Nachweis vollständiger Access-2003-Kompatibilität
und keine Aufforderung, die vorhandene Kassa jetzt zu verwenden. Verwende
ausschließlich eine separate Projekt-/MDB-Testkopie. Die Originaldatenbank
wird nicht bearbeitet.

## Auf einer Testkopie sinnvoll zu prüfen

- Barcode-Barverkauf eines Einzel- und eines Packungsartikels: mit den
  unveränderten ursprünglichen Formularen, echten Testartikeln und
  unabhängig nachgerechneten Mengen/Beträgen wurden Journal,
  Rechnungskopf/-detail und Warenkorb geprüft. Die ursprüngliche Anmeldung
  wurde nicht als erfolgreich verifiziert.
- Beleg parken und wieder übernehmen: echte ursprüngliche Schaltflächen,
  neue Belegnummer, getrennte Parkpositionen und kopierte Währungswerte
  wurden überprüft.
- Das ursprüngliche schreibgeschützte Kassenjournal: 59.960 echte
  Datensätze, ausgewähltes Feld, Textsuche mit einem Treffer nach der
  früheren 10.000-Zeilen-Grenze sowie formatierte Betragssuche wurden
  mit unabhängig geprüfter physischer Datensatz-ID verifiziert. Die
  Suche schreibt keine Journalzeilen. Im schreibgeschützten Datenblatt
  markieren Umschalt+Leertaste und Umschalt+Pfeiltasten nach oben/unten
  einen zusammenhängenden Datensatzbereich; Strg+C kopiert die sichtbaren
  Felder der markierten Zeilen als Text mit Feldnamen. Drei Originalzeilen,
  Verkleinern der Auswahl, Rand und Abwahl sind geprüft. Mehrfachänderungen
  und Mehrfachlöschungen sind damit nicht nachgewiesen. Strg+A,
  Strg+Umschalt+Leertaste und `DoCmd.RunCommand acCmdSelectAllRecords`
  markieren das vollständige Originaljournal. Der Text der 59.960 sichtbaren
  Datensätze wurde kopiert und mit der Anzeige verglichen; die Datenbank
  bleibt unverändert.
- Dezimalkomma bei der Preiseingabe: der eingegebene Preis wird korrekt
  als Währungswert berechnet. Das **vollständige Speichern** der Preis-
  oder Mengenänderung ist noch nicht bestätigt.
- Zwischentabellen aus der Originalabfrage: Preis als Currency
  (vier Nachkommastellen), Summe als Double und berechnete Kunden-ID als
  Long sowie ursprüngliche Artikelbezeichnung mit 255 Zeichen Kapazität.
  Das bestätigt nicht den gesamten Zahlungsvorgang.

## Noch nicht zuverlässig – nicht für Buchungen verwenden

- **Rechnung / TB nach fehlgeschlagener Druckausgabe:** Die native
  ursprüngliche Druckroute verweigert derzeit die nicht nachgewiesenen
  alten Drucker-/Papiereinstellungen. Bei einem erneuten Klick auf TB
  wurden im isolierten LinAccess-Test sechs zusätzliche Journalzeilen,
  ein Rechnungsdetail und ein offener Posten geschrieben, bevor der doppelte
  Rechnungskopf mit Fehler 3022 abgewiesen wurde. Eine fehlgeschlagene Druckausgabe ist
  also kein Nachweis einer zurückgerollten Buchung. Nicht erneut buchen,
  um einen Druck zu wiederholen. Einen späteren Nachdruck nur von einem
  bereits vorhandenen Beleg aus prüfen; dabei darf keine Finanzbuchung
  entstehen.
- **Bezahlung eines offenen Postens:** Der native Test erzeugt einen neuen
  Zahlungsbeleg und leert den Warenkorb, lässt aber die alte Rechnung
  offen. Das ist keine erfolgreich abgeschlossene Zahlung.
- **Artikelschnelltasten:** Der Gesamtbetrag kann korrekt aussehen, obwohl
  der physische Einzelpreis 0,00 statt des Artikelpreises beträgt (nicht NULL).
  Der ursprüngliche Schließhandler
  endet im nativen Test vor der Preiszuweisung. Nicht als abgeschlossenen
  Verkauf buchen.
- **Tagesabschluss, ursprüngliche Beleg-/A4-Druckausgabe und Anmeldung:**
  noch nicht vollständig bestätigt. Für einen Teil der Berichte fehlen
  in der übergebenen Quelle Abhängigkeiten oder Access-Referenzdaten;
  eigene Ersatzdaten oder vermutete Ergebnisse sind kein Paritätsnachweis.

Die genannten Fehler wurden ausschließlich in zurückgerollten
Entwicklungs-Testkopien in LinAccess reproduziert. Sie stellen weder eine
Aussage über Bedienfehler noch einen Nachweis des Verhaltens im ursprünglichen
Microsoft Access 2003 dar. Grüne Regressionstests können auch eine bewusst
geprüfte Fehlergrenze bestätigen.

Technische Evidenz und aktuelle Grenzen:
[KASSA_ACCESS2003_BRIDGE_TEST.md](KASSA_ACCESS2003_BRIDGE_TEST.md).

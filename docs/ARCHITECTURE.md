# Architektur

## Ziel

Die Lösung trennt Excel-Verarbeitung, Transport, generische Rohdatenannahme und fachliche Typisierung. Der SQL Server greift niemals auf die Excel-Datei zu.

```mermaid
flowchart TD
    A["Excel ListObject"] --> B["JSON-Serializer"]
    B --> C["Parametrisierte Batches"]
    C --> D["Generisches Staging"]
    D --> E["Fachliche Validierung"]
    E --> F["Typisierte Zieltabelle"]
```

## Komponenten

### Excel-Client

`src/vba/ExcelJsonImport.bas` ist benutzerdefinierter Clientcode. Das Modul:

- akzeptiert ausschließlich eine Excel-Tabelle (`ListObject`);
- liest Überschriften und berechnete Zellwerte;
- lehnt leere oder doppelte Überschriften und Excel-Fehlerwerte ab;
- serialisiert Text, Zahlen, Boolean, Datum/Zeit und leere Zellen nach JSON;
- teilt die Daten in kontrollierte Batches;
- ruft SQL-Prozeduren über spät gebundenes ADO und typisierte Parameter auf;
- startet ausschließlich durch einen expliziten Makroaufruf.

### Generische SQL-Schicht

`ExcelJsonImport.usp_SubmitBatch` ist ein User-defined SQL Server object. Die Prozedur akzeptiert keine Zieltabelle und führt kein dynamisches SQL aus.

Sie verwaltet:

- `ExcelJsonImport.ImportJob`: Import-Metadaten und Status;
- `ExcelJsonImport.ImportBatch`: Batch-Reihenfolge und Payload-Hash;
- `ExcelJsonImport.ImportRow`: eine unveränderte JSON-Zeile je Excel-Datenzeile;
- `ExcelJsonImport.ValidationError`: fachliche Validierungsfehler.

Ein Import durchläuft folgende Zustände:

| Status | Bedeutung |
|---|---|
| `Receiving` | Weitere Batches werden erwartet. |
| `Received` | Alle angekündigten Zeilen wurden vollständig angenommen. |
| `Applied` | Eine fachliche Import-Prozedur hat die Daten übernommen. |
| `ValidationFailed` | Die fachliche Prüfung hat Fehler gefunden. |

### Typisierte SQL-Schicht

`Demo.usp_ApplyOrderLines` zeigt den Vertrag für eine fachliche Import-Prozedur:

1. Vollständigen Import und passendes Profil prüfen.
2. JSON-Eigenschaften als Rohtext auslesen.
3. Pflichtfelder, Längen, Datentypen, Wertebereiche und Schlüssel prüfen.
4. Fehler zeilen- und spaltenbezogen protokollieren.
5. Nur bei fehlerfreiem Import eine transaktionale Übernahme ausführen.
6. Vorhandene Schlüssel aktualisieren und neue Schlüssel einfügen.

Die Demo verwendet bewusst kein `MERGE`. Schlüssel, Spalten und Konvertierungen sind explizit im fachlichen SQL definiert.

## Idempotenz

Der Client übergibt ein serverseitig erzeugtes Import-Token und fortlaufende Batch-Nummern. SQL Server speichert pro Batch:

- erste Excel-Zeilennummer;
- Zeilenanzahl;
- `SHA2_256`-Hash des JSON-Payloads.

Ein identischer, erneut gesendeter Batch wird als Replay erkannt und nicht doppelt eingefügt. Dieselbe Batch-Nummer mit abweichendem Inhalt wird abgelehnt.

## Berechtigungsmodell

Die Datenbankrolle `ExcelJsonImportClient` erhält ausschließlich:

- `EXECUTE` auf die generische Submit- und Status-Prozedur;
- `EXECUTE` auf die Demo-Apply-Prozedur.

Tabellenrechte sind nicht erforderlich. Für ein neues Fachprofil wird nur die zugehörige Apply-Prozedur freigegeben.

## Erweiterungsvertrag

Für eine weitere Zielstruktur:

1. eindeutigen `ProfileCode` festlegen;
2. Zieltabelle anlegen;
3. eine Prozedur mit `@ImportToken`, `@RowsApplied OUTPUT` und `@ValidationErrorCount OUTPUT` implementieren;
4. die erwarteten JSON-Properties explizit validieren und typisieren;
5. mindestens Positiv-, Typfehler-, Pflichtfeld-, Duplikat- und Wiederholungstests ergänzen;
6. dem Client ausschließlich `EXECUTE` auf diese Prozedur gewähren.

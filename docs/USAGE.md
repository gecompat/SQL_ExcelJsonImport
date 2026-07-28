# Nutzung

## Demo-Daten vorbereiten

1. `examples/DemoOrderLines.csv` in Excel öffnen.
2. Den gesamten Datenbereich markieren.
3. Mit `Strg+T` eine Excel-Tabelle erstellen.
4. Prüfen, dass „Tabelle hat Überschriften“ aktiviert ist.
5. Die Datei als `.xlsm` speichern und das VBA-Modul importieren.

Erwartete Spalten:

| Excel-Überschrift | SQL-Typ | Regel |
|---|---|---|
| `OrderNumber` | `nvarchar(30)` | erforderlich |
| `LineNumber` | `int` | erforderlich, größer als 0 |
| `ProductCode` | `nvarchar(30)` | erforderlich |
| `Quantity` | `decimal(18,4)` | erforderlich, größer als 0 |
| `UnitPrice` | `decimal(19,4)` | erforderlich, mindestens 0 |
| `OrderDate` | `date` | erforderlich, ISO-kompatibel |
| `Note` | `nvarchar(250)` | optional |

Die Spaltenreihenfolge ist unerheblich. Die Namen müssen jedoch eindeutig sein und exakt dem Vertrag entsprechen.

## Import ausführen

1. Eine beliebige Zelle innerhalb der Excel-Tabelle markieren.
2. `Alt+F8` öffnen.
3. `ImportDemoOrderLines` auswählen.
4. Zielserver, Datenbank und Zeilenanzahl im Bestätigungsdialog prüfen.
5. Import bewusst bestätigen.

Das Makro:

- verbindet sich mit SQL Server;
- sendet maximal 250 Zeilen je Batch;
- schließt den Import nach dem letzten Batch ab;
- startet die typisierte Demo-Übernahme;
- zeigt Import-Token, angenommene und übernommene Zeilen an.

## Ergebnis prüfen

```sql
SELECT
    OrderNumber,
    LineNumber,
    ProductCode,
    Quantity,
    UnitPrice,
    OrderDate,
    Note,
    ImportedAtUtc
FROM Demo.OrderLine
ORDER BY OrderNumber, LineNumber;
```

Importstatus:

```sql
EXEC ExcelJsonImport.usp_GetImportStatus
    @ImportToken = N'<Token aus dem Excel-Dialog>';
```

Die Status-Prozedur liefert zuerst den Importjob und anschließend vorhandene Validierungsfehler.

## Nur Rohdaten übernehmen

`StageActiveTable` überträgt eine Excel-Tabelle in das generische Staging, ohne eine Zieltabelle zu verändern:

```vba
Call StageActiveTable("MY_PROFILE")
```

Der Rückgabedialog enthält das Import-Token. Eine passende fachliche Prozedur kann die Rohzeilen anschließend aus `ExcelJsonImport.ImportRow` lesen.

## Verhalten bei Wiederholung

Wird derselbe Batch nach einem unklaren Clientfehler erneut gesendet, erkennt SQL Server einen identischen Payload und fügt keine Duplikate ein. Ein neuer vollständiger Makrostart erzeugt hingegen bewusst einen neuen Importjob. Die fachliche Demo-Übernahme aktualisiert vorhandene Kombinationen aus `OrderNumber` und `LineNumber`.

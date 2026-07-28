# Fehlerbehebung

## „Provider cannot be found“

Ursache: `MSOLEDBSQL19` ist auf dem Excel-Client nicht installiert oder die Installation ist beschädigt.

Maßnahme:

1. Microsoft OLE DB Driver 19 for SQL Server aus einer offiziellen Microsoft-Quelle installieren.
2. Excel vollständig schließen und neu starten.
3. Verbindung erneut testen.

Der veraltete Provider `SQLOLEDB` ist kein vorgesehener Fallback.

## Zertifikatsfehler

Bei einer lokalen Lab-Instanz prüfen:

- Server ist tatsächlich `localhost`, `127.0.0.1` oder `::1`;
- `TRUST_LOCAL_SERVER_CERTIFICATE = True`.

Bei entfernten Zielen kein Zertifikats-Override verwenden. Stattdessen ein überprüfbares Zertifikat konfigurieren.

## Login fehlgeschlagen

- Server und Port prüfen, zum Beispiel `127.0.0.1,14332`.
- Datenbanknamen prüfen.
- Bei Windows-Authentifizierung sicherstellen, dass der aktuelle Windows-Login einen Datenbankbenutzer besitzt.
- Bei SQL-Authentifizierung prüfen, ob die beiden prozessbezogenen Umgebungsvariablen im Excel-Prozess vorhanden sind.
- Prüfen, ob der Datenbankbenutzer Mitglied von `ExcelJsonImportClient` ist.

## `OPENJSON` wird nicht gefunden

Kompatibilitätslevel prüfen:

```sql
SELECT compatibility_level
FROM sys.databases
WHERE database_id = DB_ID();
```

Er muss mindestens 130 betragen.

## Keine Excel-Tabelle gefunden

Eine Zelle innerhalb einer mit `Strg+T` erstellten Excel-Tabelle markieren. Ein normaler Zellbereich genügt nicht.

## Leere oder doppelte Überschrift

Jede Spalte benötigt einen eindeutigen, nicht leeren Namen. Groß-/Kleinschreibung allein unterscheidet zwei Überschriften nicht.

## Validierungsfehler

Status und Fehler abrufen:

```sql
EXEC ExcelJsonImport.usp_GetImportStatus
    @ImportToken = N'<Import-Token>';
```

Jeder Fehler enthält Excel-Zeilennummer, Fehlercode, Spaltenname und Beschreibung. Ein Import mit Validierungsfehlern verändert die Demo-Zieltabelle nicht.

## Import bleibt auf `Receiving`

Mindestens ein Batch oder der abschließende Batch fehlt. Ein neuer Makrostart erzeugt einen neuen Import. Unvollständige Jobs können nach Prüfung administrativ gelöscht werden; eine automatische Bereinigung ist nicht enthalten.

# Installation

## 1. Voraussetzungen prüfen

Benötigt werden:

- Microsoft Excel für Windows;
- aktivierbare VBA-Makros;
- Microsoft OLE DB Driver 19 for SQL Server;
- SQL Server 2019, 2022 oder 2025;
- eine Datenbank mit Kompatibilitätslevel mindestens 130.

Kompatibilitätslevel prüfen:

```sql
SELECT
    d.name,
    d.compatibility_level
FROM sys.databases AS d
WHERE d.database_id = DB_ID();
```

Der [Microsoft OLE DB Driver](https://learn.microsoft.com/en-us/sql/connect/oledb/oledb-driver-for-sql-server?view=sql-server-ver17) wird auf dem Excel-Client installiert, nicht im SQL-Server-Container. `OPENJSON` benötigt laut [Microsoft-Dokumentation](https://learn.microsoft.com/en-us/sql/t-sql/functions/openjson-transact-sql?view=sql-server-ver17) mindestens Kompatibilitätslevel 130.

## 2. Demo-Datenbank vorbereiten

Beispiel:

```sql
CREATE DATABASE ExcelJsonImportDemo;
GO
```

In der neuen Datenbank nacheinander ausführen:

```text
src/sql/001_excel_json_import.sql
src/sql/002_demo_order_lines.sql
```

Die Skripte enthalten bewusst kein `USE`, damit das Ziel vor der Ausführung explizit ausgewählt werden muss.

## 3. Clientberechtigung einrichten

### Vorhandener Windows-Login

Die Platzhalter lokal ersetzen:

```sql
CREATE USER [EXAMPLE\ExcelImportUser]
    FOR LOGIN [EXAMPLE\ExcelImportUser];

ALTER ROLE ExcelJsonImportClient
    ADD MEMBER [EXAMPLE\ExcelImportUser];
```

### SQL-Authentifizierung

Login und starkes Passwort ausschließlich lokal anlegen. Das Passwort darf nicht in Skripten, Arbeitsmappen oder im Repository gespeichert werden.

In der Demo-Datenbank anschließend:

```sql
CREATE USER ExcelImportDemo
    FOR LOGIN ExcelImportDemo;

ALTER ROLE ExcelJsonImportClient
    ADD MEMBER ExcelImportDemo;
```

## 4. VBA-Modul importieren

1. Arbeitsmappe als makrofähige Datei (`.xlsm`) speichern.
2. Mit `Alt+F11` den VBA-Editor öffnen.
3. `Datei` → `Datei importieren` auswählen.
4. `src/vba/ExcelJsonImport.bas` importieren.
5. Die Arbeitsmappe nur an einem vertrauenswürdigen Ort speichern und Makros bewusst aktivieren.

Das Modul verwendet Late Binding. Eine manuelle ADO-Referenz unter `Extras` → `Verweise` ist daher nicht erforderlich.

## 5. Verbindung konfigurieren

Nicht geheime Werte im Kopf des VBA-Moduls anpassen:

```vba
Private Const DEFAULT_SERVER As String = "127.0.0.1,14332"
Private Const DEFAULT_DATABASE As String = "ExcelJsonImportDemo"
Private Const USE_WINDOWS_AUTH As Boolean = True
```

Für eine benannte lokale Instanz kann beispielsweise `localhost\SQLEXPRESS` verwendet werden. Für einen veröffentlichten Container-Port wird `127.0.0.1,<Port>` verwendet.

### SQL-Authentifizierung ohne gespeicherte Secrets

Bei `USE_WINDOWS_AUTH = False` liest das Modul:

```text
SQL_EXCEL_IMPORT_USER
SQL_EXCEL_IMPORT_PASSWORD
```

aus der Umgebung des Excel-Prozesses. Die Variablen nur prozessbezogen bereitstellen und nach Gebrauch verwerfen. Sie dürfen nicht persistent, in der Arbeitsmappe oder im Repository gespeichert werden.

## 6. Lokale Zertifikatsausnahme

Die Vorgabe

```vba
Private Const TRUST_LOCAL_SERVER_CERTIFICATE As Boolean = True
```

ist nur für `localhost`, `127.0.0.1` oder `::1` erlaubt. Das Modul verweigert diese Kombination bei einem anderen Servernamen.

Für entfernte Ziele:

1. überprüfbares SQL-Server-Zertifikat konfigurieren;
2. `TRUST_LOCAL_SERVER_CERTIFICATE = False` setzen.

## 7. Installation prüfen

Statischen Repository-Test:

```text
python3 tests/static/validate_repository.py
```

SQL-Integrationstest gegen eine entbehrliche Testdatenbank:

```text
sqlcmd -S <server> -d <database> -E -b -i tests/sql/run_all.sql
```

Der SQL-Test installiert beziehungsweise aktualisiert die Projektobjekte, schreibt ausschließlich synthetische Testdaten und bereinigt seine Testläufe.

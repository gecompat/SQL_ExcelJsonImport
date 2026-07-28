# SQL_ExcelJsonImport

Excel-Daten per VBA + T-SQL Stored Procedure in eine SQL-Server-Tabelle importieren / export Excel data into a SQL Server table using VBA and a T-SQL stored procedure.

---

## Überblick / Overview

| Datei / File | Beschreibung / Description |
|---|---|
| `sql/usp_ImportExcelData.sql` | T-SQL Stored Procedure – nimmt JSON-Daten entgegen und führt einen MERGE (Upsert) in die Zieltabelle durch. |
| `sql/setup_demo_table.sql` | Erstellt eine Beispieltabelle `dbo.Employees` und führt einen Demo-Import durch. |
| `vba/ExcelToSQL.bas` | VBA-Modul – liest das aktive Tabellenblatt, wandelt die Daten in JSON um und ruft die Stored Procedure per ADODB auf. |

---

## Voraussetzungen / Requirements

### SQL Server
- **SQL Server 2016+** (benötigt `OPENJSON` und `JSON_VALUE`)
- Die Stored Procedure muss vor dem ersten Import deployt werden (s. u.)

### Excel / VBA
- Microsoft Excel (beliebige aktuelle Version)
- **Microsoft ActiveX Data Objects** Referenz aktivieren:  
  `Extras → Verweise → "Microsoft ActiveX Data Objects x.x Library"`

---

## Setup

### 1. Stored Procedure deployen

```sql
-- In SQL Server Management Studio (SSMS) ausführen:
USE YourDatabase;
GO
-- Inhalt von sql/usp_ImportExcelData.sql ausführen
```

### 2. Zieltabelle erstellen (optional – Demo)

```sql
-- Inhalt von sql/setup_demo_table.sql ausführen
-- Ersetzt den Platzhalter "YourDatabase" durch den echten Datenbanknamen
```

### 3. VBA-Modul einbinden

1. Excel-Datei öffnen → `Alt + F11` (VBA-Editor)
2. `Datei → Datei importieren…` → `vba/ExcelToSQL.bas` auswählen

---

## Konfiguration / Configuration

Am Anfang von `ExcelToSQL.bas` die Konstanten anpassen:

```vba
Private Const DEF_SERVER   As String = "localhost"     ' SQL-Server-Name oder IP
Private Const DEF_DATABASE As String = "YourDatabase" ' Zieldatenbank
Private Const DEF_TABLE    As String = "Employees"    ' Standard-Zieltabelle

Private Const USE_WINDOWS_AUTH As Boolean = True       ' False → SQL-Login verwenden
Private Const SQL_USER         As String  = ""         ' SQL-Benutzername
Private Const SQL_PASSWORD     As String  = ""         ' SQL-Passwort
```

---

## Verwendung / Usage

### Excel-Tabellenblatt vorbereiten

- **Zeile 1:** Spaltenköpfe (müssen exakt den Spaltennamen der SQL-Tabelle entsprechen)
- **Zeile 2+:** Datensätze

Beispiel:

| ID | Name | Department | HireDate | Salary |
|----|------|------------|----------|--------|
| 1 | Alice Müller | HR | 2020-03-15 | 55000 |
| 2 | Bob Schmidt | Engineering | 2019-07-01 | 72000 |

### Makro aufrufen

```vba
' Aus einem Schaltflächen-Handler oder dem Makro-Dialog:
Call ExportSheetToSQL()

' Mit expliziten Parametern:
Call ExportSheetToSQL("Sheet1", "Employees")
```

Ein Dialogfenster bestätigt die Anzahl der eingefügten / aktualisierten Zeilen.

---

## Funktionsweise / How it works

```
Excel-Tabellenblatt
       │
       ▼ (VBA: BuildJson)
JSON-Array  ──►  EXEC dbo.usp_ImportExcelData @JsonData, @TargetTable
                          │
                          ▼ (T-SQL: OPENJSON + MERGE)
                    SQL-Server-Tabelle
```

1. **VBA** liest Zeile für Zeile, wandelt Werte typsicher in JSON um (Zahlen ohne Anführungszeichen, Datumsangaben als ISO-8601-Strings) und schickt die Daten in Batches (Standard: 500 Zeilen pro Aufruf) an die Stored Procedure.
2. **`usp_ImportExcelData`** ermittelt die Spalten der Zieltabelle dynamisch, parst das JSON mit `OPENJSON` und führt einen `MERGE`-Befehl durch: vorhandene Zeilen werden aktualisiert, neue eingefügt.

---

## Lizenz / License

MIT

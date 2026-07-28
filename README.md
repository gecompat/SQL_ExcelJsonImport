# SQL_ExcelJsonImport

`SQL_ExcelJsonImport` überträgt eine definierte Excel-Tabelle aus Microsoft Excel für Windows als JSON an einen erreichbaren SQL Server. Excel liest die Arbeitsmappe lokal; der SQL Server benötigt weder Zugriff auf die Excel-Datei noch einen Excel-Treiber.

Die Referenzimplementierung enthält:

- ein VBA-Modul für den bewusst ausgelösten Export einer Excel-Tabelle;
- eine parametrisierte Batch-Schnittstelle für SQL Server;
- idempotente Rohdatenübernahme mit Importstatus;
- eine typisierte Demo-Übernahme in eine Zieltabelle;
- synthetische Beispieldaten und SQL-Integrationstests.

```mermaid
flowchart TD
    A["Excel-Tabelle"] --> B["VBA: JSON-Batches"]
    B --> C["ExcelJsonImport.usp_SubmitBatch"]
    C --> D["Rohdaten und Importstatus"]
    D --> E["Typisierte Import-Prozedur"]
    E --> F["SQL-Zieltabelle"]
```

## Voraussetzungen

- Microsoft Excel für Windows mit aktivierten VBA-Makros;
- Microsoft OLE DB Driver 19 for SQL Server (`MSOLEDBSQL19`);
- SQL Server 2019 oder neuer;
- Datenbank-Kompatibilitätslevel 130 oder höher;
- ein lokales oder anderweitig erreichbares SQL-Server-Ziel.

Die Lösung funktioniert unabhängig davon, ob die Instanz nativ, in Docker, in Podman oder durch ein anderes Provisionierungswerkzeug bereitgestellt wurde.

## Schnellstart

1. Eine leere Demo-Datenbank anlegen und darin nacheinander ausführen:

   - [`src/sql/001_excel_json_import.sql`](src/sql/001_excel_json_import.sql)
   - [`src/sql/002_demo_order_lines.sql`](src/sql/002_demo_order_lines.sql)

2. Einen Datenbankbenutzer der Rolle `ExcelJsonImportClient` hinzufügen. Die Installationsanleitung enthält Beispiele für Windows- und SQL-Authentifizierung.

3. [`examples/DemoOrderLines.csv`](examples/DemoOrderLines.csv) in Excel öffnen und den Datenbereich mit `Strg+T` in eine Excel-Tabelle umwandeln.

4. [`src/vba/ExcelJsonImport.bas`](src/vba/ExcelJsonImport.bas) über den VBA-Editor importieren.

5. Im Kopf des VBA-Moduls ausschließlich die nicht geheimen Verbindungswerte anpassen:

   ```vba
   Private Const DEFAULT_SERVER As String = "127.0.0.1,14332"
   Private Const DEFAULT_DATABASE As String = "ExcelJsonImportDemo"
   Private Const USE_WINDOWS_AUTH As Boolean = True
   ```

6. Eine Zelle in der Excel-Tabelle markieren und das Makro `ImportDemoOrderLines` ausführen.

SQL-Zugangsdaten werden nicht in der Arbeitsmappe oder im VBA-Modul gespeichert. Für SQL-Authentifizierung liest das Modul Benutzername und Passwort aus prozessbezogenen Umgebungsvariablen.

## Dokumentation

- [Installation](docs/INSTALLATION.md)
- [Nutzung](docs/USAGE.md)
- [Architektur](docs/ARCHITECTURE.md)
- [Einschränkungen](docs/LIMITATIONS.md)
- [Fehlerbehebung](docs/TROUBLESHOOTING.md)
- [Technische Quellen](docs/SOURCES.md)
- [Mitwirken](CONTRIBUTING.md)
- [Sicherheit](SECURITY.md)

## Sicherheitsmodell

Der Excel-Client darf ausschließlich definierte Stored Procedures ausführen. Er erhält keinen direkten Schreibzugriff auf Rohdaten- oder Zieltabellen. Die generische Schnittstelle akzeptiert keine frei wählbaren SQL-Objektnamen. Fachliche Datentypen und Schlüssel werden in einer eigenen, typisierten Import-Prozedur festgelegt.

`TrustServerCertificate=Yes` ist im VBA-Beispiel nur für eine lokale Lab-Instanz auf Loopback-Adressen vorgesehen. Für andere Ziele muss ein überprüfbares Serverzertifikat verwendet und diese Ausnahme deaktiviert werden.

## Projektstatus

Die enthaltene Demo bildet eine vollständige Referenzstrecke für Auftragspositionen ab. Weitere Zieltabellen benötigen jeweils eine eigene typisierte Import-Prozedur nach demselben Vertrag.

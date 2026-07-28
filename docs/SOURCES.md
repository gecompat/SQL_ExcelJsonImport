# Technische Quellen

Die folgenden Primärquellen stützen die versionsabhängigen Voraussetzungen und Schnittstellen dieser Referenzimplementierung. Abruf- und Prüfdatum: 28. Juli 2026.

- Microsoft (2026): [OPENJSON (Transact-SQL)](https://learn.microsoft.com/en-us/sql/t-sql/functions/openjson-transact-sql?view=sql-server-ver17). Gültig für die verwendete JSON-Tabellenfunktion; `OPENJSON` benötigt Kompatibilitätslevel 130 oder höher.
- Microsoft (2026): [Microsoft OLE DB Driver for SQL Server](https://learn.microsoft.com/en-us/sql/connect/oledb/oledb-driver-for-sql-server?view=sql-server-ver17). Grundlage für die Wahl des aktuellen Providers statt `SQLOLEDB`.
- Microsoft (2026): [Major version differences in MSOLEDBSQL](https://learn.microsoft.com/en-us/sql/connect/oledb/major-version-differences?view=sql-server-ver17). Grundlage für den Provider-Namen `MSOLEDBSQL19`.
- Microsoft (2026): [Using ADO with OLE DB Driver for SQL Server](https://learn.microsoft.com/en-us/sql/connect/oledb/applications/using-ado-with-oledb-driver-for-sql-server?view=sql-server-ver17). Grundlage für ADO und `DataTypeCompatibility=80`.
- Microsoft (2026): [Encryption and certificate validation in OLE DB](https://learn.microsoft.com/en-us/sql/connect/oledb/features/encryption-and-certificate-validation?view=sql-server-ver17). Grundlage für verpflichtende Verschlüsselung und die eng begrenzte lokale Zertifikatsausnahme.
- Microsoft (2021): [ListObject.DataBodyRange property](https://learn.microsoft.com/en-us/office/vba/api/excel.listobject.databodyrange). Grundlage für die Beschränkung auf Datenzeilen einer definierten Excel-Tabelle.
- Microsoft (2022): [Range.Value property](https://learn.microsoft.com/en-us/office/vba/api/excel.range.value) und Microsoft (2021): [Range.Value2 property](https://learn.microsoft.com/en-us/office/vba/api/excel.range.value2). Grundlage für die Zellwert- und Datumsbehandlung.
- Microsoft (2021): [Str function](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/str-function). Grundlage für locale-unabhängige JSON-Zahlen mit Dezimalpunkt.
- Microsoft (2021): [CreateParameter method (ADO)](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/createparameter-method-ado). Grundlage für parametrisierte Stored-Procedure-Aufrufe.
- Microsoft (2026): [HASHBYTES (Transact-SQL)](https://learn.microsoft.com/en-us/sql/t-sql/functions/hashbytes-transact-sql?view=sql-server-ver17). Grundlage für `SHA2_256` zur Batch-Wiederholungserkennung.

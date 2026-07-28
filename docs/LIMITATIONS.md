# Einschränkungen

## Plattform

- Der mitgelieferte Client verwendet Excel VBA, ADO und Microsoft OLE DB Driver 19 und ist daher für Excel unter Windows vorgesehen.
- Excel für macOS und Excel im Browser werden nicht unterstützt.
- Der SQL Server kann nativ oder containerisiert laufen, muss aber vom Excel-Client erreichbar sein.

## Datenquelle

- Importiert wird genau eine Excel-Tabelle (`ListObject`), nicht der gesamte verwendete Bereich eines Registerblatts.
- Eine Tabelle ohne Datenzeilen wird nicht übertragen.
- Leere und doppelte Überschriften werden abgelehnt.
- Excel-Fehlerwerte wie `#NV` oder `#DIV/0!` brechen den Export vor dem Schreiben des betroffenen Batches ab.
- Formeln werden als aktuell berechneter Zellwert übertragen, nicht als Formeltext.

## Datentypen

- Excel besitzt kein relationales Schema. Die endgültige Typprüfung erfolgt deshalb in SQL Server.
- Als Datum erkannte Excel-Werte werden im ISO-Format übertragen. Sonstige numerische Excel-Werte bleiben Zahlen.
- Sehr große Ganzzahlen können bereits durch Excels Gleitkomma-Darstellung an Genauigkeit verlieren.
- Formatierung, Zellfarben, Kommentare, verbundene Zellen und Diagramme werden nicht übertragen.

## Umfang

- Ein VBA-Batch enthält standardmäßig höchstens 250 Zeilen.
- Die SQL-Schnittstelle akzeptiert höchstens 1.000 Zeilen und 16 MiB UTF-16-Payload pro Batch.
- Die Referenzimplementierung ist für interaktive lokale Importe gedacht. Für sehr große Datenmengen ist ein lokaler .NET-Client mit `SqlBulkCopy` die wichtigste Alternative.

## Fachliche Ziele

- Die generische Staging-Schicht errät keine Zieltabelle, Datentypen oder Schlüssel.
- Die Demo unterstützt das Profil `DEMO_ORDER_LINES`.
- Jede weitere Zieltabelle benötigt eine eigene typisierte Import-Prozedur und Tests.

## Betrieb

- Ein abgebrochener Import kann im Status `Receiving` verbleiben. Eine automatische Aufbewahrungs- oder Löschroutine ist noch nicht enthalten.
- Passwortgeschützte Arbeitsmappen sind nutzbar, solange Excel sie geöffnet hat; das Projekt verarbeitet keine Arbeitsmappendatei direkt.
- Gleichzeitige Imports werden getrennt geführt. Gleichzeitige Übernahmen auf denselben fachlichen Schlüssel werden durch die Zielschlüssel abgesichert, ersetzen aber keine fachliche Konfliktstrategie.

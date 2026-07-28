# Mitwirken

## Geltungsbereich

Änderungen sollen klein, fachlich abgegrenzt und nachvollziehbar sein. Vor Beginn sind der aktuelle `main`, offene Branches und Pull Requests sowie bereits vorhandene Implementierungen zu prüfen.

## Datenschutz

Es dürfen nur synthetische, öffentliche Hersteller- oder ausdrücklich freigegebene Demo-Daten eingecheckt werden. Personenbezogene Daten, interne Unternehmensinformationen, Produktionsdaten, Secrets, reale Connection Strings, Logs und Screenshots sind ausgeschlossen.

Vor jedem Commit ist der vollständige Diff auf folgende Inhalte zu prüfen:

- Personen- oder Unternehmensbezug;
- Secrets und Zugangsdaten;
- interne Infrastruktur;
- Produktions-, Diagnose- oder Monitoringdaten.

Bei Unsicherheit wird nicht geschrieben oder veröffentlicht, bis eine ausdrückliche Freigabe vorliegt.

## Technische Aussagen

Neue und versionsabhängige Aussagen benötigen Primärquellen. Zuerst wird der Claim mit Gültigkeitsbereich, Versionsstatus, Prüfdatum, Abweichungen und offenen Fragen in der internen Research-Schicht aktualisiert. Erst danach wird öffentliche Dokumentation daraus abgeleitet.

## Implementierung

- Öffentliche Dokumentation ist Deutsch; technische Namen und Codebezeichner bleiben Englisch.
- Die generische Import-Schnittstelle darf keine ungeprüften SQL-Objektnamen aus dem Client ausführen.
- Neue Datenformen erhalten eine eigene typisierte Import-Prozedur und Integrationstests.
- Zugangsdaten dürfen weder im VBA-Modul noch in Beispielarbeitsmappen gespeichert werden.
- Änderungen müssen auf SQL Server 2019, 2022 und 2025 ausgerichtet bleiben, sofern keine bewusst dokumentierte Einschränkung beschlossen wird.

## Tests

Mindestens ausführen:

```text
python3 tests/static/validate_repository.py
```

Mit einer verfügbaren SQL-Server-Testdatenbank zusätzlich:

```text
sqlcmd -S <server> -d <database> -E -b -i tests/sql/run_all.sql
```

Für SQL-Authentifizierung werden Zugangsdaten ausschließlich lokal und außerhalb des Repositorys bereitgestellt.

## Commits

Commit Messages sind kurz, eindeutig und fachlich korrekt. Wird die Message vollständig oder überwiegend von einer KI erstellt, beginnt sie mit dem tatsächlichen KI-Namen, zum Beispiel:

```text
Codex: Add idempotent JSON batch import
```

Menschliche Commit Messages benötigen kein KI-Präfix.

## Pull Requests

Ein Pull Request behandelt genau einen fachlichen Zweck. Vor dem Merge werden vollständiger Diff, Tests, Dokumentation, Grenzen, Datenschutz, Secrets und Auswirkungen auf konsumierende Komponenten geprüft. Nach dem Merge wird der Branch gelöscht, sofern er nicht ausdrücklich weiter benötigt wird.

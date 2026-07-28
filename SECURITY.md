# Sicherheit

## Unterstützter Bereich

Sicherheitskorrekturen beziehen sich auf den aktuellen Stand von `main`. Für ältere Stände besteht keine zugesicherte Wartung.

## Schwachstellen melden

Sicherheitsrelevante Funde dürfen keine Secrets, Produktionsdaten oder personenbezogenen Informationen in einem öffentlichen Issue enthalten. Verwende nach Möglichkeit einen privaten GitHub Security Advisory des Repositorys. Falls das nicht möglich ist, veröffentliche nur eine abstrahierte Beschreibung ohne schutzwürdige Daten.

## Zugangsdaten

- Keine Passwörter, Tokens oder vollständigen Connection Strings einchecken.
- SQL-Authentifizierungsdaten nur prozessbezogen und außerhalb der Arbeitsmappe bereitstellen.
- Dem Excel-Client nur die Datenbankrolle `ExcelJsonImportClient` zuweisen.
- Keine direkten Schreibrechte auf Staging- oder Zieltabellen erteilen.

## Transportverschlüsselung

Das VBA-Beispiel verwendet verschlüsselte Verbindungen. Das Vertrauen in ein nicht überprüfbares Serverzertifikat ist ausschließlich für eine lokale Lab-Instanz auf `localhost` oder `127.0.0.1` vorgesehen. Für andere Ziele muss `TrustServerCertificate` deaktiviert und ein überprüfbares Zertifikat verwendet werden.

## Makros

Makros dürfen nur aus vertrauenswürdiger Quelle importiert und bewusst ausgeführt werden. Eine normale Excel-Zellfunktion ist kein zulässiger Auslöser für Datenbankänderungen.

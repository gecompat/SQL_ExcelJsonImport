# Verbindliche Repository-Regeln

Diese Datei gilt für das gesamte Repository. Untergeordnete `AGENTS.md` dürfen die Regeln nur für ihren Bereich präzisieren, nicht abschwächen.

## 1. Datenschutz und Vertraulichkeit

In Repository, Dokumentation, Quellcode, Beispielen, Tests, Commit Messages, Pull Requests, Issues und sonstigen Projektartefakten dürfen keine personenbezogenen Daten, vertraulichen Unternehmensdaten oder sonstigen schutzwürdigen Informationen gespeichert oder veröffentlicht werden.

Im Zweifel gilt: Nicht übernehmen.

### Personenbezogene Daten

Nicht übernommen werden dürfen insbesondere:

- Namen realer Personen;
- Benutzernamen, E-Mail-Adressen und Telefonnummern;
- Wohnadressen und Geburtsdaten;
- Kunden-, Personal-, Ausweis- und Sozialversicherungsnummern;
- IP-Adressen mit Personenbezug und Gerätekennungen;
- biometrische Daten, Fotos realer Personen und sonstige personenbezogene Informationen.

Eine Ausnahme ist nur zulässig, wenn die Information ausdrücklich öffentlich, rechtlich unproblematisch und für das Projekt zwingend erforderlich ist.

### Unternehmensdaten

Nicht übernommen werden dürfen insbesondere:

- interne Firmen-, Kunden- und Lieferantennamen oder -listen;
- Organisationsstrukturen, interne Dokumente und Vertragsunterlagen;
- Preislisten, Kalkulationen und interne Architekturdiagramme;
- interne Netzwerke, DNS-Namen, Hostnamen, Server- und Datenbanknamen;
- reale Domänen, interne URLs und API-Endpunkte;
- interne Dateipfade, Laufwerksstrukturen und Screenshots.

### Geheimnisse

Nicht übernommen werden dürfen insbesondere:

- Passwörter, Tokens und API-Keys;
- Zertifikate und private Schlüssel;
- Connection Strings mit Secrets;
- Session-Tokens, Cookies, SSH- und OAuth-Zugangsdaten;
- sonstige Zugriffsdaten.

Auch scheinbar ungültige oder alte Secrets sind verboten.

### Produktionsdaten

Nicht übernommen werden dürfen insbesondere:

- Produktionsdatenbanken, Backups und Dumps;
- Speicherabbilder, reale Logs, Traces und Diagnosedaten;
- Telemetrie- und Monitoringdaten;
- SQL-Ausführungspläne aus Produktivsystemen.

### Zulässige Testdaten

Zulässig sind ausschließlich eindeutig erkennbare:

- synthetische oder selbst erzeugte Testdaten;
- öffentlich verfügbare Beispieldaten;
- vom Hersteller bereitgestellte Beispieldaten;
- ausdrücklich freigegebene Demo-Daten.

Beispiele verwenden generische Werte wie `Contoso`, `Fabrikam`, `AdventureWorks`, `WideWorldImporters`, `example.com`, `localhost` oder `127.0.0.1`.

### Prüfung vor Änderungen

Vor jedem Schreiben, Commit, Pull Request und jeder Dokumentationsänderung ist zu prüfen:

1. Enthält die Änderung personenbezogene Daten?
2. Enthält sie Unternehmensdaten?
3. Enthält sie Secrets?
4. Enthält sie interne Infrastrukturinformationen?
5. Enthält sie Produktionsdaten?

Bei einem positiven oder unklaren Ergebnis ist die Verarbeitung vor dem Schreiben oder Committen zu unterbrechen. Die Daten müssen entfernt, anonymisiert oder ausdrücklich freigegeben werden. Datenschutz und Vertraulichkeit haben Vorrang vor Vollständigkeit und Komfort.

## 2. Dokumentationsgrenzen

Öffentliche Anwenderdokumentation beschreibt ausschließlich Zweck, Funktionen, Architektur, Installation, Nutzung, Betrieb, Einschränkungen, Fehlerbehebung und fachlich relevante Quellen.

Sie enthält keine Angaben zu:

- erzeugender KI oder Chat-Herkunft;
- internen Prompts;
- Research- und Authoring-Abläufen;
- temporären Arbeitsständen.

Prompt-Historien, Research-Notizen, Roadmaps, Agentenrollen, Authoring-Entscheidungen, Chat-Exporte und interne Qualitätsprüfungen gehören ausschließlich in `AI_Metadata/` oder einen anderen ausdrücklich internen Bereich. Die Root-README darf interne Arbeitsartefakte nicht verlinken.

## 3. Evidence-first

Neue oder versionsabhängige technische Aussagen benötigen geeignete Primärquellen. Repository-Texte, historische Entwürfe, wiederholte Behauptungen und Modellwissen sind kein eigenständiger Nachweis.

Vor einer abgeleiteten Dokumentationsänderung ist die kanonische Research-Datei unter `AI_Metadata/Research/` zu aktualisieren. Mindestens festzuhalten sind:

- Claim;
- Quelle;
- Gültigkeitsbereich;
- Produkt- oder Versionsstatus;
- Prüfdatum;
- bekannte Abweichungen und Quellenkonflikte;
- offene Fragen.

Abgeleitete Sprachfassungen dürfen keine zusätzlichen technischen Fakten enthalten. Allgemeine Produktfakten sind von empirischen Umgebungsbeobachtungen zu trennen. Volatile, Preview-, Beta-, Deprecated- oder ungeklärte Themen werden als Watchlist oder offener Prüfpunkt geführt.

## 4. Sprachstil

Öffentliche Dokumentation wird auf Deutsch verfasst. Etablierte technische Begriffe, Produktnamen, SQL-Schlüsselwörter, API-Namen, Objektbezeichner und Dateinamen bleiben Englisch. Ein Dokument verwendet keine unnötige Mischsprache. Quellcodebezeichner und Quellcodekommentare werden konsistent auf Englisch geführt.

## 5. KI-generierte Commit Messages

Jede vollständig oder überwiegend von einer KI erstellte Commit Message beginnt mit dem Namen der tatsächlich verwendeten KI:

```text
ChatGPT: Add Docker smoke test
Codex: Fix provider detection
Gemini: Update documentation
Claude: Refactor runtime provider
Genie: Improve validation
```

Das Präfix ergänzt bestehende Commit-Regeln und ersetzt sie nicht. Menschlich erstellte Commits benötigen kein KI-Präfix.

Schreibt die KI den Commit direkt, ist kein zusätzlicher kopierbarer Commit-Text erforderlich. Ohne direkten Repositoryzugriff muss zusätzlich eine separat kopierbare, einzeilige Commit Message ausgegeben werden. Die Regel gilt unabhängig vom verwendeten Versionsverwaltungssystem.

## 6. Branch- und Pull-Request-Hygiene

Vor einer Änderung sind `main`, offene Branches, offene Pull Requests, vorhandene Implementierungen und parallele Arbeiten mit überschneidendem Scope zu prüfen.

Ein Branch und ein Pull Request behandeln jeweils einen klar abgegrenzten fachlichen Zweck. Unabhängige Änderungen werden nicht vermischt.

Vor einem Merge sind mindestens zu prüfen:

- vollständiger Branch-Diff;
- fachliche Korrektheit;
- Tests;
- Dokumentationskonsistenz;
- bekannte Grenzen;
- Datenschutz und Secrets;
- Auswirkungen auf konsumierende Komponenten.

Nach erfolgreichem Merge wird der Arbeitsbranch gelöscht, sofern er nicht ausdrücklich weiter benötigt wird. Vollständig übernommene, veraltete oder verworfene Branches werden kontrolliert entfernt. Ziel ist ein nachvollziehbarer `main` ohne unnötige Altbranches.

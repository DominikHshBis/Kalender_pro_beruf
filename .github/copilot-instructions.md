
# Repository-Anweisungen

## Projektübersicht
- Dies ist eine Python-3.11-Anwendung zur automatisierten Monatsabrechnung von Kalenderterminen.
- Der Startpunkt ist `app/app.py`; dort werden Konfiguration, Google Calendar, Kalenderanalyse, Excel-Berichte und FastBill verkettet.
- Die Anwendung läuft lokal mit `python app/app.py` beziehungsweise als Docker-Container über `Dockerfile` und `compose.yaml`.
- Die Hauptsprache für Benutzertexte und bestehende Domainbegriffe ist Deutsch.

## Architektur und Datenfluss
- `app/app.py` ist der Composition Root: Abhängigkeiten aus Konfiguration und Infrastruktur werden hier zusammengesetzt.
- `app/configuration.py` lädt Umgebungsvariablen, `.env`, JSON-Konfiguration und Credential-JSON in ein unveränderliches `AppConfig`.
- `app/google_calendar.py` kapselt Google-Calendar-API und Zeitzonenlogik. Kalenderabfragen finden in der Zeitzone `Europe/Berlin` statt.
- `app/calendar_analysis.py` enthält die kalenderbezogene Fachlogik: Tag-Erkennung (`#Pro`, `#Vor`) und Berechnung von Vorbereitung-/Unterrichtsstunden.
- `app/excel_reports.py` orchestriert das Befüllen und Speichern der Excel-Berichte.
- `app/Excel_eintrag.py` enthält niedrige Excel-Zelloperationen für die openpyxl-Arbeitsblätter.
- `app/invoice_service.py` verwaltet die FastBill-Abrechnung und die lokal gespeicherte letzte Rechnungs-ID.
- `app/Invoice_creater.py` ist der HTTP-/FastBill-Client. Fachlogik gehört nicht in diesen Client.
- `config/` enthält Konfiguration und Zugriffsdaten. `Input_data/` enthält Excel-Vorlagen und `output/` enthält erzeugte Berichte.

## Änderungsregeln
- Änderungen klein, isoliert und fachlich begründet halten.
- Bestehende Modulgrenzen respektieren: Fachlogik in `calendar_analysis` oder `invoice_service`, Infrastruktur in den jeweiligen API-/Datei-Clients.
- Keine Geschäftslogik in `app/app.py` ergänzen; die Datei dient als Zusammensetzung und Ablaufsteuerung.
- Vor einer neuen Abstraktion bestehende Implementierungen prüfen und keine bestehende Funktionalität duplizieren.
- Keine kreisabhängigen Imports oder neue Architekturschicht ohne nachvollziehbaren Grund einführen.
- Abhängigkeiten in `requirements.txt` belassen und nur bei echter Notwendigkeit ergänzen.
- Öffentliche Funktionssignaturen, dataclass-Felder und Rückgabewerte nur mit Anpassung aller Aufrufer und Tests ändern.
- Type-Hints für neue und geänderte Funktionen verwenden.
- Kalenderdaten stabil als rohe Google-API-Dictionaries bis zur Analyse behandeln; UTC- und Berliner-Zeitgrenzen nicht versehentlich vermischen.
- Datumsausgaben und -formate nicht global vereinheitlichen; vorhandene Formate wie `dd.mm.yyyy`, ISO-Zeit und Google-API-Zeit bleiben kontextabhängig.
- Credential-, Token- oder Schlüsselwerte niemals in Logs, Tests, Diffs oder Beispielausgaben aufnehmen. Keine Secrets ergänzen oder bestehende Secret-Dateien verändern.
- Keine destruktiven Git- oder Dateivorgänge ausführen. Commits, Pushes oder Merges nur nach ausdrücklicher Freigabe.

## Konfiguration und Laufzeit
- Die Umgebungsnamen `CONFIG_PATH`, `CALENDAR_ID`, `SCOPES`, `CREDENTIALS`, `FAST_BILL_CREDENTIALS`, `EXCEL_LOAD_PATH`, `EXCEL_LOAD_PATH_HO` und optional `OUTPUT_DIR` berücksichtigen.
- `CREDENTIALS` und `FAST_BILL_CREDENTIALS` werden aus JSON-Umgebungswerten geparst.
- Standardmäßig keine echten Umgebungswerte oder Credentials für Tests verwenden.
- Pfade relativ zum Container-Arbeitspfad `/app` verstehen: `Dockerfile` kopiert den Inhalt von `app/` nach `/app`.
- Bei Änderungen an Volumes, Arbeitsverzeichnis oder Environment-Variablen `compose.yaml`, `compose_rpod.yaml`, `Dockerfile` und `.env` gemeinsam prüfen.

## Excel und FastBill
- Excel-Ausgaben ausschließlich mit den offenenpyxl-Wirkpfaden in `excel_reports.py` und `Excel_eintrag.py` erzeugen; keine Vorlage oder Datei aus `Input_data/` in-place überschreiben.
- Bei Änderungen an Berichtszellen oder Ausgabedateien die tatsächlichen Vorlagennamen und die Verbraucher in `Input_data/` prüfen.
- Schnell: Keine Netzwerkanfragen in Unit-Tests ausführen. FastBill- und Google-API-Aufrufe mocken oder kapseln.
- FastBill-Antworten und HTTP-Fehler prüfbar behandeln; Erfolgsannahmen nicht aus dem bloßen Aufruf ableiten.

## Tests und Validierung
- Bestehende Tests unter `tests/` verwenden und für geändertes Verhalten fokussierte Regressionstests ergänzen.
- Für Testausführungen bevorzugt `python -m unittest discover -s tests -p 'test_*.py'` verwenden.
- Zusätzlich können `pytest -q` oder `ruff check app tests` verwendet werden, sofern die Tools installiert sind.
- Netzauthentizität, echte Rechnungen oder echte Kalenderänderungen niemals durch Tests auslösen.
- Nach Änderungen den relevanten Testbefehl ausführen und das tatsächliche Ergebnis berichten. Keine Erfolgsmeldung ohne abgeschlossene erfolgreiche Ausführung.
- Vor Abschluss den Git-Diff auf unbeabsichtigte Änderungen und Secret-Dateien prüfen.

## Arbeitsablauf
- Vor einer Änderung betroffene Datei(en), Importe, Aufrufer und Tests lesen.
- Implementierung schrittweise durchführen und bestehendes Verhalten erhalten.
- Substanzielle Änderungen kurz begründen, dann inkrementell umsetzen.
- Nach der Änderung relevante Tests und Format-/Lint-Prüfungen ausführen.
- Am Ende geänderte Dateien, Validierungsbefehle, Ergebnisse und offene Einschränkungen klar nennen.

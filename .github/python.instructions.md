
---
applyTo: "app/**/*.py,tests/**/*.py"
---

# Python-Anweisungen

- Die Python-Version ist 3.11; nur verfügbare Standardbibliothek-Features und bereits deklarierte Abhängigkeiten verwenden.
- Bestehende Modulstruktur unter `app/` respektieren. Neue Dateien nur hinzufügen, wenn eine klare Modulgrenze entsteht.
- Neue und geänderte Funktionen mit präzisen Typannotationen versehen; bei Dictionaries nur bewusstes Datenformat annehmen.
- Berechnungen in benannte Hilfsfunktionen auslagern. Berechnungsergebnisse nicht direkt in Funktionsaufrufen oder Zuweisungen berechnen; zuerst eine sprechende Variable oder das benannte Ergebnis einer Hilfsfunktion verwenden.
- Bedingungen in `if`-Anweisungen zuerst einer sprechend benannten Boolean-Variable zuweisen und im `if` diese Variable prüfen. Auch zusammengesetzte Bedingungen so benennen, dass Zweck und beteiligte Fälle erkennbar sind, statt sie direkt oder mit nichtssagenden Namen wie `a`, `b` oder `c` in `if` zu schreiben. Beispiel:
	```python
	database_loaded_from_primary_source_or_fallback = primary_source_loaded and database_available or fallback_enabled

	if database_loaded_from_primary_source_or_fallback:
			...
	```
- Dataclasses oder explizite Return-Objekte bevorzugen, wenn bereits strukturierte Ergebnisdaten bestehen.
- Abhängigkeiten über Konstruktor oder Parameter injizieren, wo externe API-, Datei- oder Uhrzeitverhalten davon profitiert.
- Funktionen klein und testbar halten. Keine wiederholten Google-/FastBill-/Excel-Operationen in Fachlogik einbauen.
- Die zyklomatische Komplexität jeder Funktion darf höchstens 2 betragen. Verzweigungen und Schleifen innerhalb einer Funktion sind daher zu vermeiden; den Ablauf so strukturieren, dass keine Funktion die Grenze überschreitet.
- Keine Lambda-Ausdrücke verwenden. Lambda-Ausdrücke sind schwerer zu lesen und zu debuggen; benannte Funktionen oder klassische Schleifen verwenden.
- Keine Comprehensions, Generator-Ausdrücke, `map()`, `filter()` oder andere verkürzte Schleifenformen verwenden, wenn normale `for`-Schleifen die Absicht klarer und lesbarer ausdrücken.
- Keine `from error`-Verkettung bei bewusst behandelten Fehlern verwenden. Beim Umwandeln eines erwarteten Fehlers in einen aussagekräftigen `ValueError` oder `RuntimeError` direkt `raise RuntimeError(...)` schreiben, ohne die interne Ausnahme erneut in der Meldung zu verketten.
- Bestehende Fehlerbehandlung nicht still umleiten: Fehler sichtbar propagieren oder mit repositorytypischer Meldung behandeln.
- Für JSON-Konfiguration, Umgebungswerte und API-Daten Eingaben validieren und klar benannte `ValueError`/`RuntimeError` verwenden.
- Datumswerte mit `datetime`, `ZoneInfo` und `dateutil` konsistent behandeln. Vor Änderung prüfen, ob ein Wert `dd.mm.yyyy`, ISO oder Googles `dateTime`/`date`-Format ist.
- Ruff verwenden, wenn installiert: `ruff check app tests` und `ruff format --check app tests`.
- Tests mit den vorhandenen `unittest`-Klassen oder `pytest` ergänzen. Tests deterministisch halten und Uhrzeit sowie externe Services kontrollieren.
- Keine echten Credential-Werte in Tests oder Fixtures ablegen.

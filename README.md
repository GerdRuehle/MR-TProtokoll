# MRUT-Protokoll-Generator

Erzeugt aus einer einfach ausfüllbaren Markdown-Datei ein fertiges
Meeting-Protokoll als `.odt` (öffnet direkt in **LibreOffice Writer**;
über *Datei → Speichern unter* auch als `.docx` möglich). Es wird nur die
Python-Standardbibliothek benötigt – keine Installation nötig.

## Workflow (zweimal im Monat)

```bash
# 1. Neue Erfassungsdatei aus der Vorlage anlegen
cp vorlage.md protokolle/2026-12-10.md

# 2. Datei im Editor ausfüllen (siehe vorlage.md)
#    - Datum/Modus in der ersten Zeile (# ...)
#    - Protokoll-Datum, Protokollant, Teams-Ablage
#    - Teilnehmer: anwesend -> [x], sonst [ ]
#    - ToDos: eine Zeile pro ToDo
#    - Nächste Termine + Beiträge unter den Tops

# 3. Protokoll generieren
python3 protokoll.py protokolle/2026-12-10.md
#    -> protokolle/Protokoll_2026-12-10.odt
```

Alle `.md`-Dateien eines Ordners auf einmal:

```bash
python3 protokoll.py protokolle/
```

Optionen:

```bash
python3 protokoll.py eingabe.md -o mein_protokoll.odt   # eigener Dateiname
python3 protokoll.py eingabe.md --format fodt           # Flat-ODF statt .odt
python3 protokoll.py eingabe.md --format both           # .odt und .fodt
```

## Aufbau der Erfassungsdatei

| Abschnitt | Bedeutung |
| --- | --- |
| `# 19.11.2026 – Online` | Meeting-Datum + Modus; daraus wird die Überschrift `#MitRat&Tat Protokoll …` (Seitenkopf auf jeder Seite) und der Dateiname |
| `- Protokoll-Datum:` / `- Protokollant:` / `- Teams-Ablage:` | Kopfdaten |
| `## Teilnehmer` | `- [x] Name (Nr)` = anwesend (X in der Tabelle), `- [ ] Name (Nr)` = nicht anwesend; zusätzliche freie Zeilen landen als Anmerkung unter der Tabelle |
| `## ToDos` | `- Vom \| Was \| Wer \| Termin` (Termin may leer bleiben) |
| `## Nächste Termine` | `- Schlüssel: Wert` und/oder Fließtext |
| `## Top 1: …` usw. | `keine Punkte` oder Beiträge: `### Thema` (fett als Aufzählungspunkt), danach Fließtext, `- Stichpunkte`; `**fett**` und `*kursiv*` sind möglich |

Ein vollständiges Beispiel (aus dem Protokoll vom 19.11.2026) liegt in
`beispiele/2026-11-19.md` – damit kann man sofort testen:

```bash
python3 protokoll.py beispiele/2026-11-19.md --format both
python3 test_protokoll.py
```

## Dateien

- `protokoll.py` – Generator (Markdown → ODF)
- `vorlage.md` – Vorlage für jedes neue Meeting
- `beispiele/2026-11-19.md` – Beispiel-Erfassungsdatei
- `test_protokoll.py` – Smoke-Test der Generierung

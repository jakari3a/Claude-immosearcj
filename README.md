# Tilgungsrechner

Tilgungsrechner für Annuitätendarlehen als einzelne HTML-Datei, ohne Installation.
`tilgungsrechner.html` im Browser öffnen.

- Eingaben: Darlehenssumme, Sollzins, monatliche Rate, Monat der ersten Rate, Zinsbindung, vertragliches Sondertilgungsrecht
- Sondertilgungen einmalig oder jährlich wiederkehrend („von Jahr … bis Jahr“), mit frei wählbarem Monat
- Ergebnisse: Restlaufzeit ab heute, Restschuld heute und am Ende der Zinsbindung, Gesamtlaufzeit, anfängliche Tilgung,
  Zinsen gesamt bzw. noch offen, Zinsersparnis und Laufzeitverkürzung durch Sondertilgungen
- Diagramm der Restschuld mit und ohne Sondertilgungen, Tilgungsplan nach Jahren und Monaten, CSV-Export (Zwischenablage)

## Excel-Version

`Tilgungsrechner.xlsx` enthält denselben Rechner mit echten Excel-Formeln:

- **Rechner**: gelbe Felder ausfüllen (Darlehen, Zins, Rate, erste Rate, Zinsbindung, Sondertilgungslimit, Stichtag)
  und bis zu 20 Sondertilgungen (einmalig oder mit „bis Jahr“ jährlich). Rechts stehen alle Ergebnisse und der Vergleich ohne Sondertilgungen.
- **Tilgungsplan**: 600 Monate (50 Jahre), mit und ohne Sondertilgungen
- **Jahresübersicht**: Summen pro Jahr, Markierung von Jahren über dem Sondertilgungslimit, Diagramm der Restschuld

Neu erzeugen lässt sich die Datei mit `python3 erstelle_tilgungsrechner_excel.py Tilgungsrechner.xlsx` (benötigt `openpyxl`).

# Kalkulationsgrundlage – Kalkulations-Cockpit (Version 2)

Unsere Standard-Kalkulation für Buy & Hold. In der Datei **rechnet alles über Formeln**: Steuer, Verlauf über 30 Jahre, Verkauf, Analyse und sogar die Nachricht an den Verkäufer.

**Vorlage:** `Kalkulations_Cockpit_Vorlage.xlsx` – für ein neues Objekt kopieren und nur die hellblauen Felder ausfüllen.
Erzeugt wird sie mit `_Werkzeuge/kalkulations_cockpit.py` (die Werte je Objekt kommen aus einer JSON-Datei).

| Reiter | Inhalt |
|---|---|
| **Übersicht** | Ampel-Urteil (gut / mit Vorsicht / Finger weg) · 8 Kennzahl-Kacheln · Stellschrauben (Kaufpreis, Miete, Eigenkapital, Zins, Tilgung, Haltedauer, **am Ende verkaufen? Ja/Nein**) · Cashflow im 1. Jahr · die 4 wichtigsten Punkte aus der Analyse · 2 Diagramme. Passt auf eine A4-Seite. |
| Eingaben | alle weiteren Annahmen in 9 Abschnitten, je ein Wert, mit sichtbarem Hinweis bzw. Quelle |
| Berechnung | alle Zwischenergebnisse zum Nachvollziehen (Hilfswerte eingeklappt) |
| Jahr für Jahr | 30 Jahre: Miete, Kosten, beide Darlehen, Steuer, Cashflow, Wert, Gewinn bei Verkauf; das Verkaufsjahr ist markiert |
| Verkauf | vom Verkaufswert bis zum Gewinn, Vergleich 5–30 Jahre |
| **Analyse** | 18 automatische Prüfpunkte mit Ampel und Erklärung · Einschätzung zum Objekt (Fazit, Chancen, Probleme) · 16 typische Fallen mit Schutz · Verhandlungstipps |
| **Nachricht** | freundliche, fertige Nachricht an Verkäufer oder Makler; die Fragen passen sich dem Objekt an (vermietet, Baujahr, Sonderumlage, Ferienanlage) |
| Checkliste | 15 Unterlagen mit Status-Auswahl und Fortschritt |
| Bankgespräch | druckfertige Übersicht für die Bank |
| Textbausteine | Texte der Nachricht – frei änderbar |
| Einstellungen | Grenzen für Ampel und Prüfpunkte |

Bedienung: Hellblau = Eingabe, grau = Wert kommt von der Übersicht. Kein Blattschutz – alle Zellen und Formeln sind änderbar. Jeder Reiter ist fürs Drucken eingerichtet (eine Seite breit).

Rechenlogik: Steuer auf den Verkaufsgewinn bis 10 Jahre, schrittweise Mieterhöhung bis zur ortsüblichen Miete (Kappungsgrenze), Prüfung der 15-%-Grenze (Sonderumlagen zählen mit), Anschlusszins nach der Zinsbindung, Zinsänderungsrisiko, Grunderwerbsteuer Niedersachsen 5 %.

**Verkaufen oder behalten:** Mit „Am Ende verkaufen? = Nein“ bleibt die Wohnung im Bestand. Dann fallen Makler und Verkaufssteuer weg, und als Ergebnis zählt dein Eigenkapital in der Wohnung (geschätzter Wert − Restschuld) plus alle Cashflows. Die Haltedauer ist dann der Betrachtungszeitpunkt.

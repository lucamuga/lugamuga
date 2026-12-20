# Kalkulationsgrundlage – Kalkulations-Cockpit (Version 2)

Unsere Standard-Kalkulation für Buy & Hold – für Eigentumswohnungen, ganze Häuser (Zwei- und Mehrfamilienhaus) und Neubauten. In der Datei **rechnet alles über Formeln**: Steuer, Verlauf über 30 Jahre, Verkauf, Analyse und sogar die Nachricht an den Verkäufer.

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
| **Nachricht** | freundliche, fertige Nachricht an Verkäufer oder Makler; die Fragen passen sich dem Objekt an (Wohnung oder Haus, Neubau, vermietet, Baujahr, Sonderumlage, Ferienanlage) |
| Checkliste | Unterlagen mit Status-Auswahl und Fortschritt (für Wohnung, Haus oder Neubau passend) |
| Bankgespräch | druckfertige Übersicht für die Bank |
| Textbausteine | Texte der Nachricht – frei änderbar |
| Einstellungen | Grenzen für Ampel und Prüfpunkte |

Bedienung: Hellblau = Eingabe, grau = Wert kommt von der Übersicht. Kein Blattschutz – alle Zellen und Formeln sind änderbar. Jeder Reiter ist fürs Drucken eingerichtet (eine Seite breit).

Rechenlogik: Steuer auf den Verkaufsgewinn bis 10 Jahre, schrittweise Mieterhöhung bis zur ortsüblichen Miete (Kappungsgrenze), Prüfung der 15-%-Grenze (Sonderumlagen zählen mit), Anschlusszins nach der Zinsbindung, Zinsänderungsrisiko, Grunderwerbsteuer Niedersachsen 5 %.

**Verkaufen oder behalten:** Mit „Am Ende verkaufen? = Nein“ bleibt die Immobilie im Bestand. Dann fallen Makler und Verkaufssteuer weg, und als Ergebnis zählt dein Eigenkapital in der Immobilie (geschätzter Wert − Restschuld) plus alle Cashflows. Die Haltedauer ist dann der Betrachtungszeitpunkt.

**Wohnung oder Haus:** Im Reiter „Eingaben“ steht „Teil einer Eigentümergemeinschaft (WEG)?“. Bei **Nein** (ganzes Haus) heißen die Kosten „Nebenkosten“ statt „Hausgeld“, die WEG-Prüfpunkte werden zur „Rücklage fürs ganze Haus“, und die Nachricht fragt nach Nebenkosten, Zählern und Genehmigung statt nach Hausgeld und Protokollen. Mehrere Wohnungen trägst du als gesamte Wohnfläche mit der durchschnittlichen Miete pro m² ein.

**Neubau:** Baujahr ab Kaufjahr − 1 gilt als Neubau – dann eigene Fragen (Grundstück im Preis? Leistungen? Bauzeit, Festpreis?), Fallen und Unterlagen. Baujahr 0 = unbekannt (wird als Frage markiert).

**Monate ohne Miete:** Leerstand, Mietersuche oder Bauzeit im 1. Jahr. Sie zählen einmalig als Kosten (entgangene Miete und Nebenkosten) und stehen auf der Analyse. Kennzahlen und Monats-Cashflow gelten bei voller Vermietung.

Die Fallen und die Checkliste werden beim Erzeugen passend zum Objekt zusammengestellt. Wenn du den WEG-Schalter in Excel später umstellst, rechnen alle Formeln, Prüfpunkte und die Nachricht richtig mit. Nur diese beiden Listen bleiben dann, wie sie sind.

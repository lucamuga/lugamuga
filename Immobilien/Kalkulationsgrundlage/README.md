# Kalkulationsgrundlage – Kalkulations-Cockpit

Unsere Standard-Kalkulation für Buy & Hold. Aufbau angelehnt an das „Cockpit“ aus dem immocation-Tool (Gratis-Version), aber eigene Umsetzung, in der **alles über Formeln rechnet** – auch Steuer, Verlauf über 30 Jahre, Verkauf und Bankgespräch (in der Gratis-Version sind das feste Beispielzahlen).

**Vorlage:** `Kalkulations_Cockpit_Vorlage.xlsx` – für ein neues Objekt kopieren, nur hellblaue Felder ausfüllen.
Erzeugt mit `_Werkzeuge/kalkulations_cockpit.py` (Werte je Objekt per JSON).

| Blatt | Inhalt |
|---|---|
| Cockpit | 6 Blöcke nebeneinander wie im immocation-Cockpit: Objekt und Investition · Miete, Steuern, Rücklagen · Bewirtschaftungskosten · Finanzierung · Kennzahlen heute · Kennzahlen in der Zukunft. Eingaben (Objekt, Kauf, Investitionen, Miete, Hausgeld, Finanzierung mit Eigenkapital-Eingabe und 2 Darlehen, Steuern, Prognose) · Kennzahlen heute mit Ampel · Ergebnis im Betrachtungsjahr · Hinweise |
| Jahr für Jahr | 30 Jahre: Miete, Hausgeld, Zinsen/Tilgung beider Darlehen, Steuer, Cashflow, Wert, Restschuld, Vermögenszuwachs bei Verkauf |
| Verkauf | Vom Verkaufswert bis zum Gewinn, Vergleich 5–30 Jahre |
| Bankgespräch | Übersicht für die Bank (Objekt, Finanzierung, Rentabilität, Kapitaldienstdeckung) |
| Einstellungen | Ampel-Schwellen |

Ergänzungen gegenüber der Vorlage: Steuer auf den Verkaufsgewinn bis 10 Jahre, schrittweise Mieterhöhung bis zur ortsüblichen Miete (Kappungsgrenze), automatische Prüfung der 15-%-Grenze, Anschlusszins nach der Zinsbindung, Zinsänderungsrisiko, Grunderwerbsteuer Niedersachsen 5 %.

Kein Blattschutz – alle Zellen und Formeln sind änderbar. Erklärungen zu den Eingaben stehen als Kommentar an der Beschriftung (Maus drüber).

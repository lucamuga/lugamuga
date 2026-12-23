# Kapitalanlage – Vermietung

Häuser und Wohnungen kaufen, vermieten und langfristig halten (Buy & Hold).

## Ordner
| Ordner | Inhalt |
|---|---|
| `Objekte` | Ein Ordner pro geprüftem Objekt mit Steckbrief (Fazit, Chancen, Probleme) und eigenem Kalkulations-Cockpit |

## Geprüfte Objekte
Alle Objekte sind im Kalkulations-Cockpit gerechnet (ein Wert je Annahme, 15 Jahre Haltedauer, Verkauf am Ende).

| Objekt | Cashflow/Monat (Jahr 1) | Gewinn nach 15 J. | Ampel | Kurzfazit |
|---|---|---|---|---|
| `Diepholz_Erdgeschosswohnung_2026-12-20` | −90 € | +25.200 € (4,7 %) | ✔ | **beste der Favoriten**: 95.000 €, Faktor 15,2, Hausgeld 166 € – aber RESERVIERT |
| `Bohmte_Eigentumswohnung_2026-11-25` | −68 € | +27.500 € (4,5 %) | ✔ | günstige ETW, Faktor 14,6; Miete und Hausgeld erfragen · ⚠ Kleinanzeigen-Inserat seit 23.12. offline (ImmoScout nicht prüfbar) – bei OLB nachfragen, ob noch verfügbar · Szenario mit deinen Leverage-Werten: +147 €/Monat |
| `Diepholz_Eigentumswohnung_2026-12-20` | −176 € | +16.500 € (3,3 %) | ⚠ | 83.000 €, Miete 374 € sehr niedrig, Hausgeld 370 € – lohnt nur mit Mieterhöhung |
| `Damme_Mehrfamilienhaus_2026-11-21` | −681 € | +58.000 € (2,8 %) | ⚠ | Preis (VB) und Mieten geschätzt; erst Preisvorstellung und Mietliste holen |
| `Bad-Essen_Eigentumswohnung_2026-12-20` | −192 € | +10.200 € (1,7 %) | ✘ | Ferien-/Kuranlage, Hausgeld 410 € zu hoch; Dauerwohnen erlaubt? |
| `Vechta_Eigentumswohnung_2026-12-20` | −305 € | +9.400 € (1,4 %) | ✘ | Faktor 25,7 – zu teuer für 422 € Miete |
| `Damme_Zweifamilienhaus_2026-11-21` | −564 € | +21.100 € (1,1 %) | ✘ | zu teuer für Vermietung; Faktor 20,4, Klasse H; nur mit starkem Nachlass |
| `Damme_Doppelhaushaelfte-Neubau_2026-11-21` | −1.130 € | +44.000 € (1,7 %) | ✘ | Neubau-Ausbauhaus; Gesamtkosten ca. 592.000 €, Miete deckt das nicht |
| `Osnabrueck_Eigentumswohnung_2026-12-20` | −297 € | −19.200 € | ✘ | Sonderumlage 37.400 € → Verlust; nur wenn Verkäufer sie trägt (dann −157 €, +28.800 € nach 15 J.) |

## Regel: Nur einrechnen, was nötig ist
Sanierung und Umbau kommen nur in den Rechner, wenn sie **Pflicht** sind (Gesetz, Sicherheit) oder du **ohne sie nicht vermieten kannst**. Beispiele:
- **Pflicht:** GEG-Nachrüstung nach dem Kauf (Rohrdämmung, oberste Geschossdecke, Kessel älter als 30 Jahre ohne Brennwert/Niedertemperatur), Rauchmelder, getrennte Zähler und Heizkostenerfassung bei mehreren Mietparteien, Küchenanschlüsse, Reparatur von Defekten und Sicherheitsmängeln.
- **Nicht einrechnen:** Einbauküche, Maler und Böden bei gepflegtem Zustand, Bad-Modernisierung, Fenster/Fassade/Heizungstausch ohne Pflicht.
- **Laufende Folgen trotzdem rechnen:** z. B. CO₂-Kosten-Anteil des Vermieters bei schlechter Energieklasse.
Jeder Steckbrief hat dazu einen Abschnitt „Sanierungs-Check“.

## So prüfst du ein neues Objekt (Standard ab 20.12.2026: Kalkulations-Cockpit)
1. Ordner `Objekte/Ort_Immobilienart_JJJJ-MM-TT` anlegen (Datum = Tag der Prüfung), Dateien darin genauso benennen + `_Cockpit`.
2. Werte als JSON anlegen (ein Wert je Annahme, unbekannte Werte = übliche Werte mit Quelle).
3. Rechner erzeugen: `python3 _Werkzeuge/kalkulations_cockpit.py roh.xlsx werte.json`, danach `python3 _Werkzeuge/excel_werte_speichern.py roh.xlsx Objekt_Cockpit.xlsx`.
4. Steckbrief schreiben (Fakten, Ergebnis, Chancen, Probleme, Fragen an den Makler).
Vorlage zum Ausfüllen von Hand: `Kalkulationsgrundlage/Kalkulations_Cockpit_Vorlage.xlsx`.

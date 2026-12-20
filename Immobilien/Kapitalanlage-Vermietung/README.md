# Kapitalanlage – Vermietung

Häuser und Wohnungen kaufen, vermieten und langfristig halten (Buy & Hold).

## Ordner
| Ordner | Inhalt |
|---|---|
| `Objekte` | Ein Ordner pro geprüftem Objekt mit Steckbrief (Fazit, Chancen, Probleme) und eigenem Rechner |

## Geprüfte Objekte
| Objekt | Cashflow vorsichtig / günstig | Kurzfazit |
|---|---|---|
| `Damme_Zweifamilienhaus_2026-11-21` | −896 € / −48 € | zu teuer für Vermietung; max. ca. 207.500 € |
| `Damme_Mehrfamilienhaus_2026-11-21` | −1.056 € / −150 € | Preis fehlt; erst Mietliste und Preis erfragen |
| `Damme_Doppelhaushaelfte-Neubau_2026-11-21` | −1.465 € / −94 € | Neubau-Ausbauhaus; Gesamtkosten weit über Anzeigepreis |
| `Bohmte_Eigentumswohnung_2026-11-25` | −120 € / +89 € | günstige ETW, Faktor 13–16; Miete und Hausgeld erfragen |
| `Diepholz_Eigentumswohnung_2026-12-20` | −176 € (Jahr 1) | 83.000 €, Miete 374 € sehr niedrig, Hausgeld 370 € – lohnt nur mit Mieterhöhung |
| `Diepholz_Erdgeschosswohnung_2026-12-20` | −90 € (Jahr 1) | **beste der Favoriten**: 95.000 €, Faktor 15,2, Hausgeld 166 €, +25.200 € nach 15 J. – aber RESERVIERT |
| `Osnabrueck_Eigentumswohnung_2026-12-20` | −297 € (Jahr 1) | Sonderumlage 37.400 € → Verlust; nur wenn Verkäufer sie trägt (dann −157 €, +28.800 € nach 15 J.) |
| `Bad-Essen_Eigentumswohnung_2026-12-20` | −192 € (dauerhaft) | Ferien-/Kuranlage, Hausgeld 410 € zu hoch; Dauerwohnen erlaubt? |
| `Vechta_Eigentumswohnung_2026-12-20` | −305 € (Jahr 1) | Faktor 25,7 – zu teuer für 422 € Miete |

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

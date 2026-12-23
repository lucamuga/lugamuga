# Fix & Flip – Deals

Jedes Objekt hat einen eigenen Ordner mit Steckbrief und **Fix-&-Flip-Cockpit** (`NAME_Cockpit.xlsx`). Neue Objekte: Ordner `Ort_Immobilienart_JJJJ-MM-TT` anlegen und `../02_Rechner/Fix_Flip_Cockpit_Vorlage.xlsx` hineinkopieren (oder eine JSON in `_Werkzeuge/flip_werte/` anlegen).

Stand 21.12.2026, alle mit dem Cockpit gerechnet (ein Wert je Annahme): Zins 5 %, 55.000 € Eigenkapital (Bohmte 25.000 €), Makler beim Kauf und Verkauf 3,57 %, Puffer 15 % (Lemförde 20 %), Steuer 35 %, Verkaufspreis = Mitte deiner Spanne.

| Objekt | Angebot | Gewinn nach Steuern | Marge | Höchstgebot (20 % Marge) | Ampel |
|---|---|---|---|---|---|
| [Einfamilienhaus Lohne](Lohne_Einfamilienhaus_2026-11-18/Steckbrief.md) | 195.000 € | 28.675 € | 9,8 % | 162.306 € (−17 %) | ✘ |
| [Doppelhaushälfte Lohne](Lohne_Doppelhaushaelfte_2026-11-25/Steckbrief.md) | 169.000 € | 925 € | 0,4 % | 117.192 € (−31 %) | ✘ |
| [Eigentumswohnung Bohmte](Bohmte_Eigentumswohnung_2026-11-25/README.md) | 102.000 € | −2.004 € | −1,3 % | 77.431 € (−24 %) | ✘ |
| [Einfamilienhaus Stemwede](Stemwede_Einfamilienhaus_2026-11-25/Steckbrief.md) | 51.750 € | −20.640 € | −7,8 % | 0 € (nicht erreichbar) | ✘ |
| [Einfamilienhaus Ostercappeln](Ostercappeln_Einfamilienhaus_2026-11-25/Steckbrief.md) | 179.000 € | −22.626 € | −6,4 % | 111.510 € (−38 %) | ✘ |
| [Bungalow Damme](Damme_Bungalow_2026-11-18/Steckbrief.md) | 250.000 € | −26.743 € | −6,6 % | 172.402 € (−31 %) | ✘ |
| [Einfamilienhaus Diepholz](Diepholz_Einfamilienhaus_2026-11-25/Steckbrief.md) | 159.000 € | −40.922 € | −13,9 % | 86.802 € (−45 %) | ✘ |
| [Doppelhaushälfte Stemwede](Stemwede_Doppelhaushaelfte_2026-11-25/Steckbrief.md) | 169.000 € | −46.808 € | −14,6 % | 88.984 € (−47 %) | ✘ |
| [Doppelhaushälfte Damme](Damme_Doppelhaushaelfte_2026-11-18/Steckbrief.md) | 235.000 € | −47.222 € | −13,8 % | 150.949 € (−36 %) | ✘ |
| [Einfamilienhaus Lemförde](Lemfoerde_Einfamilienhaus_2026-11-18/Steckbrief.md) | 236.000 € | −117.912 € | −25,6 % | 86.664 € (−63 %) | ✘ |

**Ergebnis:** Zum Angebotspreis ist keiner der Deals ein Flip. Am nächsten dran ist das **EFH Lohne** (ca. 28.700 € Gewinn, aber nur 9,8 % Marge – Höchstgebot ca. 162.000 €). Bei allen anderen müsste der Preis um 24–63 % sinken, das EFH Stemwede (Bj. 1900) erreicht die Zielmarge selbst geschenkt nicht.
**Damme DHH als Live-in** (`Damme_Doppelhaushaelfte_2026-11-18_Cockpit-Live-in.xlsx`): 215.000 €, 2 Jahre selbst wohnen, steuerfrei → ca. 4.800 € Gewinn inkl. gesparter Miete.

**Online-Prüfung 23.12.2026:** Reihenendhaus Quakenbrück (Kleinanzeigen 3547348217) offline → gelöscht. ETW Bohmte: Kleinanzeigen-Anzeige 3563162731 offline, ImmoScout 172422160 nicht prüfbar (Bot-Schutz) → behalten, bei OLB nachfragen. ImmoScout- und Immowelt-Inserate konnten wegen Bot-Schutz nicht geprüft werden.

**Verworfen:** Wohnung Damme-Ort (83 m², Baujahr 1993, 190.000 €) – gepflegt, kein Sanierungsfall.

## Beobachtungsliste Zwangsversteigerungen
- Steinfeld, Handorfer Straße 81 – Verkehrswert 370.000 €, AG Vechta; Termin 24.04.2026 vorbei, Status erfragen
- Dinklage – Verkehrswert 495.000 €, laut Portal Termin 27.11.2026 (unbestätigt)
- AG Diepholz (Hüde/Lemförde) – wöchentlich auf zvg-portal.de prüfen

## Kandidaten aus Leverage (Suche 25.11.2026, 25 km um Damme, bis 300.000 €)
338 Treffer. Herausgefiltert: Neubau-/Bausatz-Anzeigen, Baudenkmäler/Fachwerk, Ausland, Rohbau. Die sechs Kandidaten haben jetzt eigene Ordner mit Cockpit (Zahlen oben).

Hinweise:
- **Lohne:** rechtlich Wohnungseigentum (524/1.000 Miteigentum, Teilungserklärung prüfen), Gasheizung neuwertig, 2 Bäder, Doppelgarage; Käuferprovision 3,57 %.
- **Ostercappeln:** Energieklasse C, Heizung 2019 → Sanierung eher am unteren Ende; Käuferprovision 3,57 %; 139 Tage online.
- In Leverage ist die Maklerprovision bei beiden auf 0 % gesetzt – in der App auf 3,57 % korrigieren.

Deine eigene Vorlage mit allen Kandidaten bleibt unverändert: `02_Rechner/FixundFlip_Rechner_Kandidaten_2026-11.xlsx`.

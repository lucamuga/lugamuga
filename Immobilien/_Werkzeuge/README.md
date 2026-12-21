# Werkzeuge für die Immobilien-Dateien

Erzeugt bzw. prüft die Kalkulations-Cockpits in `Kapitalanlage-Vermietung/`, die Dateien in `Fix-und-Flip/` und hilft bei allen Excel-Dateien.

| Datei | Zweck | Aufruf |
|---|---|---|
| `kalkulations_cockpit.py` | **Standard für Buy & Hold:** Kalkulations-Cockpit (Wohnung, Haus, Neubau) aus einer JSON-Datei in `objekt_werte/` | `python3 kalkulations_cockpit.py roh.xlsx objekt_werte/NAME.json`, danach `excel_werte_speichern.py roh.xlsx ZIEL_Cockpit.xlsx` |
| `objekt_werte/` | Eingaben je Objekt (ein Wert je Annahme, mit Quelle), dazu Fazit, Chancen und Probleme | wird von `kalkulations_cockpit.py` gelesen |
| `excel_werte_speichern.py` | Rechnet eine Excel-Datei mit LibreOffice durch und speichert die Werte in der Datei, damit sie überall (Handy, Schutzansicht) angezeigt werden | `python3 excel_werte_speichern.py EINGABE.xlsx AUSGABE.xlsx` |
| `flip_cockpit.py` | **Standard für Fix & Flip:** Fix-&-Flip-Cockpit (Ampel, Höchstgebot, Verhandlungstabelle, Was-wäre-wenn, Plan B Vermieten, Analyse, Nachricht, Checkliste, Bankgespräch) aus einer JSON-Datei in `flip_werte/` | `python3 flip_cockpit.py roh.xlsx flip_werte/NAME.json`, danach `excel_werte_speichern.py roh.xlsx ZIEL_Cockpit.xlsx` |
| `flip_werte/` | Eingaben je Flip-Objekt (ein Wert je Annahme, Renovierungspositionen in `_reno`), dazu Fazit, Chancen und Probleme | wird von `flip_cockpit.py` gelesen |
| `bohmte_reno_rechner.py` | Fix & Flip mit Renovierungs-Raster, Material und Zeitplan für die ETW Bohmte | `python3 bohmte_reno_rechner.py VORLAGE.xlsx roh.xlsx`, danach `excel_werte_speichern.py` |
| `fix_flip_plan.js` | Erzeugt den Strategieplan (Word, Stand Nov. 2026 – nennt noch den alten Rechner) | `NODE_PATH=$(npm root -g) node fix_flip_plan.js deals.json ../Fix-und-Flip/01_Strategieplan/Fix_Flip_Plan_Damme.docx` |
| `sanierungs_handbuch.js` | Erzeugt das Sanierungs-Handbuch (Word) | `NODE_PATH=$(npm root -g) node sanierungs_handbuch.js ../Fix-und-Flip/04_Sanierungs-Handbuch/Sanierungs-Handbuch_Fix_Flip.docx` |
| `werkzeugliste.py` | Baut die Werkzeug- und Materialliste (Excel) | `python3 werkzeugliste.py /pfad/wz_raw.xlsx`, danach `excel_werte_speichern.py` |
| `gebietsplan.js` | Erzeugt den Gebietsplan für Kauf mit Rückmietung (Word) | `NODE_PATH=$(npm root -g) node gebietsplan.js ../Kauf-mit-Rueckmietung/04_Gebietsplan/Gebietsplan_Rueckmietung_Damme.docx` |
| `doc_helfer.js` | Gemeinsame Bausteine (Überschriften, Tabellen, Kästen) für die Word-Dokumente | wird von den `.js`-Skripten geladen |

Benötigt: Python 3 mit `openpyxl` und `lxml`, LibreOffice (`soffice`), Node.js mit dem Paket `docx`.

Alle Cockpits neu erzeugen (aus dem Ordner `Immobilien/`): für jede Datei in `_Werkzeuge/objekt_werte/` das Cockpit nach `Kapitalanlage-Vermietung/Objekte/NAME/NAME_Cockpit.xlsx` schreiben; `vorlage.json` → `Kalkulationsgrundlage/Kalkulations_Cockpit_Vorlage.xlsx`.

Alle Flip-Cockpits neu erzeugen: für jede Datei in `_Werkzeuge/flip_werte/` das Cockpit nach `Fix-und-Flip/03_Deals/NAME/NAME_Cockpit.xlsx` schreiben (`NAME_Live-in.json` → `…/NAME/NAME_Cockpit-Live-in.xlsx`); ohne JSON → `Fix-und-Flip/02_Rechner/Fix_Flip_Cockpit_Vorlage.xlsx`.

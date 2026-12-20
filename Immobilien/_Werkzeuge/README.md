# Werkzeuge für die Immobilien-Dateien

Erzeugt bzw. prüft die Kalkulations-Cockpits in `Kapitalanlage-Vermietung/`, die Dateien in `Fix-und-Flip/` und hilft bei allen Excel-Dateien.

| Datei | Zweck | Aufruf |
|---|---|---|
| `kalkulations_cockpit.py` | **Standard für Buy & Hold:** Kalkulations-Cockpit (Wohnung, Haus, Neubau) aus einer JSON-Datei in `objekt_werte/` | `python3 kalkulations_cockpit.py roh.xlsx objekt_werte/NAME.json`, danach `excel_werte_speichern.py roh.xlsx ZIEL_Cockpit.xlsx` |
| `objekt_werte/` | Eingaben je Objekt (ein Wert je Annahme, mit Quelle), dazu Fazit, Chancen und Probleme | wird von `kalkulations_cockpit.py` gelesen |
| `excel_werte_speichern.py` | Rechnet eine Excel-Datei mit LibreOffice durch und speichert die Werte in der Datei, damit sie überall (Handy, Schutzansicht) angezeigt werden | `python3 excel_werte_speichern.py EINGABE.xlsx AUSGABE.xlsx` |
| `flip_rechner.py` | Baut den Fix-&-Flip-Rechner (Excel, nur Formeln) | `python3 flip_rechner.py /pfad/flip_raw.xlsx`, danach mit `excel_werte_speichern.py` nach `../Fix-und-Flip/02_Rechner/` schreiben |
| `flip_pruefung.py` | Unabhängige Nachrechnung der Flip-Formeln zum Abgleich | `python3 flip_pruefung.py` |
| `bohmte_reno_rechner.py` | Fix & Flip mit Renovierungs-Raster, Material und Zeitplan für die ETW Bohmte | `python3 bohmte_reno_rechner.py VORLAGE.xlsx roh.xlsx`, danach `excel_werte_speichern.py` |
| `fix_flip_plan.js` | Erzeugt den Strategieplan (Word) aus den Ergebnissen des Rechners | `NODE_PATH=$(npm root -g) node fix_flip_plan.js deals.json ../Fix-und-Flip/01_Strategieplan/Fix_Flip_Plan_Damme.docx` |
| `sanierungs_handbuch.js` | Erzeugt das Sanierungs-Handbuch (Word) | `NODE_PATH=$(npm root -g) node sanierungs_handbuch.js ../Fix-und-Flip/04_Sanierungs-Handbuch/Sanierungs-Handbuch_Fix_Flip.docx` |
| `werkzeugliste.py` | Baut die Werkzeug- und Materialliste (Excel) | `python3 werkzeugliste.py /pfad/wz_raw.xlsx`, danach `excel_werte_speichern.py` |
| `gebietsplan.js` | Erzeugt den Gebietsplan für Kauf mit Rückmietung (Word) | `NODE_PATH=$(npm root -g) node gebietsplan.js ../Kauf-mit-Rueckmietung/04_Gebietsplan/Gebietsplan_Rueckmietung_Damme.docx` |
| `doc_helfer.js` | Gemeinsame Bausteine (Überschriften, Tabellen, Kästen) für die Word-Dokumente | wird von den `.js`-Skripten geladen |

Benötigt: Python 3 mit `openpyxl` und `lxml`, LibreOffice (`soffice`), Node.js mit dem Paket `docx`.

Alle Cockpits neu erzeugen (aus dem Ordner `Immobilien/`): für jede Datei in `_Werkzeuge/objekt_werte/` das Cockpit nach `Kapitalanlage-Vermietung/Objekte/NAME/NAME_Cockpit.xlsx` schreiben; `vorlage.json` → `Kalkulationsgrundlage/Kalkulations_Cockpit_Vorlage.xlsx`.

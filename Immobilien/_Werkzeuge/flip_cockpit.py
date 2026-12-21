"""Fix-&-Flip-Cockpit – Kaufen, sanieren, verkaufen. Gleicher Aufbau wie das Kalkulations-Cockpit (Buy & Hold).

Reiter:
  Übersicht     – Ampel (Deal / knapp / kein Deal), Kennzahl-Kacheln, Stellschrauben, Rechnung bis zum Verkauf,
                  wichtigste Hinweise, Diagramme
  Eingaben      – alle weiteren Annahmen, je ein Wert, mit sichtbarem Hinweis/Quelle
  Renovierung   – Positionen (frei änderbar) + Puffer, Richtwerte je m²
  Berechnung    – alle Zwischenergebnisse, Höchstgebot für die Zielmarge, 70-%-Regel
  Szenarien     – Verhandlungstabelle, „Was wäre wenn“, Plan B (vermieten), Sicht deines Käufers
  Analyse       – automatische Prüfung (Ampel), Einschätzung, typische Flip-Fallen, Tipps
  Nachricht     – freundliche Nachricht an Verkäufer/Makler (passt sich dem Objekt an)
  Checkliste    – Unterlagen und Prüfungen mit Status
  Bankgespräch  – druckfertige Projektübersicht
  Textbausteine – Bausteine der Nachricht (änderbar)
  Einstellungen – Ampel-Schwellen und Zielmarge

Alles mit Formeln, kein Blattschutz. Hellblaue Felder sind Eingaben.
Aufruf: python3 flip_cockpit.py AUSGABE_roh.xlsx [werte.json]
Danach: python3 excel_werte_speichern.py AUSGABE_roh.xlsx ZIEL.xlsx

JSON: Eingaben als {"schluessel": [wert, "Hinweis/Quelle"]}, Renovierung als "_reno": [[Position, Betrag, Notiz], …],
dazu _fazit, _chancen, _probleme, _stand.
"""
import datetime
import json
import sys

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
OV = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else {}
WEG_PY = str((OV.get("weg") or ["Nein"])[0]) == "Ja"

# ---------------------------------------------------------------- Stil (wie Kalkulations-Cockpit)
NAVY, ACC, GREY = "1F3A5F", "2E75B6", "6B7280"
F = lambda c: PatternFill("solid", fgColor=c, bgColor=c)
BLAU, BG, CARD, BAND, SUMF = F("DDEBF7"), F("F3F5F9"), F("FFFFFF"), F("E7EEF6"), F("FCE4D6")
NAVYF, GRAUF = F(NAVY), F("EEEEEE")
GRUEN, GELB, ROT, GRAU_A = F("C6EFCE"), F("FFEB9C"), F("FFC7CE"), F("E5E7EB")
DGRUEN, DGELB, DROT = F("2E7D32"), F("B7791F"), F("C62828")
WHITE_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
TITEL = Font(bold=True, size=18, color=NAVY)
KLEIN = Font(size=9, color=GREY)
KLEIN_I = Font(size=9, italic=True, color=GREY)
S_ = Side(style="thin", color="C9D1DD")
RA = Border(top=S_, bottom=S_, left=S_, right=S_)
UL = Border(bottom=S_)
WRAP = Alignment(wrap_text=True, vertical="top")
MID = Alignment(vertical="center")
CEN = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
EUR, EUR2 = '#,##0 "€";[Red]-#,##0 "€"', '#,##0.00 "€";[Red]-#,##0.00 "€"'
PCT, PCT2 = "0.0%", "0.00%"
G, Y, R_ = "2E7D32", "B7791F", "C62828"

wb = openpyxl.Workbook()
ub = wb.active; ub.title = "Übersicht"
ei = wb.create_sheet("Eingaben")
rn = wb.create_sheet("Renovierung")
be = wb.create_sheet("Berechnung")
sz = wb.create_sheet("Szenarien")
an = wb.create_sheet("Analyse")
na = wb.create_sheet("Nachricht")
cl = wb.create_sheet("Checkliste")
bk = wb.create_sheet("Bankgespräch")
tb = wb.create_sheet("Textbausteine")
es = wb.create_sheet("Einstellungen")
TABS = {ub: NAVY, ei: ACC, rn: ACC, be: "9DC3E6", sz: "9DC3E6", an: "C62828", na: "2E7D32", cl: "2E7D32",
        bk: "A6A6A6", tb: "A6A6A6", es: "A6A6A6"}
for ws, c in TABS.items():
    ws.sheet_properties.tabColor = c
    if ws is not tb:
        ws.sheet_view.showGridLines = False

ref = lambda ws, r, c: f"'{ws.title}'!${L(c)}${r}"
A, Z = {}, {}


def ov(k, default, hint=""):
    if k in OV:
        v = OV[k]
        return v[0], (v[1] if len(v) > 1 and v[1] else hint)
    return default, hint


def sec(ws, r, text, c1, c2, sub=None):
    for c in range(c1, c2 + 1):
        ws.cell(row=r, column=c).fill = NAVYF
    z = ws.cell(row=r, column=c1, value=text); z.font = Font(bold=True, color="FFFFFF", size=11); z.alignment = MID
    ws.row_dimensions[r].height = 20
    if sub:
        z2 = ws.cell(row=r, column=c2, value=sub); z2.font = Font(size=9, color="DDE6F0")
        z2.alignment = Alignment(horizontal="right", vertical="center")


def setup_print(ws, landscape=False, area=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    if area:
        ws.print_area = area


DV = {}


def dv(ws, name, formula):
    key = (ws.title, name)
    if key not in DV:
        DV[key] = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(DV[key])
    return DV[key]


# ================================================================ ÜBERSICHT – Grundgerüst und Stellschrauben
for c in range(1, 15):
    ub.column_dimensions[L(c)].width = 2.5 if c in (1, 14) else 11.2
for r in range(1, 57):
    for c in range(2, 14):
        ub.cell(row=r, column=c).fill = BG

LEVER_ROW = 19
LEVERS = [("kp", "Kaufpreis", "€", 150000, EUR, "Angebotspreis – oder dein Verhandlungsziel"),
          ("vkqm", "Verkaufspreis nach Sanierung", "€/m²", 2500, EUR, "realistischer Preis für sanierte Objekte im Ort"),
          ("puffer", "Puffer auf die Renovierung", "%", 0.15, PCT, "üblich 15 %, Altbau und Feuchte 20 %"),
          ("monate", "Projektdauer bis zum Verkauf", "Monate", 8, "0", "Kauf bis Geld vom Käufer – Notar und Verkauf mitrechnen"),
          ("ekin", "Dein Eigenkapital", "€", 55000, EUR, "Darlehen = Kauf + Nebenkosten + Renovierung − Eigenkapital"),
          ("zins", "Zins der Projektfinanzierung", "%", 0.05, PCT2, "variabel oder kurze Bindung, damit keine Vorfälligkeitsentschädigung anfällt"),
          ("livein", "Selbst einziehen (Live-in-Flip)?", "Ja/Nein", "Nein", None, "Ja = du wohnst selbst darin: steuerfrei, wenn Verkaufsjahr + 2 Jahre davor selbst genutzt")]
LEVER_HINT = {}
for i, (k, t, e, d, f, h) in enumerate(LEVERS):
    r = LEVER_ROW + i
    v, h = ov(k, d, h)
    ub.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    lab = ub.cell(row=r, column=2, value=t); lab.alignment = MID
    z = ub.cell(row=r, column=6, value=v); z.fill, z.border, z.font = BLAU, RA, Font(bold=True, color=NAVY)
    if f:
        z.number_format = f
    z.alignment = RIGHT
    ub.cell(row=r, column=7, value=e).font = KLEIN
    for c in range(2, 8):
        if c != 6:
            ub.cell(row=r, column=c).fill = CARD
            ub.cell(row=r, column=c).border = UL
    ub.row_dimensions[r].height = 19
    A[k] = ref(ub, r, 6)
    LEVER_HINT[k] = h
LDV = DataValidation(type="list", formula1='"Ja,Nein"', allow_blank=False); ub.add_data_validation(LDV)
LDV.add(A["livein"].split("!")[1].replace("$", ""))
LIVE = f"{A['livein']}=\"Ja\""

# ================================================================ EINGABEN
for c, w in zip("ABCDE", [2.5, 44, 17, 10, 78]):
    ei.column_dimensions[c].width = w
ei["B1"] = "Eingaben"; ei["B1"].font = TITEL
ei["B2"] = "Hellblaue Felder ändern – alles andere rechnet sich. Die wichtigsten Stellschrauben stehen auf der „Übersicht“, die Renovierung im Reiter „Renovierung“."
ei["B2"].font = KLEIN_I
ER = [4]


def esec(text):
    r = ER[0] + (1 if ER[0] > 4 else 0)
    sec(ei, r, text, 2, 5)
    ER[0] = r + 1


def inp(k, label, unit, default, fmt=None, hint="", valid=None):
    v, h = ov(k, default, hint)
    r = ER[0]
    lab = ei.cell(row=r, column=2, value=label); lab.border = UL; lab.alignment = MID
    z = ei.cell(row=r, column=3, value=v); z.fill, z.border = BLAU, RA
    z.alignment = Alignment(horizontal="left" if isinstance(v, str) else "right", vertical="center")
    if fmt:
        z.number_format = fmt
    ei.cell(row=r, column=4, value=unit).font = KLEIN
    ei.cell(row=r, column=4).border = UL
    hz = ei.cell(row=r, column=5, value=h); hz.font = KLEIN; hz.alignment = Alignment(wrap_text=True, vertical="center"); hz.border = UL
    if valid:
        valid.add(z.coordinate)
    A[k] = ref(ei, r, 3)
    ER[0] = r + 1


def lever_show(k, label, unit, fmt, text=None):
    r = ER[0]
    ei.cell(row=r, column=2, value=label).border = UL
    z = ei.cell(row=r, column=3, value=f"={A[k]}"); z.fill, z.border, z.font = GRAUF, RA, Font(italic=True, color=GREY)
    if fmt:
        z.number_format = fmt
    ei.cell(row=r, column=4, value=unit).font = KLEIN
    ei.cell(row=r, column=4).border = UL
    hz = ei.cell(row=r, column=5, value=text or ("→ auf der Übersicht ändern (Stellschraube)" + (f" · {LEVER_HINT[k]}" if LEVER_HINT.get(k) else "")))
    hz.font = KLEIN_I; hz.border = UL
    ER[0] = r + 1


JN = dv(ei, "jn", '"Ja,Nein"')
ZU = dv(ei, "zu", '"leer,bewohnt (Verkäufer),vermietet"')
EN = dv(ei, "en", '"A+,A,B,C,D,E,F,G,H"')

esec("1  Objekt")
inp("objektart", "Art der Immobilie", "", "Einfamilienhaus")
inp("adresse", "Adresse / Lage", "", "Musterstraße 1, 49401 Damme")
inp("ort", "Ort", "", "Damme")
inp("kuerzel", "Kürzel", "", "FLIP01")
inp("quelle", "Anzeige / Quelle", "", "", None, "z. B. ImmoScout-Nr. oder Link")
inp("stand", "Stand der Kalkulation", "", OV.get("_stand", datetime.date.today().strftime("%d.%m.%Y")))
inp("wfl", "Wohnfläche", "m²", 120, "0.0")
inp("grund", "Grundstück", "m²", 0, "0", "0 = unbekannt bzw. Wohnung")
inp("baujahr", "Baujahr", "", 1965, "0", "0 = unbekannt")
inp("energie", "Energieklasse", "", "", None, "aus dem Energieausweis; leer = unbekannt", EN)
inp("weg", "Teil einer Eigentümergemeinschaft (WEG)?", "", "Nein", None, "Ja = Eigentumswohnung: Hausgeld, Sonderumlagen, Arbeiten am Gemeinschaftseigentum nur mit Beschluss", JN)
inp("zustand", "Bei Übergabe", "", "leer", None, "leer / bewohnt (Verkäufer) / vermietet – vermietet ist für einen Flip ein großes Problem", ZU)
inp("vergl_san", "Vergleichspreis saniert (ähnliche Objekte im Ort)", "€/m²", 0, EUR, "0 = unbekannt; Gutachterausschuss, Makler, verkaufte Objekte – nicht Angebotspreise")
inp("vergl_unsan", "Vergleichspreis unsaniert", "€/m²", 0, EUR, "0 = unbekannt")

esec("2  Kaufpreis und Kaufnebenkosten")
lever_show("kp", "Kaufpreis", "€", EUR)
inp("makler", "Makler (Käufer)", "%", 0.0357, PCT2, "üblich 3,57 % inkl. MwSt.; 0 % bei Privatverkauf")
inp("notar", "Notar", "%", 0.015, PCT2, "üblich 1,5 %")
inp("grundbuch", "Grundbuchamt", "%", 0.005, PCT2, "üblich 0,5 %")
inp("grest", "Grunderwerbsteuer", "%", 0.05, PCT2, "Niedersachsen 5 %")
inp("nksonst", "Sonstige Nebenkosten", "%", 0.0, PCT2, "z. B. Gutachten in % des Kaufpreises")

esec("3  Renovierung")
r = ER[0]
ei.cell(row=r, column=2, value="Renovierung ohne Puffer").border = UL
z = ei.cell(row=r, column=3, value="='Renovierung'!$C$26"); z.fill, z.border, z.font, z.number_format = GRAUF, RA, Font(italic=True, color=GREY), EUR
ei.cell(row=r, column=4, value="€").font = KLEIN
ei.cell(row=r, column=5, value="→ Positionen im Reiter „Renovierung“ ändern").font = KLEIN_I
ER[0] += 1
lever_show("puffer", "Puffer auf die Renovierung", "%", PCT)

esec("4  Projekt und Finanzierung")
lever_show("monate", "Projektdauer bis zum Verkauf", "Monate", "0")
lever_show("ekin", "Eigenkapital", "€", EUR)
lever_show("zins", "Zins der Projektfinanzierung", "%", PCT2)
inp("bgeb", "Bearbeitungsgebühr der Bank", "% vom Darlehen", 0.01, PCT2, "bei Projektfinanzierungen üblich 0–1 %")
inp("lfd", "Laufende Kosten während des Projekts", "€/Monat", 250, EUR,
    "Grundsteuer, Gebäudeversicherung (Leerstand melden!), Strom, Heizung, Wasser, bei Wohnungen Hausgeld")

esec("5  Verkauf")
lever_show("vkqm", "Verkaufspreis nach Sanierung", "€/m²", EUR)
inp("vkmakler", "Makler beim Verkauf", "%", 0.0357, PCT2, "0 % bei Privatverkauf – dann mehr Aufwand und Pauschale höher")
inp("vkpausch", "Verkaufskosten pauschal", "€", 1500, EUR, "Energieausweis, Fotos, Anzeigen, Reinigung; Homestaging ca. 4.000–6.000 €")

esec("6  Steuer")
inp("steuer", "Persönlicher Grenzsteuersatz", "%", 0.35, PCT, "Der Flip-Gewinn kommt zu deinem Einkommen dazu (§ 23 EStG) – eher höher ansetzen")
lever_show("livein", "Selbst einziehen (Live-in-Flip)?", "Ja/Nein", None)
inp("ersp", "Gesparte Kaltmiete pro Monat (nur Live-in)", "€", 0, EUR, "was du sonst für deine Wohnung zahlen würdest")

esec("7  Plan B: Vermieten statt verkaufen")
inp("pb_miete", "Kaltmiete nach Sanierung", "€/m²", 8.5, EUR2, "ortsübliche Miete für sanierte Objekte")
inp("pb_zins", "Zins für die Anschlussfinanzierung", "%", 0.044, PCT2, "langfristige Bindung")
inp("pb_tilg", "Tilgung", "%", 0.02, PCT2)
inp("pb_instand", "Instandhaltung", "€/m² p. a.", 8, EUR2, "frisch saniert: eher niedrig")
inp("pb_sonst", "Sonstige nicht umlagefähige Kosten", "€/Monat", 30, EUR, "Bank, Abrechnung, bei Wohnungen Verwaltung + Rücklage")
inp("pb_ausfall", "Mietausfall", "%", 0.02, PCT)

esec("8  Kontakt für die Nachricht")
inp("ansprech", "Ansprechpartner (für die Anrede)", "", "Frau Mustermann", None, "z. B. „Herr Haskamp“ – oder „und guten Tag“ für „Hallo und guten Tag,“")
inp("firma", "Maklerfirma", "", "")
inp("meinname", "Dein Name", "", "[Dein Name]")
inp("telefon", "Deine Telefonnummer", "", "[Telefonnummer]")
ei.freeze_panes = "A4"
setup_print(ei)

# ================================================================ RENOVIERUNG
for c, w in zip("ABCDE", [2.5, 50, 16, 12, 70]):
    rn.column_dimensions[c].width = w
rn["B1"] = "Renovierung"; rn["B1"].font = TITEL
rn["B2"] = ("Nur was für den Verkauf nötig ist und den Preis hebt. Positionen und Beträge frei ändern, leere Zeilen nutzen. "
            "Ein detaillierter Renovierungsplan (Mengen, Material, Zeitplan) kann hier als Summe eingetragen werden.")
rn["B2"].font = KLEIN_I; rn["B2"].alignment = WRAP; rn.merge_cells("B2:E2"); rn.row_dimensions[2].height = 26
for c, t in enumerate(["Position", "Betrag", "je m²", "Notiz / Quelle"], 2):
    z = rn.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
RENO = OV.get("_reno") or [["Entrümpelung", 3000, ""], ["Sanierung", 60000, ""]]
assert len(RENO) <= 20
for i in range(20):
    r = 5 + i
    pos = RENO[i] if i < len(RENO) else ["", None, ""]
    a = rn.cell(row=r, column=2, value=pos[0]); a.fill = BLAU; a.border = RA
    b = rn.cell(row=r, column=3, value=pos[1]); b.fill = BLAU; b.border = RA; b.number_format = EUR
    c = rn.cell(row=r, column=4, value=f"=IF(C{r}=\"\",\"\",C{r}/{A['wfl']})"); c.number_format = EUR; c.font = KLEIN; c.border = UL
    d = rn.cell(row=r, column=5, value=pos[2] if len(pos) > 2 else ""); d.fill = BLAU; d.border = RA; d.font = Font(size=9)
rn.cell(row=26, column=2, value="Renovierung ohne Puffer").font = B
z = rn.cell(row=26, column=3, value="=SUM(C5:C24)"); z.number_format = EUR; z.font = B
rn.cell(row=26, column=4, value=f"=C26/{A['wfl']}").number_format = EUR
rn.cell(row=27, column=2, value="+ Puffer für Unvorhergesehenes (Stellschraube auf der Übersicht)")
rn.cell(row=27, column=3, value=f"=C26*{A['puffer']}").number_format = EUR
rn.cell(row=27, column=4, value=f"={A['puffer']}").number_format = PCT
rn.cell(row=28, column=2, value="RENOVIERUNG INKL. PUFFER").font = B
z = rn.cell(row=28, column=3, value="=C26+C27"); z.number_format = EUR; z.font = B; z.fill = SUMF
z = rn.cell(row=28, column=4, value=f"=C28/{A['wfl']}"); z.number_format = EUR; z.font = B
for r in (26, 27, 28):
    for c in range(2, 6):
        rn.cell(row=r, column=c).border = UL
sec(rn, 30, "Richtwerte 2026 (Handwerker, ohne Eigenleistung) – nur zur Orientierung", 2, 5)
RW = [("Leichte Renovierung (Maler, Böden, Kleinkram)", "200–400 €/m²"), ("Mittlere Sanierung (+ Bad, Elektro teilweise, Türen)", "400–700 €/m²"),
      ("Umfassende Sanierung (+ Heizung, Fenster, Leitungen)", "700–1.000 €/m²"), ("Kernsanierung (bis auf den Rohbau)", "1.000–1.400 €/m²"),
      ("Bad komplett (ca. 6 m²)", "12.000–20.000 €"), ("Elektrik neu (Einfamilienhaus)", "15.000–25.000 €"),
      ("Gas-Brennwert / Wärmepumpe", "10.000–15.000 € / 25.000–40.000 € (Förderung möglich)"), ("Fenster (Kunststoff, je m²)", "500–800 €"),
      ("Entrümpelung Haus", "2.000–6.000 €"), ("Container 10 m³", "400–700 €")]
for i, (t, v) in enumerate(RW):
    rn.cell(row=31 + i, column=2, value=t).border = UL
    rn.cell(row=31 + i, column=3, value=v).border = UL
    rn.merge_cells(start_row=31 + i, start_column=3, end_row=31 + i, end_column=5)
setup_print(rn)
RENO_N, RENO_G = "'Renovierung'!$C$26", "'Renovierung'!$C$28"

# ================================================================ EINSTELLUNGEN
es["B1"] = "Einstellungen – Grenzen für die Ampelfarben"; es["B1"].font = TITEL
es["B2"] = "„mindestens“: Grün ab dem ersten Wert, Gelb ab dem zweiten, darunter Rot. „höchstens“: umgekehrt. Die Zielmarge (Grün) bestimmt das Höchstgebot."
es["B2"].font = KLEIN_I
for c, t in enumerate(["Kennzahl", "Grün", "Gelb", "Richtung"], 2):
    z = es.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
TH = [("Marge (Gewinn vor Steuern ÷ Gesamtkosten)", 0.20, 0.10, PCT, "mindestens"),
      ("Gewinn nach Steuern", 20000, 0, EUR, "mindestens"),
      ("Rendite auf dein Geld p. a.", 0.20, 0.10, PCT, "mindestens"),
      ("Nötiger Abschlag auf den Kaufpreis", 0, 0.10, PCT, "höchstens"),
      ("Puffer auf die Renovierung", 0.15, 0.10, PCT, "mindestens"),
      ("Projektdauer (Monate)", 6, 12, "0", "höchstens"),
      ("Plan B: Cashflow vor Steuern pro Monat", 0, -200, EUR, "mindestens"),
      ("Finanzierung (Darlehen ÷ Kaufpreis + Renovierung)", 0.8, 1.0, PCT, "höchstens")]
for i, (t, g, y, f, d) in enumerate(TH):
    r = 5 + i
    es.cell(row=r, column=2, value=t).border = UL
    for c, v in ((3, g), (4, y)):
        z = es.cell(row=r, column=c, value=v); z.fill, z.border, z.number_format = BLAU, RA, f
    es.cell(row=r, column=5, value=d).font = KLEIN
for c, w in zip("ABCDE", [2.5, 52, 12, 12, 14]):
    es.column_dimensions[c].width = w
TH_ROW = {t: 5 + i for i, (t, *_rest) in enumerate(TH)}
T = lambda name, col: f"Einstellungen!${col}${TH_ROW[name]}"
TM, TG, TR, TA, TP, TD, TB, TF = (t for t, *_ in TH)
ZIEL = T(TM, "C")
setup_print(es)

# ================================================================ BERECHNUNG
for c, w in zip("ABCDE", [2.5, 50, 17, 10, 70]):
    be.column_dimensions[c].width = w
be["B1"] = "Berechnung"; be["B1"].font = TITEL
be["B2"] = "Alle Zwischenergebnisse – hier nichts eintragen, alles kommt aus „Übersicht“, „Eingaben“ und „Renovierung“."; be["B2"].font = KLEIN_I
BR = [4]


def bsec(text):
    r = BR[0] + (1 if BR[0] > 4 else 0)
    sec(be, r, text, 2, 5)
    BR[0] = r + 1


def out(k, label, formula, fmt=EUR, unit="€", expl="", bold=False):
    r = BR[0]
    lab = be.cell(row=r, column=2, value=label); lab.border = UL
    z = be.cell(row=r, column=3, value=formula); z.border = UL
    if fmt:
        z.number_format = fmt
    be.cell(row=r, column=4, value=unit).font = KLEIN
    be.cell(row=r, column=4).border = UL
    x = be.cell(row=r, column=5, value=expl); x.font = KLEIN; x.border = UL
    if bold:
        lab.font = B; z.font = B; z.fill = SUMF
    Z[k] = ref(be, r, 3)
    BR[0] = r + 1


NKQ = f"({A['makler']}+{A['notar']}+{A['grundbuch']}+{A['grest']}+{A['nksonst']})"
bsec("1  Kauf und Renovierung")
out("kpqm", "Kaufpreis pro m²", f"={A['kp']}/{A['wfl']}", EUR, "€/m²")
out("nkq", "Kaufnebenkosten in %", f"={NKQ}", PCT2, "%")
out("nk", "Kaufnebenkosten", f"={A['kp']}*{NKQ}")
out("reno_n", "Renovierung ohne Puffer", f"={RENO_N}")
out("reno", "Renovierung inkl. Puffer", f"={RENO_G}")
out("renoqm", "  je m² Wohnfläche", f"={Z['reno']}/{A['wfl']}", EUR, "€/m²")
out("inv", "INVESTITION (Kauf + Nebenkosten + Renovierung)", f"={A['kp']}+{Z['nk']}+{Z['reno']}", bold=True)

bsec("2  Finanzierung und Projektkosten")
out("dar", "Darlehen", f"=MAX(0,{Z['inv']}-{A['ekin']})", EUR, "€", "Investition − Eigenkapital (vereinfacht: ab dem Kauf voll ausgezahlt)")
out("ekeinsatz", "Davon Eigenkapital", f"=MIN({A['ekin']},{Z['inv']})")
out("fquote", "Finanzierung (Darlehen ÷ Kaufpreis + Renovierung)", f"=IFERROR({Z['dar']}/({A['kp']}+{Z['reno']}),0)", PCT, "%",
    "über 100 % = auch Nebenkosten finanziert – das machen nur wenige Banken")
out("zinsen", "Zinsen während des Projekts", f"={Z['dar']}*{A['zins']}*{A['monate']}/12")
out("geb", "Bearbeitungsgebühr", f"={Z['dar']}*{A['bgeb']}")
out("lfdg", "Laufende Kosten während des Projekts", f"={A['lfd']}*{A['monate']}")
out("halte", "HALTEKOSTEN (Zinsen + Gebühr + laufende Kosten)", f"={Z['zinsen']}+{Z['geb']}+{Z['lfdg']}", bold=True)
out("halte_m", "  pro Monat", f"={Z['halte']}/{A['monate']}", EUR, "€/Monat")

bsec("3  Verkauf und Gewinn")
out("vk", "Verkaufspreis", f"={A['vkqm']}*{A['wfl']}")
out("vkk", "Verkaufskosten", f"={Z['vk']}*{A['vkmakler']}+{A['vkpausch']}")
out("kosten", "GESAMTKOSTEN", f"={Z['inv']}+{Z['halte']}+{Z['vkk']}", EUR, "€", "Investition + Haltekosten + Verkaufskosten", True)
out("ersp", "Gesparte Miete (nur Live-in)", f"=IF({LIVE},{A['ersp']}*{A['monate']},0)")
out("gvs", "GEWINN VOR STEUERN", f"={Z['vk']}-{Z['kosten']}+{Z['ersp']}", EUR, "€", "Verkaufspreis − Gesamtkosten (+ gesparte Miete)", True)
out("st", "Steuer auf den Gewinn", f"=IF({LIVE},0,MAX(0,{Z['vk']}-{Z['kosten']})*{A['steuer']})", EUR, "€",
    "privater Verkauf innerhalb von 10 Jahren: persönlicher Steuersatz; Live-in: steuerfrei")
out("gns", "GEWINN NACH STEUERN", f"={Z['gvs']}-{Z['st']}", EUR, "€", "", True)
out("marge", "Marge auf die Gesamtkosten", f"=IFERROR({Z['gvs']}/{Z['kosten']},0)", PCT, "%", "Faustregel: mindestens 20 %")
out("marge_vk", "Gewinn in % vom Verkaufspreis", f"=IFERROR({Z['gvs']}/{Z['vk']},0)", PCT, "%")
out("kapital", "Dein gebundenes Geld", f"={Z['ekeinsatz']}+{Z['halte']}", EUR, "€", "Eigenkapital + Zinsen und laufende Kosten, die du bis zum Verkauf zahlst")
out("rend", "RENDITE AUF DEIN GELD P. A.", f"=IFERROR({Z['gns']}/{Z['kapital']}*12/{A['monate']},0)", PCT, "%", "Gewinn nach Steuern ÷ gebundenes Geld, auf ein Jahr gerechnet", True)

bsec("4  Einkaufs-Check")
FQ = f"(IF({Z['dar']}>0,{A['zins']}*{A['monate']}/12+{A['bgeb']},0))"
out("maxkp", "HÖCHSTGEBOT für die Zielmarge",
    f"=MAX(0,(({Z['vk']}+{Z['ersp']})/(1+{ZIEL})-{Z['reno']}*(1+{FQ})+MIN({A['ekin']},{Z['inv']})*{FQ}-{Z['lfdg']}-{Z['vkk']})/((1+{NKQ})*(1+{FQ})))",
    EUR, "€", "höchster Kaufpreis, bei dem die Marge noch die Zielmarge (Einstellungen) erreicht – dein Limit", True)
out("abschlag", "Nötiger Abschlag auf den Kaufpreis", f"=IFERROR(MAX(0,1-{Z['maxkp']}/{A['kp']}),0)", PCT, "%")
out("r70", "Höchstgebot nach der 70-%-Regel", f"=MAX(0,0.7*{Z['vk']}-{Z['reno']})", EUR, "€", "70 % vom Verkaufspreis minus Renovierung – grobe Gegenprobe")
out("aufschlag", "Wertsprung durch die Sanierung", f"={A['vkqm']}-{Z['kpqm']}", EUR, "€/m²", "Verkaufspreis je m² minus Kaufpreis je m²")

bsec("5  Gesamturteil")
out("urteil", "Ampel (1 = Deal, 2 = knapp, 3 = kein Deal)",
    f"=IF(OR({Z['gns']}<0,{Z['marge']}<{T(TM,'D')}),3,IF(AND({Z['marge']}>={T(TM,'C')},{Z['gns']}>={T(TG,'C')}),1,2))", "0", "",
    "Grenzen im Reiter „Einstellungen“")

# Tabelle für das Diagramm „Wohin der Verkaufspreis geht“
DR = BR[0] + 2
be.cell(row=DR - 1, column=2, value="Für das Diagramm").font = KLEIN
for i, (t, f) in enumerate([("Kaufpreis", f"={A['kp']}"), ("Nebenkosten", f"={Z['nk']}"), ("Renovierung", f"={Z['reno']}"),
                            ("Haltekosten", f"={Z['halte']}"), ("Verkaufskosten", f"={Z['vkk']}"), ("Steuer", f"={Z['st']}"),
                            ("Gewinn", f"={Z['gns']}")]):
    be.cell(row=DR + i, column=2, value=t).font = KLEIN
    z = be.cell(row=DR + i, column=3, value=f); z.number_format = EUR; z.font = KLEIN
for r in range(DR - 1, DR + 7):
    be.row_dimensions[r].outlineLevel = 1
be.freeze_panes = "A4"
setup_print(be, area=f"A1:E{DR-3}")

# ================================================================ SZENARIEN
for c, w in zip("ABCDEFGHIJKL", [2.5, 34, 13, 13, 13, 10, 10, 14, 14, 14, 11, 12]):
    sz.column_dimensions[c].width = w
sz["B1"] = "Szenarien"; sz["B1"].font = TITEL
sz["B2"] = "Was passiert bei anderem Preis, längerer Bauzeit oder schwächerem Verkauf – und was, wenn du gar nicht verkaufst."; sz["B2"].font = KLEIN_I
HDR = ["", "Kaufpreis", "Verkaufspreis", "Renovierung", "Monate", "Zins", "Gesamtkosten", "Gewinn v. St.", "Gewinn n. St.", "Marge", "Ampel"]


def scen_head(r):
    for c, t in enumerate(HDR, 2):
        if t:
            z = sz.cell(row=r, column=c, value=t); z.font = B; z.fill = BAND; z.border = RA; z.alignment = CEN


def scen_row(r, label, kp, vk, reno, mon, zi, bold=False):
    sz.cell(row=r, column=2, value=label).border = RA
    vals = [kp, vk, reno, mon, zi]
    fm = [EUR, EUR, EUR, "0", PCT2]
    for i, (v, f) in enumerate(zip(vals, fm)):
        z = sz.cell(row=r, column=3 + i, value=v); z.number_format = f; z.border = RA
    inv = f"(C{r}*(1+{NKQ})+E{r})"
    kost = f"({inv}+MAX(0,{inv}-{A['ekin']})*(G{r}*F{r}/12+{A['bgeb']})+{A['lfd']}*F{r}+D{r}*{A['vkmakler']}+{A['vkpausch']})"
    sz.cell(row=r, column=8, value=f"={kost}")
    sz.cell(row=r, column=9, value=f"=D{r}-H{r}+IF({LIVE},{A['ersp']}*F{r},0)")
    sz.cell(row=r, column=10, value=f"=I{r}-IF({LIVE},0,MAX(0,D{r}-H{r})*{A['steuer']})")
    sz.cell(row=r, column=11, value=f"=IFERROR(I{r}/H{r},0)")
    sz.cell(row=r, column=12, value=f"=IF(OR(J{r}<0,K{r}<{T(TM,'D')}),\"✘\",IF(AND(K{r}>={T(TM,'C')},J{r}>={T(TG,'C')}),\"✔\",\"⚠\"))")
    for c, f in ((8, EUR), (9, EUR), (10, EUR), (11, PCT)):
        sz.cell(row=r, column=c).number_format = f
    for c in range(8, 13):
        sz.cell(row=r, column=c).border = RA
    sz.cell(row=r, column=12).alignment = CEN
    if bold:
        for c in range(2, 13):
            sz.cell(row=r, column=c).font = B; sz.cell(row=r, column=c).fill = SUMF


BASE = (f"={A['kp']}", f"={Z['vk']}", f"={Z['reno']}", f"={A['monate']}", f"={A['zins']}")
sec(sz, 4, "1  Verhandlungstabelle – was bringt welcher Preis?", 2, 12)
scen_head(5)
VT0 = 6
for i, ab in enumerate([0, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30, 0.35, 0.40]):
    r = VT0 + i
    scen_row(r, f"{'Angebotspreis' if ab == 0 else f'− {int(ab*100)} %'}", f"=ROUND({A['kp']}*(1-{ab}),-2)", *BASE[1:])
VT1 = VT0 + 8
r = VT1 + 1
scen_row(r, "Höchstgebot (Zielmarge)", f"=ROUND({Z['maxkp']},-2)", *BASE[1:], bold=True)
for rr in range(VT0, r + 1):
    for sym, col in (("✔", G), ("⚠", Y), ("✘", R_)):
        sz.conditional_formatting.add(f"L{rr}", FormulaRule(formula=[f"L{rr}=\"{sym}\""], font=Font(bold=True, color=col)))

WW0 = r + 3
sec(sz, WW0 - 1, "2  Was wäre wenn? (Kaufpreis wie auf der Übersicht)", 2, 12)
scen_head(WW0)
WW = [("So gerechnet", *BASE),
      ("Verkaufspreis − 10 %", BASE[0], f"={Z['vk']}*0.9", *BASE[2:]),
      ("Renovierung + 20 %", BASE[0], BASE[1], f"={Z['reno']}*1.2", *BASE[3:]),
      ("Projekt 3 Monate länger", *BASE[:3], f"={A['monate']}+3", BASE[4]),
      ("Zins + 2 Prozentpunkte", *BASE[:4], f"={A['zins']}+0.02"),
      ("Alles zusammen (schlechter Fall)", BASE[0], f"={Z['vk']}*0.9", f"={Z['reno']}*1.2", f"={A['monate']}+3", f"={A['zins']}+0.02")]
for i, (lab, *v) in enumerate(WW):
    scen_row(WW0 + 1 + i, lab, *v, bold=(i == 0))
WW1 = WW0 + len(WW)
for rr in range(WW0 + 1, WW1 + 1):
    for sym, col in (("✔", G), ("⚠", Y), ("✘", R_)):
        sz.conditional_formatting.add(f"L{rr}", FormulaRule(formula=[f"L{rr}=\"{sym}\""], font=Font(bold=True, color=col)))
SZ_VK10, SZ_RENO20, SZ_M3, SZ_ALL = (f"Szenarien!$J${WW0+2}", f"Szenarien!$J${WW0+3}", f"Szenarien!$J${WW0+4}", f"Szenarien!$J${WW1}")

PB0 = WW1 + 3
sec(sz, PB0 - 1, "3  Plan B: Vermieten statt verkaufen", 2, 12, "Annahmen im Reiter „Eingaben“, Abschnitt 7")
PBR = [("pb_km", "Kaltmiete pro Monat", f"={A['pb_miete']}*{A['wfl']}", EUR),
       ("pb_rate", "− Rate (Darlehen langfristig finanziert)", f"=-{Z['dar']}*({A['pb_zins']}+{A['pb_tilg']})/12", EUR),
       ("pb_nu", "− nicht umlagefähige Kosten, Instandhaltung, Mietausfall",
        f"=-({A['pb_instand']}*{A['wfl']}/12+{A['pb_sonst']}+{A['pb_miete']}*{A['wfl']}*{A['pb_ausfall']})", EUR),
       ("pb_cf", "→ Cashflow vor Steuern pro Monat", None, EUR),
       ("pb_brutto", "Bruttomietrendite auf deine Investition", f"=IFERROR({A['pb_miete']}*{A['wfl']}*12/{Z['inv']},0)", PCT),
       ("pb_faktor", "Faktor (Investition ÷ Jahreskaltmiete)", f"=IFERROR({Z['inv']}/({A['pb_miete']}*{A['wfl']}*12),0)", "0.0"),
       ("pb_tilgm", "Tilgung pro Monat (Vermögensaufbau)", f"={Z['dar']}*{A['pb_tilg']}/12", EUR)]
for i, (k, t, f, fm) in enumerate(PBR):
    r = PB0 + i
    sz.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    sz.cell(row=r, column=2, value=t).border = UL
    if k == "pb_cf":
        f = f"=SUM(E{PB0}:E{PB0+2})"
    z = sz.cell(row=r, column=5, value=f); z.number_format = fm; z.border = UL
    Z[k] = f"Szenarien!$E${r}"
    if k == "pb_cf":
        sz.cell(row=r, column=2).font = B; z.font = B; z.fill = SUMF
sz.cell(row=PB0, column=7, value="Wenn sich das Objekt nicht zum geplanten Preis verkaufen lässt, ist Vermieten dein Notausgang. "
        "Trägt sich das Objekt dann nicht, wird ein langsamer Verkauf teuer.").font = KLEIN_I
sz.merge_cells(start_row=PB0, start_column=7, end_row=PB0 + 2, end_column=12)
sz.cell(row=PB0, column=7).alignment = WRAP

KS0 = PB0 + len(PBR) + 2
sec(sz, KS0 - 1, "4  Sicht deines Käufers", 2, 12)
KS = [("ks_rate", "Monatsrate deines Käufers (+ 7 % Nebenkosten, 90 % finanziert, 4,0 % Zins + 2 % Tilgung)",
       f"={Z['vk']}*1.07*0.9*0.06/12", EUR),
      ("ks_ek", "Eigenkapital, das dein Käufer braucht (10 % + Nebenkosten)", f"={Z['vk']}*0.17", EUR),
      ("ks_rend", "Bruttomietrendite für einen Kapitalanleger", f"=IFERROR({A['pb_miete']}*{A['wfl']}*12/{Z['vk']},0)", PCT),
      ("ks_schw", "Nächste Preisschwelle darunter (Suchfilter der Käufer)", f"=FLOOR({Z['vk']},25000)", EUR)]
for i, (k, t, f, fm) in enumerate(KS):
    r = KS0 + i
    sz.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    sz.cell(row=r, column=2, value=t).border = UL; sz.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
    z = sz.cell(row=r, column=5, value=f); z.number_format = fm; z.border = UL
    Z[k] = f"Szenarien!$E${r}"
    sz.row_dimensions[r].height = 28 if len(t) > 60 else 16
sz.cell(row=KS0, column=7, value="Familien kaufen über die Monatsrate: Liegt sie deutlich über der ortsüblichen Miete für ein vergleichbares Haus, "
        "wird der Verkauf zäh. Preise knapp unter einer Schwelle (z. B. 299.000 statt 305.000 €) erscheinen in mehr Suchen.").font = KLEIN_I
sz.merge_cells(start_row=KS0, start_column=7, end_row=KS0 + 3, end_column=12)
sz.cell(row=KS0, column=7).alignment = WRAP


def bar(title, ws, cat, val, r1, r2, w=12.6, h=7):
    ch = BarChart(); ch.title = title; ch.height, ch.width = h, w; ch.legend = None
    ch.add_data(Reference(ws, min_col=val, min_row=r1, max_row=r2), titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=cat, min_row=r1, max_row=r2))
    ch.y_axis.numFmt = '#,##0 "€"'
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.x_axis.tickLblPos = "low"
    return ch


sz.add_chart(bar("Gewinn nach Steuern je Kaufpreis", sz, 2, 10, VT0, VT1, w=16, h=7), f"B{KS0+6}")
sz.freeze_panes = "A4"
setup_print(sz, landscape=True)

# ================================================================ ÜBERSICHT – Inhalte
ub.merge_cells("B2:M2")
ub["B2"] = f"={A['objektart']}&\"  ·  \"&{A['adresse']}"; ub["B2"].font = TITEL; ub.row_dimensions[2].height = 30
ub.merge_cells("B3:M3")
ub["B3"] = f"=\"Fix & Flip  ·  \"&{A['kuerzel']}&IF({A['quelle']}<>\"\",\"  ·  \"&{A['quelle']},\"\")&\"  ·  Stand \"&{A['stand']}&\"  ·  hellblau = Eingabe\""
ub["B3"].font = KLEIN
U = Z["urteil"]
ub.merge_cells("B5:M6")
ub["B5"] = (f"=CHOOSE({U},\"✔  DEAL – die Zahlen passen. Jetzt Zustand prüfen, Angebote einholen, Höchstgebot festlegen.\","
            f"\"⚠  KNAPP – nur mit besserem Preis oder sicherem Verkaufspreis. Höchstgebot beachten.\","
            f"\"✘  KEIN DEAL – zu diesem Preis kein Flip. Nur weiter, wenn der Preis deutlich sinkt.\")")
ub["B5"].font = Font(bold=True, size=14, color="FFFFFF")
ub["B5"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for k, col in ((1, DGRUEN), (2, DGELB), (3, DROT)):
    ub.conditional_formatting.add("B5:M6", FormulaRule(formula=[f"{U}={k}"], fill=col))
for r in (5, 6):
    ub.row_dimensions[r].height = 22
ub.merge_cells("B7:M7")
ub["B7"] = (f"=\"Marge \"&FIXED({Z['marge']}*100,1)&\" % auf die Gesamtkosten  ·  Höchstgebot \"&FIXED({Z['maxkp']},0)&\" €"
            f"\"&IF({Z['abschlag']}>0,\" (\"&FIXED({Z['abschlag']}*100,0)&\" % unter dem Kaufpreis)\",\" – Kaufpreis liegt darunter\")&\"  ·  \"&{A['monate']}&\" Monate\"")
ub["B7"].font = Font(italic=True, size=10, color="374151"); ub["B7"].alignment = CEN


def tile(r, c, label, val, fmt, sub, cf=None):
    for rr in range(r, r + 3):
        ub.merge_cells(start_row=rr, start_column=c, end_row=rr, end_column=c + 2)
        for cc in range(c, c + 3):
            z = ub.cell(row=rr, column=cc); z.fill = CARD
            z.border = Border(left=S_ if cc == c else None, right=S_ if cc == c + 2 else None,
                              top=S_ if rr == r else None, bottom=S_ if rr == r + 2 else None)
    a = ub.cell(row=r, column=c, value=label); a.font = Font(size=9, bold=True, color=GREY); a.alignment = CEN
    b = ub.cell(row=r + 1, column=c, value=val); b.font = Font(size=20, bold=True, color=NAVY); b.alignment = CEN
    if fmt:
        b.number_format = fmt
    s = ub.cell(row=r + 2, column=c, value=sub); s.font = KLEIN; s.alignment = CEN
    if cf:
        cell = f"{L(c)}{r+1}"
        for cond, col in cf:
            ub.conditional_formatting.add(cell, FormulaRule(formula=[cond], font=Font(bold=True, color=col)))


def ampel3(x, name, up=True):
    c, d = T(name, "C"), T(name, "D")
    if up:
        return [(f"{x}>={c}", G), (f"AND({x}<{c},{x}>={d})", Y), (f"{x}<{d}", R_)]
    return [(f"{x}<={c}", G), (f"AND({x}>{c},{x}<={d})", Y), (f"{x}>{d}", R_)]


for r in (9, 13):
    ub.row_dimensions[r].height = 16; ub.row_dimensions[r + 1].height = 30; ub.row_dimensions[r + 2].height = 15
tile(9, 2, "GEWINN NACH STEUERN", f"={Z['gns']}", EUR, f"=\"vor Steuern \"&FIXED({Z['gvs']},0)&\" €\"", ampel3(Z["gns"], TG))
tile(9, 5, "MARGE", f"={Z['marge']}", PCT, f"=\"auf die Gesamtkosten · Ziel \"&FIXED({ZIEL}*100,0)&\" %\"", ampel3(Z["marge"], TM))
tile(9, 8, "RENDITE AUF DEIN GELD", f"={Z['rend']}", PCT, f"=\"pro Jahr · \"&FIXED({Z['kapital']},0)&\" € gebunden\"", ampel3(Z["rend"], TR))
tile(9, 11, "HÖCHSTGEBOT", f"={Z['maxkp']}", EUR,
     f"=IF({Z['abschlag']}>0,FIXED({Z['abschlag']}*100,0)&\" % unter dem Kaufpreis\",\"Kaufpreis liegt darunter\")", ampel3(Z["abschlag"], TA, False))
tile(13, 2, "KAUFPREIS", f"={A['kp']}", EUR, f"=FIXED({Z['kpqm']},0)&\" € pro m²  ·  \"&FIXED({A['wfl']},0)&\" m²\"")
tile(13, 5, "RENOVIERUNG", f"={Z['reno']}", EUR, f"=FIXED({Z['renoqm']},0)&\" € pro m² inkl. \"&FIXED({A['puffer']}*100,0)&\" % Puffer\"")
tile(13, 8, "GESAMTKOSTEN", f"={Z['kosten']}", EUR, f"=\"Darlehen \"&FIXED({Z['dar']},0)&\" €  ·  EK \"&FIXED({Z['ekeinsatz']},0)&\" €\"")
tile(13, 11, "VERKAUFSPREIS", f"={Z['vk']}", EUR, f"=FIXED({A['vkqm']},0)&\" € pro m²\"&IF({A['vergl_san']}>0,\"  ·  Vergleich \"&FIXED({A['vergl_san']},0),\"\")")

sec(ub, 18, "Deine Stellschrauben", 2, 7)
sec(ub, 18, "Rechnung bis zum Verkauf", 9, 13)
ub.cell(row=LEVER_ROW + len(LEVERS), column=2, value="Renovierung im Reiter „Renovierung“, alle weiteren Annahmen im Reiter „Eingaben“.").font = KLEIN_I
CF_ROWS = [("Verkaufspreis", f"={Z['vk']}", False), ("− Kaufpreis", f"=-{A['kp']}", False), ("− Kaufnebenkosten", f"=-{Z['nk']}", False),
           ("− Renovierung inkl. Puffer", f"=-{Z['reno']}", False), ("− Zinsen und Gebühr", f"=-({Z['zinsen']}+{Z['geb']})", False),
           ("− laufende Kosten", f"=-{Z['lfdg']}", False), ("− Verkaufskosten", f"=-{Z['vkk']}", False),
           ("+ gesparte Miete (Live-in)", f"={Z['ersp']}", False), ("→ Gewinn vor Steuern", f"={Z['gvs']}", True),
           ("− Steuer", f"=-{Z['st']}", False), ("→ Gewinn nach Steuern", f"={Z['gns']}", True)]
for i, (t, f, bold) in enumerate(CF_ROWS):
    r = LEVER_ROW + i
    ub.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
    ub.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
    lab = ub.cell(row=r, column=9, value=t); lab.alignment = MID
    z = ub.cell(row=r, column=12, value=f); z.number_format = EUR; z.alignment = RIGHT
    for c in range(9, 14):
        ub.cell(row=r, column=c).fill = SUMF if bold else CARD
        ub.cell(row=r, column=c).border = UL
    if bold:
        lab.font = B; z.font = B
    ub.row_dimensions[r].height = 19

TOPR = 31
sec(ub, TOPR, "Das Wichtigste aus der Analyse", 2, 13, "Details im Reiter „Analyse“")
sec(ub, 37, "Wohin das Geld geht  ·  Was welcher Preis bringt", 2, 13)
ub.add_chart(bar("Verkaufspreis aufgeteilt", be, 2, 3, DR, DR + 6), "B38")
ub.add_chart(bar("Gewinn nach Steuern je Kaufpreis", sz, 2, 10, VT0, VT1), "H38")
setup_print(ub, area="A1:N54")

# ================================================================ ANALYSE
for c, w in zip("ABCDEFG", [2.5, 34, 15, 13, 92, 6, 6]):
    an.column_dimensions[c].width = w
an["B1"] = "Analyse des Flips"; an["B1"].font = TITEL
an.merge_cells("B2:E2")
an["B2"] = "='Übersicht'!B5"
an["B2"].font = Font(bold=True, size=12, color="FFFFFF"); an["B2"].alignment = CEN
for k, col in ((1, DGRUEN), (2, DGELB), (3, DROT)):
    an.conditional_formatting.add("B2:E2", FormulaRule(formula=[f"{U}={k}"], fill=col))
an.row_dimensions[2].height = 26
sec(an, 4, "1  Automatische Prüfung", 2, 5, "✔ gut · ⚠ prüfen · ✘ kritisch · ? erfragen")
for c, t in enumerate(["Prüfpunkt", "Wert", "Bewertung", "Was heißt das für dich?"], 2):
    z = an.cell(row=5, column=c, value=t); z.font = B; z.fill = BAND; z.border = RA


def st3(x, name, up=True):
    c, d = T(name, "C"), T(name, "D")
    return f"=IF({x}>={c},0,IF({x}>={d},1,2))" if up else f"=IF({x}<={c},0,IF({x}<={d},1,2))"


gns, mg, bj, en = Z["gns"], Z["marge"], A["baujahr"], A["energie"]
CHECKS = [
    ("Marge auf die Gesamtkosten", f"={mg}", PCT, st3(mg, TM),
     f"=IF({mg}>={T(TM,'C')},\"Genug Luft für Überraschungen: \"&FIXED({mg}*100,1)&\" % auf die Kosten.\","
     f"\"Nur \"&FIXED({mg}*100,1)&\" % Marge – eine Überraschung bei Bau oder Verkauf frisst den Gewinn. Ziel sind \"&FIXED({T(TM,'C')}*100,0)&\" %.\")"),
    ("Gewinn nach Steuern", f"={gns}", EUR, st3(gns, TG),
     f"=IF({gns}<0,\"Zu diesem Preis machst du Verlust (\"&FIXED({gns},0)&\" €).\",\"Es bleiben \"&FIXED({gns},0)&\" € für \"&{A['monate']}&\" Monate Arbeit und Risiko\"&IF({gns}<{T(TG,'C')},\" – wenig für den Aufwand.\",\".\"))"),
    ("Höchstgebot", f"={Z['maxkp']}", EUR, st3(Z["abschlag"], TA, False),
     f"=IF({Z['maxkp']}<=0,\"Selbst geschenkt erreicht das Objekt die Zielmarge nicht – Renovierung zu teuer für den möglichen Verkaufspreis.\",IF({Z['abschlag']}<=0,\"Der Kaufpreis liegt unter deinem Höchstgebot von \"&FIXED({Z['maxkp']},0)&\" €.\","
     f"\"Für die Zielmarge darfst du höchstens \"&FIXED({Z['maxkp']},0)&\" € zahlen – \"&FIXED({Z['abschlag']}*100,0)&\" % unter dem Kaufpreis. Das ist dein Limit beim Verhandeln.\"))"),
    ("70-%-Regel (Gegenprobe)", f"={Z['r70']}", EUR, f"=IF({A['kp']}<={Z['r70']},0,IF({A['kp']}<={Z['r70']}*1.1,1,2))",
     f"=\"70 % vom Verkaufspreis minus Renovierung ergibt \"&FIXED({Z['r70']},0)&\" € als grobes Höchstgebot\"&IF({A['kp']}<={Z['r70']},\" – passt.\",\" – der Kaufpreis liegt darüber.\")"),
    ("Rendite auf dein Geld", f"={Z['rend']}", PCT, st3(Z["rend"], TR),
     f"=\"Auf dein gebundenes Geld (\"&FIXED({Z['kapital']},0)&\" €) sind das \"&FIXED({Z['rend']}*100,1)&\" % pro Jahr.\""),
    ("Verkaufspreis im Vergleich", f"={A['vkqm']}", EUR,
     f"=IF({A['vergl_san']}<=0,3,IF({A['vkqm']}<={A['vergl_san']},0,IF({A['vkqm']}<={A['vergl_san']}*1.05,1,2)))",
     f"=IF({A['vergl_san']}<=0,\"Vergleichspreis für sanierte Objekte fehlt – beim Gutachterausschuss oder einem Makler erfragen. Der Verkaufspreis entscheidet alles.\","
     f"IF({A['vkqm']}<={A['vergl_san']},\"Dein Verkaufspreis liegt nicht über vergleichbaren sanierten Objekten.\",\"Dein Verkaufspreis liegt \"&FIXED(({A['vkqm']}/{A['vergl_san']}-1)*100,0)&\" % über dem Vergleich – zu optimistisch?\"))"),
    ("Verkaufspreis − 10 %", f"={SZ_VK10}", EUR, f"=IF({SZ_VK10}>=0,0,2)",
     f"=IF({SZ_VK10}>=0,\"Auch mit 10 % weniger beim Verkauf bleibt ein Gewinn (\"&FIXED({SZ_VK10},0)&\" €).\",\"Schon 10 % weniger beim Verkauf bedeuten Verlust (\"&FIXED({SZ_VK10},0)&\" €).\")"),
    ("Renovierung + 20 %", f"={SZ_RENO20}", EUR, f"=IF({SZ_RENO20}>=0,0,2)",
     f"=IF({SZ_RENO20}>=0,\"Auch bei 20 % teurerer Renovierung bleibt ein Gewinn.\",\"Wird die Renovierung 20 % teurer, machst du Verlust – Angebote vor dem Kauf einholen.\")"),
    ("Projekt 3 Monate länger", f"={SZ_M3}", EUR, f"=IF({SZ_M3}>=0,0,2)",
     f"=\"Jeder Monat kostet ca. \"&FIXED({Z['halte_m']},0)&\" € (Zinsen und laufende Kosten).\"&IF({SZ_M3}<0,\" 3 Monate Verzug kippen den Gewinn.\",\"\")"),
    ("Schlechter Fall (alles zusammen)", f"={SZ_ALL}", EUR, f"=IF({SZ_ALL}>=0,0,1)",
     f"=IF({SZ_ALL}>=0,\"Sogar im schlechten Fall bleibt ein Gewinn – robuster Deal.\",\"Im schlechten Fall (Preis − 10 %, Renovierung + 20 %, 3 Monate länger, Zins + 2 %) verlierst du \"&FIXED(-{SZ_ALL},0)&\" €. Halte Reserven bereit.\")"),
    ("Puffer auf die Renovierung", f"={A['puffer']}", PCT, st3(A["puffer"], TP),
     f"=IF({A['puffer']}>={T(TP,'C')},\"Ausreichender Puffer.\",\"Puffer unter \"&FIXED({T(TP,'C')}*100,0)&\" % – bei Altbauten kommt fast immer etwas dazu.\")"),
    ("Projektdauer", f"={A['monate']}", "0", st3(A["monate"], TD, False),
     f"=IF({A['monate']}<=6,\"Kurzes Projekt – wenig Zins- und Marktrisiko.\",\"Plane realistisch: Notar und Übergabe 1–2 Monate, Bau, dann 2–4 Monate bis zum Geld vom Käufer.\")"),
    ("Finanzierung", f"={Z['fquote']}", PCT, st3(Z["fquote"], TF, False),
     f"=IF({Z['fquote']}<=0.8,\"Solide Finanzierung – gute Chancen bei der Bank.\",IF({Z['fquote']}<=1,\"Hohe Finanzierung: Die Bank will einen Sanierungsplan mit Kosten und deinen Verkaufspreis begründet sehen.\","
     f"\"Auch die Nebenkosten müssten finanziert werden – das machen kaum Banken. Mehr Eigenkapital oder Partner einplanen.\"))"),
    ("Plan B: Vermieten", f"={Z['pb_cf']}", EUR, st3(Z["pb_cf"], TB),
     f"=IF({Z['pb_cf']}>=0,\"Notfalls vermieten trägt sich (\"&FIXED({Z['pb_cf']},0)&\" € im Monat vor Steuern).\",\"Vermieten als Notlösung kostet dich \"&FIXED(-{Z['pb_cf']},0)&\" € im Monat – der Verkauf muss klappen.\")"),
    ("Baujahr", f"={bj}", "0", f"=IF({bj}=0,3,IF({bj}<1950,1,IF({bj}<1995,1,0)))",
     f"=IF({bj}=0,\"Baujahr unbekannt – erfragen.\",IF({bj}<1950,\"Altbau: Balken, Feuchte, Leitungen und Elektrik bergen Überraschungen – Gutachter mitnehmen und 20 % Puffer.\","
     f"IF({bj}<1995,\"Schadstoffe möglich (Asbest in Platten, Kleber, Putz; alte Mineralwolle) – vor dem Abriss prüfen lassen, Entsorgung ist teuer.\",\"Jüngeres Gebäude – weniger Überraschungen.\")))"),
    ("Energieklasse", f"=IF({en}=\"\",\"?\",{en})", None,
     f"=IF({en}=\"\",3,IF(OR({en}=\"F\",{en}=\"G\",{en}=\"H\"),1,0))",
     f"=IF({en}=\"\",\"Energieausweis anfordern.\",IF(OR({en}=\"F\",{en}=\"G\",{en}=\"H\"),\"Schlechte Klasse: GEG-Pflichten nach dem Kauf (z. B. oberste Geschossdecke, Rohrdämmung) einplanen. Chance: Nach energetischer Sanierung steigt der Verkaufspreis.\","
     f"\"Energieklasse in Ordnung.\"))"),
    ("Bei Übergabe", f"={A['zustand']}", None, f"=IF({A['zustand']}=\"vermietet\",2,IF({A['zustand']}=\"leer\",0,1))",
     f"=IF({A['zustand']}=\"vermietet\",\"Vermietet: Du kannst nicht sanieren und nicht leer verkaufen – ohne Auszug des Mieters kein Flip.\","
     f"IF({A['zustand']}=\"leer\",\"Leer – du kannst sofort nach der Übergabe loslegen.\",\"Der Verkäufer wohnt noch darin: Übergabetermin fest im Kaufvertrag vereinbaren.\"))"),
    ("Steuer", f"={Z['st']}", EUR, f"=IF(AND({LIVE},{A['monate']}<24),2,0)",
     f"=IF({LIVE},IF({A['monate']}<24,\"Live-in ist nur steuerfrei, wenn du im Verkaufsjahr und den zwei Jahren davor selbst darin wohnst – plane mindestens ca. 24 Monate.\",\"Live-in: Verkauf steuerfrei, weil du selbst darin wohnst.\"),"
     f"\"Der Gewinn wird mit deinem Steuersatz versteuert (\"&FIXED({Z['st']},0)&\" €). Mehr als 3 Verkäufe in 5 Jahren gelten als gewerblicher Grundstückshandel (dann auch Gewerbesteuer).\")"),
    ("Eigentümergemeinschaft", f"={A['weg']}", None, f"=IF({A['weg']}=\"Ja\",1,0)",
     f"=IF({A['weg']}=\"Ja\",\"Wohnung: Fenster, Leitungen und Wohnungstür sind oft Gemeinschaftseigentum – Arbeiten daran brauchen einen Beschluss. Teilungserklärung und Protokolle lesen.\",\"Ganzes Haus – du entscheidest allein.\")"),
]
CK0 = 6
for i, (t, v, f, st, txt) in enumerate(CHECKS):
    r = CK0 + i
    an.cell(row=r, column=2, value=t).alignment = WRAP
    z = an.cell(row=r, column=3, value=v); z.alignment = Alignment(horizontal="right", vertical="top")
    if f:
        z.number_format = f
    an.cell(row=r, column=7, value=st)
    d = an.cell(row=r, column=4, value=f"=CHOOSE(G{r}+1,\"✔ gut\",\"⚠ prüfen\",\"✘ kritisch\",\"? erfragen\")")
    d.alignment = Alignment(horizontal="center", vertical="top")
    e = an.cell(row=r, column=5, value=txt); e.alignment = WRAP
    an.cell(row=r, column=6, value=f"=CHOOSE(G{r}+1,0,2,3,1)*100+{100-i}")
    for c in range(2, 6):
        an.cell(row=r, column=c).border = RA
    an.row_dimensions[r].height = 31
CK1 = CK0 + len(CHECKS) - 1
for k, col in ((0, GRUEN), (1, GELB), (2, ROT), (3, GRAU_A)):
    an.conditional_formatting.add(f"D{CK0}:D{CK1}", FormulaRule(formula=[f"$G{CK0}={k}"], fill=col))
for c in "FG":
    an.column_dimensions[c].hidden = True

for k in range(1, 5):
    r = TOPR + k
    key = f"LARGE(Analyse!$F${CK0}:$F${CK1},{k})"
    m = f"MATCH({key},Analyse!$F${CK0}:$F${CK1},0)"
    ub.merge_cells(start_row=r, start_column=3, end_row=r, end_column=13)
    ic = ub.cell(row=r, column=2, value=f"=IF({key}<100,IF({k}=1,\"✔\",\"\"),LEFT(INDEX(Analyse!$D${CK0}:$D${CK1},{m}),1))")
    ic.font = Font(bold=True, size=13); ic.alignment = CEN
    tx = ub.cell(row=r, column=3, value=f"=IF({key}<100,IF({k}=1,\"Keine kritischen Punkte gefunden – trotzdem Zustand und Verkaufspreis prüfen.\",\"\"),"
                                       f"INDEX(Analyse!$B${CK0}:$B${CK1},{m})&\": \"&INDEX(Analyse!$E${CK0}:$E${CK1},{m}))")
    tx.alignment = Alignment(wrap_text=True, vertical="center"); tx.font = Font(size=10)
    for c in range(2, 14):
        ub.cell(row=r, column=c).fill = CARD; ub.cell(row=r, column=c).border = UL
    ub.row_dimensions[r].height = 30
    for sym, col in (("✘", R_), ("⚠", Y), ("?", GREY), ("✔", G)):
        ub.conditional_formatting.add(f"B{r}", FormulaRule(formula=[f"B{r}=\"{sym}\""], font=Font(bold=True, color=col)))

r = CK1 + 2
sec(an, r, "2  Einschätzung zu diesem Objekt", 2, 5, "hellblau = eigene Notizen möglich")
r += 1


def note_row(r, label, text, per_line=120):
    if label:
        an.cell(row=r, column=2, value=label).font = Font(bold=True, color=NAVY)
    an.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
    z = an.cell(row=r, column=3, value=text); z.alignment = WRAP; z.fill = BLAU
    an.row_dimensions[r].height = 15 * (len(text) // per_line + 1) + 3


note_row(r, "Fazit", OV.get("_fazit", "Noch keine Einschätzung – hier eigene Notizen eintragen."), 115)
r += 1
for title, key, icon in (("Chancen", "_chancen", "+"), ("Probleme und Fallen", "_probleme", "−")):
    for j, it in enumerate(OV.get(key) or ["(eigene Notizen)"]):
        note_row(r, title if j == 0 else None, f"{icon}  {it}")
        r += 1

r += 1
sec(an, r, "3  Typische Fallen beim Fix & Flip – und wie du dich schützt", 2, 5)
r += 1
an.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
for c, t in ((2, "Falle"), (5, "So schützt du dich")):
    an.cell(row=r, column=c, value=t).font = B
for c in range(2, 6):
    an.cell(row=r, column=c).fill = BAND
r += 1
FALLEN = [
    ("Verkaufspreis zu optimistisch", "Mit verkauften Objekten rechnen, nicht mit Angebotspreisen: Gutachterausschuss, Makler vor Ort, eigene Beobachtung. Vor dem Kauf eine Maklerbewertung „nach Sanierung“ einholen."),
    ("Renovierung teurer als gedacht", "Vor dem Kauf mit Handwerkern besichtigen und schriftliche Angebote holen. Puffer 15–20 % – bei Altbau und Feuchte eher 20 %."),
    ("Bauzeit länger als geplant", "Handwerker vor dem Notartermin fest einplanen, Material früh bestellen. Jeder Monat kostet Zinsen und laufende Kosten."),
    ("Versteckte Schäden", "Bausachverständigen mitnehmen (ca. 500–800 €): Feuchte, Hausschwamm, Holzbock, Risse, Dach, Elektrik. Auf frisch gestrichene Stellen achten."),
    ("Schadstoffe", "Bei Baujahr vor 1995: Asbest (Platten, Kleber, Putz), alte Mineralwolle, teerhaltige Kleber. Probe vor dem Abriss, Entsorgung kostet."),
    ("GEG-Pflichten nach dem Kauf", "Neue Eigentümer müssen innerhalb von 2 Jahren u. a. die oberste Geschossdecke dämmen und Rohre dämmen; alte Konstanttemperaturkessel tauschen."),
    ("Genehmigungen fehlen", "Bauakte einsehen: Sind Anbau, Dachausbau, Kellerwohnraum genehmigt? Grundriss-Änderungen und Fenstervergrößerungen können genehmigungspflichtig sein. Denkmalschutz prüfen."),
    ("Vorfälligkeitsentschädigung", "Für einen Flip variable Darlehen oder kurze Bindung mit Sondertilgung vereinbaren – sonst kostet der frühe Verkauf extra."),
    ("Versicherung bei Leerstand und Baustelle", "Gebäudeversicherung über Leerstand und Umbau informieren, Bauherrenhaftpflicht abschließen, Baustelle gegen Diebstahl sichern."),
    ("Haftung beim Verkauf", "Gewährleistungsausschluss in den Kaufvertrag. Bekannte Mängel offen benennen und dokumentieren – Verschweigen ist arglistig."),
    ("Steuer und gewerblicher Grundstückshandel", "Privat: Gewinn innerhalb von 10 Jahren steuerpflichtig. Mehr als 3 Verkäufe in 5 Jahren = gewerblich (Gewerbesteuer). Ab dem 2.–3. Flip mit dem Steuerberater über eine GmbH sprechen."),
    ("Eigenleistung überschätzt", "Deine Stunden ehrlich planen – Abende und Wochenenden über Monate. Was du nicht schaffst, verlängert das Projekt."),
    ("Markt dreht während des Projekts", "Steigende Zinsen senken, was Käufer zahlen können. Projekt kurz halten und Plan B (Vermieten) durchrechnen."),
    ("Unter Zeitdruck gekauft", "Höchstgebot vorher festlegen und nicht darüber gehen. Ein Deal, der nur mit Glück funktioniert, ist keiner."),
]
for t, s in FALLEN:
    an.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    a = an.cell(row=r, column=2, value=t); a.alignment = WRAP; a.font = Font(bold=True, color=NAVY)
    b = an.cell(row=r, column=5, value=s); b.alignment = WRAP
    for c in range(2, 6):
        an.cell(row=r, column=c).border = UL
    an.row_dimensions[r].height = 15 * (len(s) // 95 + 1) + 3
    r += 1

r += 1
sec(an, r, "4  Tipps für Einkauf, Bau und Verkauf", 2, 5)
r += 1
TIPPS = [
    "Der Gewinn entsteht im Einkauf: Höchstgebot aus der Übersicht ist dein Limit – darüber wird nicht geboten.",
    "Begründe dein Angebot mit Zahlen: Kostenvoranschläge, Mängelliste vom Gutachter, Energieklasse.",
    "Lange inserierte Objekte, Erbengemeinschaften und leere Häuser haben oft den größten Verhandlungsspielraum.",
    "Saniere für die Käufer im Ort: helle, neutrale Böden und Wände, ein gutes Bad, saubere Elektrik – keine Luxusausstattung.",
    "Fotos vorher, während und nachher – sie verkaufen das Ergebnis und belegen die Arbeiten.",
    "Verkaufspreis knapp unter einer Schwelle ansetzen (z. B. 299.000 statt 305.000 €) – so erscheinst du in mehr Suchen.",
]
for t in TIPPS:
    an.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    z = an.cell(row=r, column=2, value="•  " + t); z.alignment = WRAP
    an.row_dimensions[r].height = 17
    r += 1
an.cell(row=r + 1, column=2, value="Keine Steuer-, Rechts- oder Finanzberatung – im Zweifel Steuerberater oder Notar fragen.").font = KLEIN_I
an.freeze_panes = "A4"
setup_print(an)

# ================================================================ TEXTBAUSTEINE
for c, w in zip("ABCDEFGHI", [2.5, 5, 26, 7, 7, 100, 7, 8, 12]):
    tb.column_dimensions[c].width = w
tb["B1"] = "Textbausteine für die Nachricht"; tb["B1"].font = TITEL
tb["B2"] = ("Spalte „Text“ darfst du frei ändern. „Aktiv“ entscheidet automatisch (1 = kommt in die Nachricht). "
            "„Frage“ = 1 bekommt eine Nummer. Leerzeile = ein Leerzeichen.")
tb["B2"].font = KLEIN_I
for c, t in enumerate(["Nr", "Wann?", "Aktiv", "Frage", "Text", "Zeile", "Frage-Nr", "fertig"], 2):
    z = tb.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
ob, ort, weg = A["objektart"], A["ort"], f"{A['weg']}=\"Ja\""
OBJ = f"IF({weg},\"die Wohnung\",\"das Haus\")"
SPACE = " "
BAUST = [
    ("immer", 1, 0, f"=\"Hallo \"&{A['ansprech']}&\",\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, f"=\"ich habe Ihre Anzeige gesehen (\"&{ob}&\" in \"&{ort}&\") und interessiere mich ernsthaft dafür. Ich renoviere ältere Häuser und "
                    f"Wohnungen mit viel Eigenleistung und suche gerade ein neues Projekt hier in der Gegend. Damit ich das Objekt gut einschätzen kann, "
                    f"hätte ich vorab ein paar Fragen:\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 1, f"=\"Seit wann steht \"&{OBJ}&\" zum Verkauf, und ist \"&IF({weg},\"sie\",\"es\")&\" zurzeit bewohnt oder leer?\""),
    ("immer", 1, 1, "Was wurde in den letzten Jahren erneuert – zum Beispiel Dach, Fenster, Heizung, Elektrik oder Wasserleitungen – und wann ungefähr?"),
    ("immer", 1, 1, "Wie alt ist die Heizung, und gibt es einen Energieausweis?"),
    ("immer", 1, 1, "Sind Ihnen Mängel bekannt, zum Beispiel Feuchtigkeit im Keller, Schimmel, Wasserschäden oder Risse?"),
    ("wenn Baujahr unbekannt", f"=IF({A['baujahr']}=0,1,0)", 1, f"=\"In welchem Jahr wurde \"&{OBJ}&\" gebaut?\""),
    ("wenn Baujahr vor 1995", f"=IF(AND({A['baujahr']}>0,{A['baujahr']}<1995),1,0)", 1,
     "Wissen Sie, ob irgendwo asbesthaltige Materialien verbaut sind (zum Beispiel Dach- oder Fassadenplatten, Bodenbeläge)?"),
    ("wenn WEG", f"=IF({weg},1,0)", 1, "Wie hoch ist das Hausgeld, gibt es Sonderumlagen, und stehen in der Gemeinschaft größere Arbeiten an?"),
    ("wenn WEG", f"=IF({weg},1,0)", 1, "Gibt es in der Teilungserklärung Einschränkungen, wenn ich in der Wohnung Bad, Böden und Leitungen erneuern möchte?"),
    ("wenn Haus", f"=IF({weg},0,1)", 1, "Gibt es Grundrisse und die Bauakte – und sind Anbauten oder ausgebaute Dach- und Kellerräume genehmigt?"),
    ("immer", 1, 1, "Wäre eine zweite Besichtigung zusammen mit einem Handwerker möglich, damit ich die Kosten richtig einschätzen kann?"),
    ("immer", 1, 1, f"=\"Warum möchten Sie \"&{OBJ}&\" verkaufen, und bis wann soll der Verkauf abgeschlossen sein? Beim Übergabetermin bin ich flexibel.\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, f"=\"Wenn Sie die Unterlagen griffbereit haben, würde ich mich außerdem über den Energieausweis, Grundrisse mit Wohnflächen und einen Grundbuchauszug freuen\""
                    f"&IF({weg},\", dazu Wirtschaftsplan, Hausgeldabrechnung und die letzten Protokolle der Eigentümerversammlung\",\"\")&\". Das muss aber nicht sofort sein.\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, "Wann würde es Ihnen für eine Besichtigung passen? Ich bin zeitlich flexibel. Gern können Sie mich auch einfach kurz anrufen, falls das unkomplizierter ist."),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, "Vielen Dank, dass Sie sich die Zeit für meine Fragen nehmen. Ich freue mich auf Ihre Antwort und wünsche Ihnen bis dahin eine schöne Woche!"),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, "Herzliche Grüße"),
    ("immer", 1, 0, f"={A['meinname']}"),
    ("immer", 1, 0, f"={A['telefon']}"),
]
TB0 = 5
for i, (wann, akt, frage, text) in enumerate(BAUST):
    r = TB0 + i
    tb.cell(row=r, column=2, value=i + 1).font = KLEIN
    tb.cell(row=r, column=3, value=wann).font = KLEIN
    tb.cell(row=r, column=4, value=akt)
    tb.cell(row=r, column=5, value=frage)
    t = tb.cell(row=r, column=6, value=text); t.fill = BLAU; t.alignment = WRAP
    tb.cell(row=r, column=7, value=f"=D{r}" if i == 0 else f"=G{r-1}+D{r}")
    tb.cell(row=r, column=8, value=f"=D{r}*E{r}" if i == 0 else f"=H{r-1}+D{r}*E{r}")
    tb.cell(row=r, column=9, value=f"=IF(D{r}=1,IF(E{r}=1,H{r}&\". \"&F{r},F{r}),\"\")")
TB1 = TB0 + len(BAUST) - 1
tb.column_dimensions["I"].hidden = True
setup_print(tb, landscape=True)

# ================================================================ NACHRICHT
na.column_dimensions["A"].width = 2.5
na.column_dimensions["B"].width = 105
na["B1"] = "Nachricht an Verkäufer oder Makler"; na["B1"].font = TITEL
NMAX = 30
na["B2"] = (f"Fertig zum Kopieren: Zellen B5 bis B{4+NMAX} markieren → kopieren → in E-Mail oder Portal einfügen. Die Fragen passen sich dem Objekt an "
            "(Haus oder Wohnung, Baujahr). Namen im Reiter „Eingaben“ (Abschnitt 8), Texte im Reiter „Textbausteine“ ändern.")
na["B2"].font = KLEIN_I; na["B2"].alignment = WRAP; na.row_dimensions[2].height = 28
sec(na, 4, "Deine Nachricht", 2, 2)
for k in range(1, NMAX + 1):
    r = 4 + k
    z = na.cell(row=r, column=2, value=f"=IFERROR(INDEX(Textbausteine!$I${TB0}:$I${TB1},MATCH({k},Textbausteine!$G${TB0}:$G${TB1},0)),\"\")")
    z.alignment = Alignment(wrap_text=True, vertical="top")
r = 6 + NMAX
sec(na, r, "Bevor du abschickst", 2, 2)
for i, t in enumerate(["Nur Fragen stellen, die die Anzeige nicht schon beantwortet.",
                       "Kein Preisangebot in der ersten Nachricht – erst Besichtigung, Handwerker und Höchstgebot.",
                       "Nicht verraten, was du nach der Sanierung verlangen willst.",
                       "Antworten im Reiter „Eingaben“ bzw. „Renovierung“ nachtragen – die Rechnung passt sich an."]):
    z = na.cell(row=r + 1 + i, column=2, value="•  " + t); z.alignment = WRAP; z.font = Font(size=10)
setup_print(na)

# ================================================================ CHECKLISTE
for c, w in zip("ABCDE", [2.5, 44, 14, 80, 24]):
    cl.column_dimensions[c].width = w
cl["B1"] = "Checkliste vor dem Kauf"; cl["B1"].font = TITEL
cl["B2"] = "Status per Auswahlliste setzen. Erst ein verbindliches Angebot, wenn alles „geprüft“ ist."; cl["B2"].font = KLEIN_I
for c, t in enumerate(["Unterlage / Prüfung", "Status", "Worauf achten?", "Notiz"], 2):
    z = cl.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
STV = dv(cl, "st", '"offen,angefragt,erhalten,geprüft,nicht nötig"')
UNTERL = [
    ("Exposé, Grundrisse, Wohnflächenberechnung", "Stimmt die Fläche? Was lässt sich am Grundriss verbessern?"),
    ("Energieausweis", "Klasse, Heizung, Alter – GEG-Pflichten nach dem Kauf"),
    ("Grundbuchauszug", "Abt. II: Wegerecht, Nießbrauch, Vorkaufsrecht, Zwangsversteigerungsvermerk"),
    ("Bauakte und Genehmigungen (Bauamt)", "Anbauten, Dachausbau, Kellerräume genehmigt? Denkmalschutz?"),
    ("Baulastenverzeichnis und Bodenrichtwert", "Baulasten; Bodenwert über BORIS Niedersachsen"),
    ("Besichtigung mit Bausachverständigem", "Feuchte, Holz, Dach, Elektrik, Leitungen, Risse – schriftlicher Kurzbericht"),
    ("Schadstoff-Check (bei Baujahr vor 1995)", "Asbest, alte Mineralwolle, teerhaltige Kleber – Probe vor Abriss"),
    ("Angebote der Handwerker", "Mindestens für die großen Posten (Bad, Elektrik, Heizung, Fenster) schriftlich"),
    ("Verkaufspreis abgesichert", "Verkaufte Vergleichsobjekte (Gutachterausschuss) oder Bewertung eines Maklers „nach Sanierung“"),
    ("Finanzierungszusage der Bank", "Projektfinanzierung ohne Vorfälligkeitsentschädigung, Auszahlung nach Baufortschritt"),
    ("Versicherungen", "Gebäudeversicherung (Leerstand/Umbau melden), Bauherrenhaftpflicht"),
    ("Zeitplan und Handwerker-Termine", "Wer macht was wann? Was machst du selbst?"),
    ("Kaufvertragsentwurf", "14 Tage Prüfzeit; Übergabetermin, Gewährleistungsausschluss, Inventar separat"),
]
if WEG_PY:
    UNTERL[4:4] = [("Teilungserklärung, Protokolle, Wirtschaftsplan", "Was ist Gemeinschaftseigentum? Sonderumlagen? Dürfen Leitungen und Fenster getauscht werden?")]
for i, (t, w) in enumerate(UNTERL):
    r = 5 + i
    cl.cell(row=r, column=2, value=t).alignment = WRAP
    s = cl.cell(row=r, column=3, value="offen"); s.fill = BLAU; STV.add(s.coordinate); s.alignment = CEN
    cl.cell(row=r, column=4, value=w).alignment = WRAP
    cl.cell(row=r, column=5).fill = BLAU
    for c in range(2, 6):
        cl.cell(row=r, column=c).border = RA
    cl.row_dimensions[r].height = 30
r1, r2 = 5, 5 + len(UNTERL) - 1
cl.conditional_formatting.add(f"C{r1}:C{r2}", FormulaRule(formula=[f'C{r1}="geprüft"'], fill=GRUEN))
cl.conditional_formatting.add(f"C{r1}:C{r2}", FormulaRule(formula=[f'C{r1}="erhalten"'], fill=GELB))
cl.conditional_formatting.add(f"C{r1}:C{r2}", FormulaRule(formula=[f'C{r1}="angefragt"'], fill=F("FDE9D9")))
cl.cell(row=r2 + 2, column=2, value="Fortschritt").font = B
p = cl.cell(row=r2 + 2, column=3, value=f"=(COUNTIF(C{r1}:C{r2},\"geprüft\")+COUNTIF(C{r1}:C{r2},\"nicht nötig\"))/ROWS(C{r1}:C{r2})")
p.number_format = "0%"; p.font = B; p.alignment = CEN
setup_print(cl, landscape=True)

# ================================================================ BANKGESPRÄCH
bk.column_dimensions["A"].width = 2.5; bk.column_dimensions["B"].width = 50; bk.column_dimensions["C"].width = 24
bk["B1"] = "Projektübersicht für das Bankgespräch"; bk["B1"].font = TITEL
bk["B2"] = f'="Fix & Flip  ·  "&{A["objektart"]}&"  ·  "&{A["adresse"]}'; bk["B2"].font = B
BK = [("h", "Objekt"), ("Wohnfläche", f"={A['wfl']}", '0.0 "m²"'), ("Grundstück", f"={A['grund']}", '0 "m²"'),
      ("Baujahr", f"={A['baujahr']}", "0"), ("Energieklasse", f"=IF({A['energie']}=\"\",\"–\",{A['energie']})", None),
      ("h", "Projekt"), ("Kaufpreis", f"={A['kp']}", EUR), ("Kaufnebenkosten", f"={Z['nk']}", EUR),
      ("Renovierung inkl. Puffer", f"={Z['reno']}", EUR), ("Investition", f"={Z['inv']}", EUR),
      ("Projektdauer", f"={A['monate']}", '0 "Monate"'),
      ("h", "Finanzierung"), ("Eigenkapital", f"={Z['ekeinsatz']}", EUR), ("Darlehen", f"={Z['dar']}", EUR),
      ("Darlehen ÷ (Kaufpreis + Renovierung)", f"={Z['fquote']}", PCT), ("Zinsen und Gebühren im Projekt", f"={Z['zinsen']}+{Z['geb']}", EUR),
      ("h", "Verkauf"), ("Verkaufspreis", f"={Z['vk']}", EUR), ("Verkaufspreis je m²", f"={A['vkqm']}", EUR),
      ("Vergleichspreis saniert je m²", f"=IF({A['vergl_san']}>0,{A['vergl_san']},\"–\")", EUR),
      ("Gewinn vor Steuern", f"={Z['gvs']}", EUR), ("Marge auf die Gesamtkosten", f"={Z['marge']}", PCT),
      ("Gewinn bei 10 % niedrigerem Verkaufspreis (vor Steuern)", f"=Szenarien!$I${WW0+2}", EUR),
      ("h", "Plan B: Vermietung"), ("Kaltmiete pro Monat", f"={Z['pb_km']}", EUR),
      ("Kapitaldienstdeckung (Kaltmiete ÷ Rate)", f"=IFERROR({Z['pb_km']}/-{Z['pb_rate']},0)", "0.00"),
      ("Cashflow vor Steuern pro Monat", f"={Z['pb_cf']}", EUR)]
rr = 4
for it in BK:
    if it[0] == "h":
        rr += 1 if rr > 4 else 0
        sec(bk, rr, it[1], 2, 3)
    else:
        bk.cell(row=rr, column=2, value=it[0]).border = UL
        z = bk.cell(row=rr, column=3, value=it[1]); z.border = UL; z.alignment = Alignment(horizontal="right")
        if it[2]:
            z.number_format = it[2]
    rr += 1
setup_print(bk)

wb.active = 0
wb.save(OUT)
print("ok", OUT)

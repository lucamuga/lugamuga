"""Kalkulations-Cockpit (Version 2) – Buy & Hold für Wohnungen und Häuser.

Schalter „Eigentümergemeinschaft (WEG)?“: Nein = ganzes Haus (kein Hausgeld, Fragen, Fallen
und Checkliste für Häuser). Baujahr ≥ Kaufjahr − 1 gilt als Neubau (eigene Fragen und Fallen).

Reiter:
  Übersicht      – Ampel-Urteil, Kennzahlen-Kacheln, Stellschrauben, Cashflow, wichtigste Hinweise, Diagramme
  Eingaben       – alle weiteren Annahmen, je ein Wert, mit sichtbarem Hinweis/Quelle
  Berechnung     – alle Zwischenergebnisse nachvollziehbar
  Jahr für Jahr  – 30 Jahre (Motor der Rechnung)
  Verkauf        – was beim Verkauf übrig bleibt, Vergleich der Haltedauer
  Analyse        – automatische Prüfung (Ampel), Einschätzung zum Objekt, Fallen und Tipps
  Nachricht      – fertige, freundliche Nachricht an Verkäufer/Makler (passt sich dem Objekt an)
  Checkliste     – Unterlagen mit Status
  Bankgespräch   – druckfertige Übersicht
  Textbausteine  – Bausteine der Nachricht (änderbar)
  Einstellungen  – Ampel-Schwellen

Alles mit Formeln, kein Blattschutz. Hellblaue Felder sind Eingaben.
Aufruf: python3 kalkulations_cockpit.py AUSGABE_roh.xlsx [werte.json]
Danach: python3 excel_werte_speichern.py AUSGABE_roh.xlsx ZIEL.xlsx

Optionale JSON-Schlüssel neben den Eingaben: _fazit (Text), _chancen, _probleme (Listen), _stand.
"""
import datetime
import json
import sys

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
OV = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else {}
WEG_PY = str((OV.get("weg") or ["Ja"])[0]) == "Ja"
NB_PY = int((OV.get("baujahr") or [1964])[0] or 0) >= int((OV.get("kaufjahr") or [2027])[0]) - 1

# ---------------------------------------------------------------- Stil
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
EUR, EUR2 = '#,##0 "€";[Red]-#,##0 "€"', '#,##0.00 "€";[Red]-#,##0.00 "€"'
PCT, PCT2 = "0.0%", "0.00%"

wb = openpyxl.Workbook()
ub = wb.active; ub.title = "Übersicht"
ei = wb.create_sheet("Eingaben")
be = wb.create_sheet("Berechnung")
jt = wb.create_sheet("Jahr für Jahr")
vs = wb.create_sheet("Verkauf")
an = wb.create_sheet("Analyse")
na = wb.create_sheet("Nachricht")
cl = wb.create_sheet("Checkliste")
bk = wb.create_sheet("Bankgespräch")
tb = wb.create_sheet("Textbausteine")
es = wb.create_sheet("Einstellungen")
TABS = {ub: NAVY, ei: ACC, be: "9DC3E6", jt: "9DC3E6", vs: "9DC3E6", an: "C62828", na: "2E7D32", cl: "2E7D32",
        bk: "A6A6A6", tb: "A6A6A6", es: "A6A6A6"}
for ws, c in TABS.items():
    ws.sheet_properties.tabColor = c
    if ws not in (jt, tb):
        ws.sheet_view.showGridLines = False

ref = lambda ws, r, c: f"'{ws.title}'!${L(c)}${r}"
A, Z = {}, {}          # Eingaben / Ergebnisse -> voll qualifizierte Zellbezüge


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
for r in range(1, 54):
    for c in range(2, 14):
        ub.cell(row=r, column=c).fill = BG

LEVER_ROW = 19
LEVERS = [("kp", "Kaufpreis", "€", 100000, EUR, "Angebotspreis – oder dein Verhandlungsziel"),
          ("miete", "Kaltmiete heute", "€/m²", 7.3, EUR2, "aktuelle Kaltmiete je m² Wohnfläche"),
          ("ekin", "Dein Eigenkapital", "€", 20000, EUR, "Darlehen = Gesamtinvestition − Eigenkapital"),
          ("z1", "Sollzins", "%", 0.044, PCT2, "Zinsbindung und Anschlusszins: Reiter „Eingaben“"),
          ("t1", "Anfängliche Tilgung", "%", 0.02, PCT2, ""),
          ("halte", "Betrachtung nach … Jahren", "Jahre", 15, "0", "1–30; Verkauf nach mehr als 10 Jahren steuerfrei"),
          ("verkauf", "Am Ende verkaufen?", "Ja/Nein", "Ja", None, "Nein = du behältst die Immobilie im Bestand (kein Makler, keine Verkaufssteuer)")]
LEVER_HINT = {}
for i, (k, t, e, d, f, h) in enumerate(LEVERS):
    r = LEVER_ROW + i
    v, h = ov(k, d, h)
    ub.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    lab = ub.cell(row=r, column=2, value=t); lab.alignment = MID
    z = ub.cell(row=r, column=6, value=v); z.fill, z.border, z.font = BLAU, RA, Font(bold=True, color=NAVY)
    if f:
        z.number_format = f
    z.alignment = Alignment(horizontal="right", vertical="center")
    ub.cell(row=r, column=7, value=e).font = KLEIN
    for c in range(2, 8):
        if c != 6:
            ub.cell(row=r, column=c).fill = CARD
            ub.cell(row=r, column=c).border = UL
    ub.row_dimensions[r].height = 19
    A[k] = ref(ub, r, 6)
    LEVER_HINT[k] = h
VKDV = DataValidation(type="list", formula1='"Ja,Nein"', allow_blank=False); ub.add_data_validation(VKDV)
VKDV.add(A["verkauf"].split("!")[1].replace("$", ""))
VKJ = f"{A['verkauf']}=\"Ja\""

# ================================================================ EINGABEN
for c, w in zip("ABCDE", [2.5, 42, 17, 10, 78]):
    ei.column_dimensions[c].width = w
ei["B1"] = "Eingaben"; ei["B1"].font = TITEL
ei["B2"] = "Hellblaue Felder ändern – alles andere rechnet sich. Die wichtigsten Stellschrauben stehen auf der „Übersicht“."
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
    return z


def lever_show(k, label, unit, fmt):
    r = ER[0]
    ei.cell(row=r, column=2, value=label).border = UL
    z = ei.cell(row=r, column=3, value=f"={A[k]}"); z.fill, z.border, z.font = GRAUF, RA, Font(italic=True, color=GREY)
    if fmt:
        z.number_format = fmt
    ei.cell(row=r, column=4, value=unit).font = KLEIN
    ei.cell(row=r, column=4).border = UL
    hz = ei.cell(row=r, column=5, value="→ auf der Übersicht ändern (Stellschraube)" + (f" · {LEVER_HINT[k]}" if LEVER_HINT.get(k) else ""))
    hz.font = KLEIN_I; hz.border = UL
    ER[0] = r + 1


JN = dv(ei, "jn", '"Ja,Nein"')
VM = dv(ei, "vm", '"Ja,Nein,wird frei"')
SA = dv(ei, "sa", '"Aktivieren,Sofort absetzen"')
EN = dv(ei, "en", '"A+,A,B,C,D,E,F,G,H"')

esec("1  Objekt")
inp("objektart", "Art der Immobilie", "", "Eigentumswohnung")
inp("adresse", "Adresse / Lage", "", "Musterstraße 1, 49401 Damme")
inp("ort", "Ort", "", "Damme")
inp("kuerzel", "Kürzel", "", "OBJ01")
inp("quelle", "Anzeige / Quelle", "", "", None, "z. B. ImmoScout-Nr. oder Link")
inp("stand", "Stand der Kalkulation", "", OV.get("_stand", datetime.date.today().strftime("%d.%m.%Y")))
inp("kaufjahr", "Kaufjahr", "", 2027, "0", "für die Jahreszahlen im Verlauf")
inp("wfl", "Wohnfläche", "m²", 80, "0.0")
inp("baujahr", "Baujahr", "", 1964, "0", "0 = unbekannt · ab Kaufjahr − 1 = Neubau")
inp("energie", "Energieklasse", "", "", None, "aus dem Energieausweis; leer = unbekannt", EN)
inp("vermietet", "Vermietet?", "", "Ja", None, "Ja / Nein / wird frei", VM)
inp("ferien", "Ferien- oder Kuranlage?", "", "Nein", None, "Ja = Dauerwohnen und Finanzierung extra prüfen", JN)
inp("weg", "Teil einer Eigentümergemeinschaft (WEG)?", "", "Ja", None, "Ja = Eigentumswohnung · Nein = ganzes Haus (kein Hausgeld; Dach, Heizung & Co. zahlst du allein)", JN)
WEGJ = f"{A['weg']}=\"Ja\""
NBJ = f"AND({A['baujahr']}>0,{A['baujahr']}>={A['kaufjahr']}-1)"
inp("vergl_kp", "Vergleichspreis Kauf (ähnliche Wohnungen im Ort)", "€/m²", 0, EUR, "0 = unbekannt; Quelle z. B. Gutachterausschuss, Portale")

esec("2  Kaufpreis und Kaufnebenkosten")
lever_show("kp", "Kaufpreis", "€", EUR)
inp("makler", "Makler (Käufer)", "%", 0.0357, PCT2, "üblich 3,57 % inkl. MwSt.; Halbteilung § 656c BGB")
inp("notar", "Notar", "%", 0.015, PCT2, "üblich 1,5 %")
inp("grundbuch", "Grundbuchamt", "%", 0.005, PCT2, "üblich 0,5 %")
inp("grest", "Grunderwerbsteuer", "%", 0.05, PCT2, "Niedersachsen 5 %")
inp("nksonst", "Sonstige Nebenkosten", "%", 0.0, PCT2)

esec("3  Investitionen und Sonderumlagen")
inp("sonder", "Bekannte Sonderumlage (nur bei WEG)", "€", 0, EUR, "aus den Protokollen; zählt zu den Investitionen")
inp("inv1n", "Investition 1 – was?", "", "z. B. Bad")
inp("inv1", "  Kosten", "€", 0, EUR, "nur notwendige Arbeiten")
inp("inv1s", "  steuerlich", "", "Aktivieren", None, "Aktivieren = über die AfA; Sofort absetzen = Werbungskosten im 1. Jahr", SA)
inp("inv1w", "  erhöht den Wert um", "€", 0, EUR)
inp("inv2n", "Investition 2 – was?", "", "z. B. Böden")
inp("inv2", "  Kosten", "€", 0, EUR)
inp("inv2s", "  steuerlich", "", "Aktivieren", None, "", SA)
inp("inv2w", "  erhöht den Wert um", "€", 0, EUR)

esec("4  Miete")
lever_show("miete", "Kaltmiete heute", "€/m²", EUR2)
inp("stellanz", "Stellplätze extra vermietet", "Anz.", 0, "0")
inp("stellmiete", "Miete je Stellplatz", "€", 30, EUR)
inp("msonst", "Sonstige Miete", "€", 0, EUR, "z. B. Garten, Keller")
inp("mieterh", "Miete auf die ortsübliche anheben?", "", "Nein", None, "Ja = alle 3 Jahre um die Kappungsgrenze, höchstens bis zur ortsüblichen Miete", JN)
inp("zielmiete", "  Ortsübliche Vergleichsmiete", "€/m²", 7.3, EUR2)
inp("kapp", "  Kappungsgrenze in 3 Jahren", "%", 0.2, PCT, "20 %, in angespannten Gemeinden 15 %")
inp("leer", "Monate ohne Miete im 1. Jahr", "Monate", 0, "0", "Leerstand, Mietersuche oder Bauzeit – Rate läuft, Nebenkosten zahlst du in dieser Zeit selbst")

esec("5  Bewirtschaftung (pro Monat)")
inp("hg_uml", f'=IF({WEGJ},"Hausgeld – umlagefähiger Teil","Umlagefähige Nebenkosten")', "€", 170, EUR,
    f'=IF({WEGJ},"Heizung, Wasser, Müll, Versicherung … zahlt der Mieter","Heizung, Wasser, Müll, Gebäudeversicherung … zahlt der Mieter über die Nebenkosten")')
inp("grundsteuer", "Grundsteuer", "€", 15, EUR, "zahlt der Mieter")
inp("hg_nu", f'=IF({WEGJ},"Hausgeld – nicht umlagefähiger Teil","Nicht umlagefähige Kosten")', "€", 110, EUR,
    f'=IF({WEGJ},"Verwaltung + Erhaltungsrücklage der WEG – zahlst du","Bankgebühren, Nebenkostenabrechnung, CO₂-Kostenanteil, Kleinkram – zahlst du")')
inp("weg_rl", f'=IF({WEGJ},"  davon Erhaltungsrücklage der WEG","  davon WEG-Rücklage (Haus: 0)")', "€", 80, EUR, "steuerlich erst absetzbar, wenn die WEG sie ausgibt")
inp("instand", "Eigene Instandhaltungsrücklage", "€/m² p. a.", 8, EUR2, "für deine Wohnung bzw. das ganze Haus (Bad, Böden, Dach, Heizung …) – Vorsorge, keine Werbungskosten")
inp("ausfall", "Kalkulatorischer Mietausfall", "%", 0.02, PCT, "von der Kaltmiete")

esec("6  Steuern")
inp("geb", "Anteil Gebäude am Kaufpreis", "%", 0.8, PCT, "Rest = Grundstück, nicht abschreibbar; Aufteilung im Kaufvertrag festhalten")
inp("afa", "AfA-Satz", "% p. a.", 0.02, PCT, "Baujahr 1925–2022: 2 %, ab 2023: 3 %")
inp("steuer", "Persönlicher Grenzsteuersatz", "%", 0.30, PCT)

esec("7  Finanzierung")
lever_show("ekin", "Eigenkapital", "€", EUR)
lever_show("z1", "Sollzins Darlehen I", "%", PCT2)
lever_show("t1", "Anfängliche Tilgung Darlehen I", "%", PCT2)
inp("bind", "Zinsbindung", "Jahre", 10, "0")
inp("anschl", "Anschlusszins nach der Zinsbindung", "%", 0.044, PCT2)
inp("d2", "Darlehen II (z. B. KfW, Bausparer)", "€", 0, EUR)
inp("z2", "  Sollzins", "%", 0.03, PCT2)
inp("t2", "  Anfängliche Tilgung", "%", 0.04, PCT2)

esec("8  Prognose und Verkauf")
inp("mietpl", "Mietsteigerung", "% p. a.", 0.015, PCT)
inp("kostpl", "Kostensteigerung", "% p. a.", 0.02, PCT)
inp("wertpl", "Wertsteigerung", "% p. a.", 0.01, PCT)
inp("vk", "Verkaufskosten (Makler)", "%", 0.0357, PCT2)
lever_show("halte", "Betrachtung nach … Jahren", "Jahre", "0")
lever_show("verkauf", "Am Ende verkaufen?", "Ja/Nein", None)

esec("9  Kontakt für die Nachricht")
inp("ansprech", "Ansprechpartner (für die Anrede)", "", "Frau Mustermann", None, "z. B. „Frau Idelmann“ oder „Herr Sakarya“")
inp("firma", "Maklerfirma", "", "")
inp("meinname", "Dein Name", "", "[Dein Name]")
inp("telefon", "Deine Telefonnummer", "", "[Telefonnummer]")
ei.freeze_panes = "A4"
setup_print(ei)

# ================================================================ BERECHNUNG
for c, w in zip("ABCDE", [2.5, 44, 17, 10, 70]):
    be.column_dimensions[c].width = w
be["B1"] = "Berechnung"; be["B1"].font = TITEL
be["B2"] = "Alle Zwischenergebnisse – hier nichts eintragen, alles wird aus „Übersicht“ und „Eingaben“ berechnet."; be["B2"].font = KLEIN_I
BR = [4]
H = 4                                                    # Kopfzeile in „Jahr für Jahr“
RNG = lambda col: f"'Jahr für Jahr'!${col}${H+1}:${col}${H+30}"
J1 = lambda col: f"'Jahr für Jahr'!${col}${H+1}"
IX = lambda col: f"INDEX({RNG(col)},{A['halte']})"


def bsec(text):
    r = BR[0] + (1 if BR[0] > 4 else 0)
    sec(be, r, text, 2, 5)
    BR[0] = r + 1


def out(k, label, formula, fmt=EUR, unit="", expl="", bold=False):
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


bsec("1  Kauf und Investitionen")
out("kpqm", "Kaufpreis pro m²", f"={A['kp']}/{A['wfl']}", EUR, "€/m²")
NKQ = f"({A['makler']}+{A['notar']}+{A['grundbuch']}+{A['grest']}+{A['nksonst']})"
out("nkq", "Kaufnebenkosten in %", f"={NKQ}", PCT2, "%")
out("nk", "Kaufnebenkosten", f"={A['kp']}*{NKQ}", EUR, "€")
out("inv", "Investitionen inkl. Sonderumlage", f"={A['sonder']}+{A['inv1']}+{A['inv2']}", EUR, "€")
out("grenze15", "15-%-Grenze (brutto, erste 3 Jahre)", f"=0.15*{A['geb']}*({A['kp']}+{Z['nk']})*1.19", EUR, "€",
    "darüber zählen Renovierungen als Anschaffungskosten (nur AfA)")
out("anz15", "Über der 15-%-Grenze?", f'=IF({Z["inv"]}>{Z["grenze15"]},"Ja – nur AfA","Nein")', None)
out("ges", "GESAMTINVESTITION", f"={A['kp']}+{Z['nk']}+{Z['inv']}", EUR, "€", "Kaufpreis + Nebenkosten + Investitionen", True)
out("wert0", "Wert nach Investitionen", f"={A['kp']}+{A['inv1w']}+{A['inv2w']}", EUR, "€")

bsec("2  Bewirtschaftung (pro Monat, Jahr 1)")
out("uml", "Umlagefähige Kosten (zahlt der Mieter)", f"={A['hg_uml']}+{A['grundsteuer']}", EUR, "€")
out("hg_ges", f'=IF({WEGJ},"Hausgeld gesamt","Laufende Kosten gesamt (ohne Grundsteuer)")', f"={A['hg_uml']}+{A['hg_nu']}", EUR, "€")
out("hg_qm", f'=IF({WEGJ},"Hausgeld je m²","Laufende Kosten je m²")', f"=IFERROR({Z['hg_ges']}/{A['wfl']},0)", EUR2, "€/m²")
out("eig_m", "Eigene Instandhaltungsrücklage", f"={A['instand']}*{A['wfl']}/12", EUR, "€")
out("ausf_m", "Kalkulatorischer Mietausfall", f"=-{J1('G')}/12", EUR, "€")
out("nu", "Nicht umlagefähig (zahlst du)", f"={A['hg_nu']}+{Z['eig_m']}+{Z['ausf_m']}", EUR, "€", "Hausgeld nicht uml. + eigene Rücklage + Mietausfall")
out("leer_k", "Monate ohne Miete: entgangene Miete + Nebenkosten", f"=MIN(12,{A['leer']})*({J1('D')}/12*(1-{A['ausfall']})+{A['hg_uml']}+{A['grundsteuer']})", EUR, "€",
    "einmalig im 1. Jahr; steht in „Jahr für Jahr“ bei den nicht umlagefähigen Kosten")
out("leer_kn", "  davon nach Steuern", f"={Z['leer_k']}*(1-{A['steuer']})", EUR, "€")
out("nkm_m", "Nettokaltmiete (Jahr 1)", f"={J1('D')}/12", EUR2, "€")
out("nu_pct", "Nicht umlagefähig in % der Kaltmiete", f"=IFERROR({Z['nu']}/{Z['nkm_m']},0)", PCT)
out("bew", "BEWIRTSCHAFTUNGSKOSTEN", f"={Z['uml']}+{Z['nu']}", EUR, "€", "", True)
out("empf_rl", "Empfohlene eigene Rücklage", f"=MAX(0,({A['geb']}*{A['kp']}*1.5/80-12*{A['weg_rl']})/{A['wfl']})", EUR2, "€/m² p. a.",
    "Faustformel: Gebäudewert × 1,5 ÷ 80 pro Jahr, minus WEG-Rücklage")
out("rl_qm", "WEG-Rücklage je m² und Jahr", f"=IFERROR({A['weg_rl']}*12/{A['wfl']},0)", EUR2, "€/m² p. a.")

bsec("3  Finanzierung")
out("d1", "Darlehen I", f"=MAX(0,{Z['ges']}-{A['ekin']}-{A['d2']})", EUR, "€", "Gesamtinvestition − Eigenkapital − Darlehen II")
out("r1", "Rate Darlehen I pro Monat", f"={Z['d1']}*({A['z1']}+{A['t1']})/12", EUR2, "€")
out("r2", "Rate Darlehen II pro Monat", f"={A['d2']}*({A['z2']}+{A['t2']})/12", EUR2, "€")
out("dar", "Darlehen gesamt", f"={Z['d1']}+{A['d2']}", EUR, "€")
out("ek", "EIGENKAPITAL", f"={Z['ges']}-{Z['dar']}", EUR, "€", "", True)
out("kd", "Kapitaldienst gesamt pro Monat", f"={Z['r1']}+{Z['r2']}", EUR2, "€")
out("beleih", "Beleihung (Darlehen ÷ Kaufpreis)", f"={Z['dar']}/{A['kp']}", PCT)
out("voll1", "Darlehen I abbezahlt im Jahr", f"=IFERROR(INDEX({RNG('B')},MATCH(0,{RNG('L')},0)),\"nach \"&({A['kaufjahr']}+29))", "0")
out("rest_bind", "Restschuld am Ende der Zinsbindung", f"=IFERROR(INDEX({RNG('Z')},{A['bind']}),0)", EUR, "€")

bsec("4  Cashflow pro Monat (Jahr 1, bei voller Vermietung)")
out("warm", "Warmmiete", f"={J1('F')}/12", EUR2, "€")
out("bewk", "− Bewirtschaftungskosten", f"=-({J1('E')}-{J1('G')}-{J1('H')}-{J1('J')}-{Z['leer_k']})/12", EUR2, "€")
out("zins", "− Zinsen", f"=-({J1('M')}+{J1('Q')})/12", EUR2, "€")
out("tilg", "− Tilgung", f"=-({J1('N')}+{J1('R')})/12", EUR2, "€")
out("cfop", "→ Cashflow vor Steuern", f"=({J1('S')}+{Z['leer_k']})/12", EUR2, "€", "", True)
out("st", "± Steuern (+ = Erstattung)", f"=-({J1('V')}+{Z['leer_k']}*{A['steuer']})/12", EUR2, "€")
out("cfn", "→ CASHFLOW NACH STEUERN", f"=({J1('W')}+{Z['leer_kn']})/12", EUR2, "€", "", True)
out("vz", "Vermögensaufbau (Cashflow + Tilgung)", f"={Z['cfn']}-{Z['tilg']}", EUR2, "€")

bsec("5  Renditen")
out("nkm", "Nettokaltmiete pro Jahr", f"={J1('D')}", EUR, "€")
out("brutto", "Bruttomietrendite", f"={Z['nkm']}/{A['kp']}", PCT)
out("faktor", "Kaufpreisfaktor", f"={A['kp']}/{Z['nkm']}", "0.0", "", "Kaufpreis ÷ Jahreskaltmiete")
out("netto", "Nettomietrendite", f"=({J1('D')}+{J1('G')}+{J1('H')}+{Z['leer_k']})/{Z['ges']}", PCT)
out("ekr", "Eigenkapitalrendite (Jahr 1)", f"=IFERROR(({Z['cfn']}*12+{J1('N')}+{J1('R')})/{Z['ek']},0)", PCT)
out("zinsrisk", "Zins Darlehen I, bei dem Cashflow 0 wäre", f"=IFERROR({A['z1']}+{Z['cfn']}*12/({Z['d1']}*(1-{A['steuer']})),0)", PCT2)

bsec("6  Ergebnis nach der gewählten Haltedauer (Verkauf oder Bestand)")
out("jahr", "Verkaufsjahr", f"={A['kaufjahr']}+{A['halte']}-1", "0")
out("nkm_z", "Nettokaltmiete pro Monat", f"={IX('D')}/12", EUR2, "€")
out("nkm_qm", "  pro m²", f"={Z['nkm_z']}/{A['wfl']}", EUR2, "€/m²")
out("wertv", "Wert der Immobilie", f"={IX('Y')}", EUR, "€")
out("cf_z", "Cashflow nach Steuern pro Monat", f"={IX('W')}/12", EUR2, "€")
out("sumcf", "Summe aller Cashflows bis dahin", f"={IX('X')}", EUR, "€")
out("rest", "Restschuld", f"={IX('Z')}", EUR, "€")
out("stv", "Steuer auf den Verkaufsgewinn", f"={IX('AA')}", EUR, "€", "nur bei Verkauf innerhalb von 10 Jahren")
out("geld", "Geld beim Verkauf bzw. Eigenkapital in der Immobilie", f"={Z['wertv']}*(1-IF({VKJ},{A['vk']},0))-{Z['rest']}-{Z['stv']}", EUR, "€",
    "Verkauf: nach Makler, Restschuld und Steuer · Bestand: Wert − Restschuld")
out("verm", "GEWINN (Vermögenszuwachs)", f"={IX('AB')}", EUR, "€", "Geld beim Verkauf + alle Cashflows − Eigenkapital", True)
out("irr", "RENDITE AUF DEIN EIGENKAPITAL P. A.", "", PCT, "", "interner Zinsfuß; −100 % = Verlust ohne Lösung", True)

bsec("7  Gesamturteil")
out("urteil", "Ampel (1 = gut, 2 = mit Vorsicht, 3 = Finger weg)",
    f"=IF(OR({Z['irr']}<Einstellungen!$D$9,{Z['verm']}<0),3,IF(AND({Z['irr']}>=Einstellungen!$C$9,{Z['cfn']}>=Einstellungen!$D$8),1,2))", "0",
    "", "Grenzen im Reiter „Einstellungen“")

# Hilfswerte (gruppiert)
bsec("Hilfswerte (für Steuer und Rendite)")
HV0 = BR[0] - 1
out("inv_akt", "Investitionen mit AfA (aktiviert)",
    f"=IF({Z['inv']}>{Z['grenze15']},{Z['inv']},IF({A['inv1s']}=\"Aktivieren\",{A['inv1']},0)+IF({A['inv2s']}=\"Aktivieren\",{A['inv2']},0))", EUR, "€")
out("inv_sof", "Investitionen sofort absetzbar (Jahr 1)", f"={Z['inv']}-{Z['inv_akt']}", EUR, "€")
out("afab", "AfA-Basis", f"=({A['kp']}+{Z['nk']})*{A['geb']}+{Z['inv_akt']}", EUR, "€")
zr = BR[0] + 1
be.cell(row=zr, column=2, value="Zahlungsreihe für die Rendite (Jahr 0 bis 30) →").font = KLEIN
for c in range(31):
    col = 6 + c
    be.cell(row=zr, column=col, value=f"Jahr {c}").font = KLEIN
    v = (f"=-{Z['ek']}" if c == 0 else
         f"=IF({c}<{A['halte']},'Jahr für Jahr'!W{H+c},IF({c}={A['halte']},'Jahr für Jahr'!W{H+c}+{Z['geld']},0))")
    z = be.cell(row=zr + 1, column=col, value=v); z.number_format = EUR; z.font = KLEIN
    be.column_dimensions[L(col)].width = 10
IRR_RNG = f"{L(6)}{zr+1}:{L(36)}{zr+1}"
be[Z["irr"].split("!")[1].replace("$", "")] = f"=IFERROR(IRR({IRR_RNG},0.05),IFERROR(IRR({IRR_RNG},-0.2),-1))"
for r in range(HV0 + 1, zr + 2):
    be.row_dimensions[r].outlineLevel = 1
be.freeze_panes = "A4"
setup_print(be, area=f"A1:E{HV0-1}")

# ================================================================ JAHR FÜR JAHR (Motor)
X = lambda k: A[k]
jt["A1"] = "Jahr für Jahr – 30 Jahre"; jt["A1"].font = TITEL
jt["A2"] = ("Raten monatlich, Zinsen und Tilgung monatsgenau. Steuer: Nettokaltmiete − Mietausfall − (nicht umlagefähige Kosten ohne WEG-Rücklage) "
            "− Zinsen − AfA − sofort absetzbare Investitionen. Die eigene Instandhaltungsrücklage ist Vorsorge, keine Werbungskosten. "
            "Monate ohne Miete stehen einmalig im 1. Jahr bei „Kosten nicht uml.“. Die markierte Zeile ist dein Betrachtungsjahr. Bei „Am Ende verkaufen? = Nein“ entfallen Makler und Verkaufssteuer. Darlehen II (Spalten O–R) über das „+“ oben einblenden.")
jt["A2"].font = KLEIN_I
SP = ["Jahr", "Kalenderjahr", "Zins Darl. I", "Nettokaltmiete", "Umlagefähig (Mieter)", "Warmmiete", "Mietausfall", "Kosten nicht uml.",
      "davon WEG-Rücklage", "Eigene Instandh.-Rückl.", "Schuld I Anfang", "Schuld I Ende", "Zinsen I", "Tilgung I", "Schuld II Anfang",
      "Schuld II Ende", "Zinsen II", "Tilgung II", "Cashflow vor Steuern", "AfA", "Zu versteuern", "Steuer (− = Erstattung)",
      "Cashflow nach Steuern", "Summe Cashflow", "Wert", "Restschuld gesamt", "Steuer bei Verkauf", "Vermögens-zuwachs",
      "Cashflow pro Monat"]
GROUPS = [(1, 3, "Zeit", "44546A"), (4, 10, "Miete und Kosten (pro Jahr)", "2E75B6"), (11, 14, "Darlehen I", "1F3A5F"),
          (15, 18, "Darlehen II", "1F3A5F"), (19, 24, "Cashflow und Steuer", "2E7D32"), (25, 29, "Ergebnis in diesem Jahr (Verkauf oder Bestand)", "B7791F")]
for c1, c2, t, col in GROUPS:
    jt.merge_cells(start_row=3, start_column=c1, end_row=3, end_column=c2)
    z = jt.cell(row=3, column=c1, value=t); z.font = WHITE_B; z.alignment = CEN
    for c in range(c1, c2 + 1):
        jt.cell(row=3, column=c).fill = F(col)
        hz = jt.cell(row=H, column=c, value=SP[c - 1]); hz.font = B; hz.fill = BAND; hz.border = RA
        hz.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
jt.row_dimensions[H].height = 42
for j in range(1, 31):
    rr = H + j
    kf = f"(1+{X('kostpl')})^(A{rr}-1)"
    qm = (f"IF({X('mieterh')}=\"Ja\",MAX({X('miete')},MIN({X('zielmiete')}*(1+{X('mietpl')})^(A{rr}-1),"
          f"{X('miete')}*(1+{X('kapp')})^INT((A{rr}+1)/3))),{X('miete')}*(1+{X('mietpl')})^(A{rr}-1))")
    q1, q2 = f"(1+C{rr}/12)", f"(1+{X('z2')}/12)"
    lk = f"-{Z['leer_k']}" if j == 1 else ""                                    # Monate ohne Miete (einmalig im Jahr 1)
    FX = {
        1: j,
        2: f"={X('kaufjahr')}+A{rr}-1",
        3: f"=IF(A{rr}<={X('bind')},{X('z1')},{X('anschl')})",
        4: f"=({qm}*{X('wfl')}+{X('stellanz')}*{X('stellmiete')}+{X('msonst')})*12",
        5: f"=({X('hg_uml')}+{X('grundsteuer')})*12*{kf}",
        6: f"=D{rr}+E{rr}",
        7: f"=-({qm}*{X('wfl')})*12*{X('ausfall')}",
        8: f"=-{X('hg_nu')}*12*{kf}{lk}",
        9: f"=-{X('weg_rl')}*12*{kf}",
        10: f"=-{X('instand')}*{X('wfl')}*{kf}",
        11: f"={Z['d1']}" if j == 1 else f"=L{rr-1}",
        12: f"=IF(K{rr}<=0,0,MAX(0,K{rr}*{q1}^12-{Z['r1']}*({q1}^12-1)/(C{rr}/12)))",
        13: f"=IF(K{rr}<=0,0,IF(L{rr}=0,K{rr}*C{rr}/2,12*{Z['r1']}-(K{rr}-L{rr})))",
        14: f"=K{rr}-L{rr}",
        15: f"={X('d2')}" if j == 1 else f"=P{rr-1}",
        16: f"=IF(O{rr}<=0,0,MAX(0,O{rr}*{q2}^12-{Z['r2']}*({q2}^12-1)/({X('z2')}/12)))",
        17: f"=IF(O{rr}<=0,0,IF(P{rr}=0,O{rr}*{X('z2')}/2,12*{Z['r2']}-(O{rr}-P{rr})))",
        18: f"=O{rr}-P{rr}",
        19: f"=F{rr}-E{rr}+G{rr}+H{rr}+J{rr}-M{rr}-N{rr}-Q{rr}-R{rr}",
        20: f"={Z['afab']}*{X('afa')}",
        21: f"=D{rr}+G{rr}+(H{rr}-I{rr})-M{rr}-Q{rr}-T{rr}-IF(A{rr}=1,{Z['inv_sof']},0)",
        22: f"=U{rr}*{X('steuer')}",
        23: f"=S{rr}-V{rr}",
        24: f"=W{rr}" if j == 1 else f"=X{rr-1}+W{rr}",
        25: f"={Z['wert0']}*(1+{X('wertpl')})^A{rr}",
        26: f"=L{rr}+P{rr}",
        27: (f"=IF(OR(NOT({VKJ}),A{rr}>10),0,MAX(0,Y{rr}*(1-{X('vk')})-({X('kp')}+{Z['nk']}+{Z['inv_akt']}-SUM($T${H+1}:T{rr})))*{X('steuer')})"),
        28: f"=Y{rr}*(1-IF({VKJ},{X('vk')},0))-Z{rr}-AA{rr}+X{rr}-{Z['ek']}",
        29: f"=W{rr}/12",
    }
    for c, v in FX.items():
        z = jt.cell(row=rr, column=c, value=v); z.border = RA
        z.number_format = "0" if c in (1, 2) else PCT2 if c == 3 else EUR
jt.conditional_formatting.add(f"A{H+1}:AC{H+30}", FormulaRule(formula=[f"$A{H+1}={X('halte')}"], fill=SUMF, font=Font(bold=True)))
jt.conditional_formatting.add(f"A{H+1}:AC{H+30}", FormulaRule(formula=[f"MOD($A{H+1},2)=0"], fill=F("F6F8FB")))
for c in range(1, 30):
    jt.column_dimensions[L(c)].width = 6 if c == 1 else 9 if c in (2, 3) else 12.5
jt.column_dimensions.group("O", "R", hidden=True, outline_level=1)   # Darlehen II einklappbar
jt.freeze_panes = f"C{H+1}"
setup_print(jt, landscape=True)


def axes(ch, skip=5):
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.tickLblPos = "low"; ch.x_axis.tickLblSkip = skip
    return ch


def chart_line(title, cols, w=16, h=7.5):
    ch = LineChart(); ch.title = title; ch.height, ch.width = h, w; ch.legend.position = "b"
    for c in cols:
        ch.add_data(Reference(jt, min_col=c, min_row=H, max_row=H + 30), titles_from_data=True)
    ch.set_categories(Reference(jt, min_col=2, min_row=H + 1, max_row=H + 30))
    ch.y_axis.numFmt = '#,##0 "€"'
    return axes(ch)


def chart_bar(title, col, w=16, h=7.5):
    ch = BarChart(); ch.title = title; ch.height, ch.width = h, w; ch.legend = None
    ch.add_data(Reference(jt, min_col=col, min_row=H, max_row=H + 30), titles_from_data=True)
    ch.set_categories(Reference(jt, min_col=2, min_row=H + 1, max_row=H + 30))
    ch.y_axis.numFmt = '#,##0 "€"'
    return axes(ch)


jt.add_chart(chart_line("Wert und Restschuld", [25, 26]), "A37")
jt.add_chart(chart_line("Cashflow nach Steuern pro Monat", [29], w=14), "J37")
jt.add_chart(chart_bar("Vermögenszuwachs nach … Jahren", 28, w=14), "S37")

# ================================================================ EINSTELLUNGEN
es["B1"] = "Einstellungen – Grenzen für die Ampelfarben"; es["B1"].font = TITEL
es["B2"] = "„mindestens“: Grün ab dem ersten Wert, Gelb ab dem zweiten, darunter Rot. „höchstens“: umgekehrt."; es["B2"].font = KLEIN_I
for c, t in enumerate(["Kennzahl", "Grün", "Gelb", "Richtung"], 2):
    z = es.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
TH = [("Bruttomietrendite", 0.06, 0.05, PCT, "mindestens"), ("Nettomietrendite", 0.04, 0.03, PCT, "mindestens"),
      ("Eigenkapitalrendite (Jahr 1)", 0.10, 0.05, PCT, "mindestens"), ("Cashflow nach Steuern pro Monat", 0, -100, EUR, "mindestens"),
      ("Rendite auf dein Eigenkapital p. a.", 0.04, 0.025, PCT, "mindestens"), ("Kaufpreisfaktor", 18, 22, "0.0", "höchstens"),
      ("Hausgeld gesamt je m²", 3.5, 4.5, EUR2, "höchstens"), ("Nicht umlagefähig in % der Kaltmiete", 0.25, 0.35, PCT, "höchstens"),
      ("WEG-Rücklage je m² und Jahr", 12, 7, EUR2, "mindestens"), ("Mehrbelastung bei +2 % Zins nach Bindung (€/Monat)", 50, 150, EUR, "höchstens")]
for i, (t, g, y, f, d) in enumerate(TH):
    r = 5 + i
    es.cell(row=r, column=2, value=t).border = UL
    for c, v in ((3, g), (4, y)):
        z = es.cell(row=r, column=c, value=v); z.fill, z.border, z.number_format = BLAU, RA, f
    es.cell(row=r, column=5, value=d).font = KLEIN
for c, w in zip("ABCDE", [2.5, 50, 12, 12, 14]):
    es.column_dimensions[c].width = w
TH_ROW = {t: 5 + i for i, (t, *_rest) in enumerate(TH)}
assert TH_ROW["Cashflow nach Steuern pro Monat"] == 8 and TH_ROW["Rendite auf dein Eigenkapital p. a."] == 9
setup_print(es)

# ================================================================ ÜBERSICHT – Inhalte
ub.merge_cells("B2:M2")
ub["B2"] = f"={A['objektart']}&\"  ·  \"&{A['adresse']}"; ub["B2"].font = TITEL; ub.row_dimensions[2].height = 30
ub.merge_cells("B3:M3")
ub["B3"] = f"={A['kuerzel']}&IF({A['quelle']}<>\"\",\"  ·  \"&{A['quelle']},\"\")&\"  ·  Stand \"&{A['stand']}&\"  ·  hellblau = Eingabe\""
ub["B3"].font = KLEIN

U = Z["urteil"]
ub.merge_cells("B5:M6")
ub["B5"] = (f"=CHOOSE({U},\"✔  GUTES OBJEKT – die Zahlen passen. Jetzt Unterlagen prüfen und besichtigen.\","
            f"\"⚠  MIT VORSICHT – rechnet sich nur knapp. Mit besserem Preis oder höherer Miete nachrechnen.\","
            f"\"✘  FINGER WEG – rechnet sich zu diesen Bedingungen nicht.\")")
ub["B5"].font = Font(bold=True, size=14, color="FFFFFF")
ub["B5"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for k, col in ((1, DGRUEN), (2, DGELB), (3, DROT)):
    ub.conditional_formatting.add("B5:M6", FormulaRule(formula=[f"{U}={k}"], fill=col))
for r in (5, 6):
    ub.row_dimensions[r].height = 22
ub.merge_cells("B7:M7")
IRRT = f"IF({Z['irr']}<=-0.99,\"negativ\",FIXED({Z['irr']}*100,1)&\" %\")"
ub["B7"] = (f"=\"Rendite auf dein Eigenkapital \"&{IRRT}&IF({VKJ},\" pro Jahr bei Verkauf nach \",\" pro Jahr im Bestand über \")&{A['halte']}&IF({VKJ},\" Jahren\",\" Jahre\")&\"  ·  "
            f"Cashflow im 1. Jahr \"&FIXED({Z['cfn']},0)&\" € pro Monat  ·  Kaufpreisfaktor \"&FIXED({Z['faktor']},1)")
ub["B7"].font = Font(italic=True, size=10, color="374151"); ub["B7"].alignment = CEN


def tile(r, c, label, val, fmt, sub, cf=None):
    """Kachel über 3 Spalten und 3 Zeilen: Titel, große Zahl, Unterzeile."""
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


for r in (9, 13):
    ub.row_dimensions[r].height = 16; ub.row_dimensions[r + 1].height = 30; ub.row_dimensions[r + 2].height = 15
G, Y, R_ = "2E7D32", "B7791F", "C62828"
tile(9, 2, "CASHFLOW NACH STEUERN", f"={Z['cfn']}", EUR, "pro Monat im 1. Jahr",
     [(f"{Z['cfn']}>=Einstellungen!$C$8", G), (f"AND({Z['cfn']}<Einstellungen!$C$8,{Z['cfn']}>=Einstellungen!$D$8)", Y),
      (f"{Z['cfn']}<Einstellungen!$D$8", R_)])
tile(9, 5, f"=\"GEWINN NACH \"&{A['halte']}&\" JAHREN\"&IF({VKJ},\"\",\" (BESTAND)\")", f"={Z['verm']}", EUR,
     f"=IF({VKJ},\"Verkauf + Cashflows − Eigenkapital\",\"Wert − Restschuld + Cashflows − Eigenkapital\")",
     [(f"{Z['verm']}>=0", G), (f"{Z['verm']}<0", R_)])
tile(9, 8, "RENDITE AUF DEIN EIGENKAPITAL", f"=IF({Z['irr']}<=-0.99,\"negativ\",{Z['irr']})", PCT, "pro Jahr über die Haltedauer",
     [(f"{Z['irr']}>=Einstellungen!$C$9", G), (f"AND({Z['irr']}<Einstellungen!$C$9,{Z['irr']}>=Einstellungen!$D$9)", Y),
      (f"{Z['irr']}<Einstellungen!$D$9", R_)])
tile(9, 11, "KAUFPREISFAKTOR", f"={Z['faktor']}", "0.0", f"=\"Bruttorendite \"&FIXED({Z['brutto']}*100,1)&\" %\"",
     [(f"{Z['faktor']}<=Einstellungen!$C$10", G), (f"AND({Z['faktor']}>Einstellungen!$C$10,{Z['faktor']}<=Einstellungen!$D$10)", Y),
      (f"{Z['faktor']}>Einstellungen!$D$10", R_)])
tile(13, 2, "KAUFPREIS", f"={A['kp']}", EUR, f"=FIXED({Z['kpqm']},0)&\" € pro m²  ·  \"&FIXED({A['wfl']},1)&\" m²\"")
tile(13, 5, "GESAMTINVESTITION", f"={Z['ges']}", EUR,
     f"=\"inkl. \"&FIXED({Z['nk']},0)&\" € Nebenkosten\"&IF({Z['inv']}>0,\" + \"&FIXED({Z['inv']},0)&\" € Investitionen\",\"\")")
tile(13, 8, "DEIN EIGENKAPITAL", f"={Z['ek']}", EUR, f"=\"Darlehen \"&FIXED({Z['dar']},0)&\" €  ·  Rate \"&FIXED({Z['kd']},0)&\" €/Monat\"")
tile(13, 11, "KALTMIETE PRO MONAT", f"={Z['nkm_m']}", EUR, f"=FIXED({A['miete']},2)&\" €/m²  ·  ortsüblich \"&FIXED({A['zielmiete']},2)&\" €/m²\"")

sec(ub, 18, "Deine Stellschrauben", 2, 7)
sec(ub, 18, "Cashflow im 1. Jahr (pro Monat)", 9, 13)
ub.cell(row=LEVER_ROW + len(LEVERS), column=2, value="Alle weiteren Annahmen im Reiter „Eingaben“.").font = KLEIN_I
CF_ROWS = [("Warmmiete (Kaltmiete + Nebenkosten)", "warm", False), ("− Bewirtschaftungskosten", "bewk", False), ("− Zinsen", "zins", False),
           ("− Tilgung", "tilg", False), ("→ Cashflow vor Steuern", "cfop", True), ("± Steuern (+ = Erstattung)", "st", False),
           ("→ Cashflow nach Steuern", "cfn", True), ("Vermögensaufbau (Cashflow + Tilgung)", "vz", False)]
for i, (t, k, bold) in enumerate(CF_ROWS):
    r = LEVER_ROW + i
    ub.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
    ub.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
    lab = ub.cell(row=r, column=9, value=t); lab.alignment = MID
    z = ub.cell(row=r, column=12, value=f"={Z[k]}"); z.number_format = EUR
    z.alignment = Alignment(horizontal="right", vertical="center")
    for c in range(9, 14):
        ub.cell(row=r, column=c).fill = SUMF if bold else CARD
        ub.cell(row=r, column=c).border = UL
    if bold:
        lab.font = B; z.font = B
    if k == "vz":
        lab.font = KLEIN; z.font = KLEIN
    ub.row_dimensions[r].height = 19

TOPR = 29
sec(ub, TOPR, "Das Wichtigste aus der Analyse", 2, 13, "Details im Reiter „Analyse“")
sec(ub, 35, "Verlauf über 30 Jahre", 2, 13)
c1 = chart_line("Cashflow nach Steuern pro Monat", [29], w=12.6, h=7); c1.legend = None
ub.add_chart(c1, "B36")
ub.add_chart(chart_bar("Vermögenszuwachs nach … Jahren", 28, w=12.6, h=7), "H36")
setup_print(ub, area="A1:N52")

# ================================================================ ANALYSE
for c, w in zip("ABCDEFG", [2.5, 34, 15, 13, 92, 6, 6]):
    an.column_dimensions[c].width = w
an["B1"] = "Analyse der Immobilie"; an["B1"].font = TITEL
an.merge_cells("B2:E2")
an["B2"] = "='Übersicht'!B5"
an["B2"].font = Font(bold=True, size=12, color="FFFFFF"); an["B2"].alignment = CEN
for k, col in ((1, DGRUEN), (2, DGELB), (3, DROT)):
    an.conditional_formatting.add("B2:E2", FormulaRule(formula=[f"{U}={k}"], fill=col))
an.row_dimensions[2].height = 26

sec(an, 4, "1  Automatische Prüfung", 2, 5, "✔ gut · ⚠ prüfen · ✘ kritisch · ? erfragen")
for c, t in enumerate(["Prüfpunkt", "Wert", "Bewertung", "Was heißt das für dich?"], 2):
    z = an.cell(row=5, column=c, value=t); z.font = B; z.fill = BAND; z.border = RA
T = lambda name, col: f"Einstellungen!${col}${TH_ROW[name]}"
cfn, fak, irr, verm = Z["cfn"], Z["faktor"], Z["irr"], Z["verm"]
mehr = f"{Z['rest_bind']}*0.02/12"
TM = "Mehrbelastung bei +2 % Zins nach Bindung (€/Monat)"
CHECKS = [
    ("Cashflow nach Steuern (Jahr 1)", f"={cfn}", EUR2,
     f"=IF({cfn}>={T('Cashflow nach Steuern pro Monat','C')},0,IF({cfn}>={T('Cashflow nach Steuern pro Monat','D')},1,2))",
     f"=IF({cfn}>=0,\"Die Immobilie trägt sich selbst – die Miete deckt alle Kosten und die Rate.\","
     f"\"Du zahlst im 1. Jahr \"&FIXED(-{cfn},0)&\" € pro Monat aus eigener Tasche zu (\"&FIXED(-{cfn}*12,0)&\" € im Jahr). Plane das fest in dein Budget ein.\")"),
    ("Kaufpreisfaktor", f"={fak}", "0.0",
     f"=IF({fak}<={T('Kaufpreisfaktor','C')},0,IF({fak}<={T('Kaufpreisfaktor','D')},1,2))",
     f"=IF({fak}<={T('Kaufpreisfaktor','C')},\"Der Preis passt zur Miete.\",\"Der Preis ist hoch im Verhältnis zur Miete (\"&FIXED({fak},1)&\" Jahresmieten). "
     f"Bei Faktor \"&{T('Kaufpreisfaktor','C')}&\" läge der Preis bei \"&FIXED({T('Kaufpreisfaktor','C')}*{Z['nkm']},0)&\" € – gutes Verhandlungsargument.\")"),
    ("Rendite auf dein Eigenkapital", f"={irr}", PCT,
     f"=IF({irr}>={T('Rendite auf dein Eigenkapital p. a.','C')},0,IF({irr}>={T('Rendite auf dein Eigenkapital p. a.','D')},1,2))",
     f"=IF({irr}>={T('Rendite auf dein Eigenkapital p. a.','C')},\"Dein Geld arbeitet gut: \"&FIXED({irr}*100,1)&\" % pro Jahr.\","
     f"IF({irr}<=-0.99,\"Du verlierst Geld über die gesamte Haltedauer.\",\"Nur \"&FIXED({irr}*100,1)&\" % pro Jahr – Tagesgeld oder ein ETF bringen ähnlich viel bei weniger Arbeit und Risiko.\"))"),
    ("Gewinn nach der Haltedauer", f"={verm}", EUR,
     f"=IF({verm}>=0,0,2)",
     f"=IF({verm}>=0,IF({VKJ},\"Nach \"&{A['halte']}&\" Jahren bleiben \"&FIXED({verm},0)&\" € Gewinn – alle Zuzahlungen sind schon abgezogen.\","
     f"\"Nach \"&{A['halte']}&\" Jahren im Bestand bist du um \"&FIXED({verm},0)&\" € reicher. Das Geld steckt als Eigenkapital in der Immobilie (Wert minus Restschuld), alle Zuzahlungen sind schon abgezogen.\"),"
     f"\"Nach \"&{A['halte']}&\" Jahren hast du \"&FIXED(-{verm},0)&\" € verloren. Prüfe eine längere Haltedauer oder einen niedrigeren Preis.\")"),
    ("Kaufpreis je m² im Vergleich", f"={Z['kpqm']}", EUR,
     f"=IF({A['vergl_kp']}<=0,3,IF({Z['kpqm']}<={A['vergl_kp']},0,IF({Z['kpqm']}<={A['vergl_kp']}*1.15,1,2)))",
     f"=IF({A['vergl_kp']}<=0,\"Vergleichspreis im Reiter „Eingaben“ eintragen (Gutachterausschuss, Portale).\","
     f"FIXED(ABS({Z['kpqm']}/{A['vergl_kp']}-1)*100,0)&\" % \"&IF({Z['kpqm']}<={A['vergl_kp']},\"unter\",\"über\")&\" dem Vergleichspreis von \"&FIXED({A['vergl_kp']},0)&\" €/m².\")"),
    ("Miete heute im Vergleich zur ortsüblichen", f"={A['miete']}", EUR2,
     f"=IF({A['miete']}>{A['zielmiete']}*1.1,1,0)",
     f"=IF({A['miete']}>{A['zielmiete']}*1.1,\"Die Miete liegt über der ortsüblichen – bei einem Mieterwechsel kann sie sinken. Rechne vorsichtig.\","
     f"IF({A['miete']}<{A['zielmiete']}*0.9,\"Die Miete liegt unter der ortsüblichen (\"&FIXED({A['zielmiete']},2)&\" €/m²) – Potenzial, aber Erhöhung nur in Stufen "
     f"(\"&FIXED({A['kapp']}*100,0)&\" % in 3 Jahren) und mit Begründung.\",\"Die Miete ist marktgerecht.\"))"),
    (f"=IF({WEGJ},\"Hausgeld je m²\",\"Laufende Kosten je m²\")", f"={Z['hg_qm']}", EUR2,
     f"=IF(NOT({WEGJ}),IF({Z['hg_ges']}<=0,3,0),IF({Z['hg_ges']}<=0,3,IF({Z['hg_qm']}<={T('Hausgeld gesamt je m²','C')},0,IF({Z['hg_qm']}<={T('Hausgeld gesamt je m²','D')},1,2))))",
     f"=IF(NOT({WEGJ}),IF({Z['hg_ges']}<=0,\"Nebenkosten unbekannt – letzte Nebenkostenabrechnung anfordern.\",\"Ganzes Haus: kein Hausgeld. Die umlagefähigen Nebenkosten zahlt der Mieter, den Rest (\"&FIXED({A['hg_nu']},0)&\" € im Monat) trägst du.\"),IF({Z['hg_ges']}<=0,\"Hausgeld unbekannt – beim Verkäufer erfragen.\",IF({Z['hg_qm']}<={T('Hausgeld gesamt je m²','C')},\"Normales Hausgeld.\","
     f"\"Hohes Hausgeld (\"&FIXED({Z['hg_ges']},0)&\" € im Monat). Lass dir die Aufteilung zeigen – was davon zahlt der Mieter?\")))"),
    ("Kosten, die du selbst trägst", f"={Z['nu_pct']}", PCT,
     f"=IF({Z['nu_pct']}<={T('Nicht umlagefähig in % der Kaltmiete','C')},0,IF({Z['nu_pct']}<={T('Nicht umlagefähig in % der Kaltmiete','D')},1,2))",
     f"=\"Von der Kaltmiete gehen \"&FIXED({Z['nu_pct']}*100,0)&\" % für Kosten weg, die der Mieter nicht zahlt (Verwaltung, Rücklagen, Mietausfall).\""),
    (f"=IF({WEGJ},\"Erhaltungsrücklage der WEG\",\"Rücklage fürs ganze Haus\")", f"=IF({WEGJ},{Z['rl_qm']},{Z['empf_rl']})", EUR2,
     f"=IF(NOT({WEGJ}),IF({A['instand']}>={Z['empf_rl']},0,1),IF({A['weg_rl']}<=0,3,IF({Z['rl_qm']}>={T('WEG-Rücklage je m² und Jahr','C')},0,IF({Z['rl_qm']}>={T('WEG-Rücklage je m² und Jahr','D')},1,2))))",
     f"=IF(NOT({WEGJ}),\"Keine Eigentümergemeinschaft: Dach, Fassade, Heizung und Leitungen zahlst du allein. Plane nach der Faustformel mindestens \"&FIXED({Z['empf_rl']},2)&\" €/m² im Jahr ein.\",IF({A['weg_rl']}<=0,\"Rücklage unbekannt – erfragen (monatlicher Beitrag und Stand des Rücklagenkontos).\","
     f"IF({Z['rl_qm']}>={T('WEG-Rücklage je m² und Jahr','C')},\"Die Gemeinschaft spart ordentlich für Reparaturen.\","
     f"\"Die Gemeinschaft spart wenig – größere Reparaturen kommen dann oft als Sonderumlage.\")))"),
    ("Sonderumlagen und Investitionen", f"={Z['inv']}", EUR,
     f"=IF({A['sonder']}>0,2,IF({Z['inv']}>{Z['grenze15']},1,0))",
     f"=IF({A['sonder']}>0,\"Sonderumlage von \"&FIXED({A['sonder']},0)&\" € bekannt. Im Kaufvertrag regeln, dass der Verkäufer sie trägt – oder den Preis um diesen Betrag senken.\","
     f"IF({Z['inv']}>{Z['grenze15']},\"Investitionen über der 15-%-Grenze: nur über die AfA absetzbar. Arbeiten nach Möglichkeit auf die Zeit nach 3 Jahren verschieben.\","
     f"IF({WEGJ},\"Keine bekannte Sonderumlage – trotzdem die Protokolle der letzten 3 Jahre lesen.\",\"Investitionen unter der 15-%-Grenze.\")))"),
    ("Baujahr", f"={A['baujahr']}", "0",
     f"=IF({A['baujahr']}=0,3,IF({NBJ},1,IF({A['baujahr']}<1995,1,0)))",
     f"=IF({A['baujahr']}=0,\"Baujahr unbekannt – erfragen (wichtig für AfA, Leitungen, Dach und Heizung).\",IF({NBJ},\"Neubau: in den ersten Jahren kaum Reparaturen – dafür Baurisiko (Bauzeit, Mehrkosten, Mängel). Bauvertrag prüfen lassen.\",IF({A['baujahr']}<1978,\"Älteres Gebäude: Wasser- und Abwasserleitungen, Elektrik, Dach, Fenster und Dämmung prüfen; Schadstoffe (z. B. Asbest) möglich.\","
     f"IF({A['baujahr']}<1995,\"Fenster, Heizung und Leitungen sind nach 30–45 Jahren oft fällig – nach dem Stand fragen.\",\"Jüngeres Gebäude – geringeres Risiko für große Sanierungen.\"))))"),
    ("Energieklasse", f"=IF({A['energie']}=\"\",\"?\",{A['energie']})", None,
     f"=IF({A['energie']}=\"\",3,IF(OR({A['energie']}=\"F\",{A['energie']}=\"G\",{A['energie']}=\"H\"),2,IF(OR({A['energie']}=\"D\",{A['energie']}=\"E\"),1,0)))",
     f"=IF({A['energie']}=\"\",\"Energieausweis anfordern.\",IF(OR({A['energie']}=\"F\",{A['energie']}=\"G\",{A['energie']}=\"H\"),"
     f"\"Schlechte Energieklasse: Du trägst einen großen Teil der CO₂-Kosten, und Dämmung oder Heizungstausch \"&IF({WEGJ},\"können als Sonderumlage kommen.\",\"zahlst du allein.\"),"
     f"IF(OR({A['energie']}=\"D\",{A['energie']}=\"E\"),\"Mittlere Energieklasse – Alter der Heizung und geplante Arbeiten erfragen.\",\"Gute Energieklasse.\")))"),
    ("Zinsrisiko nach der Zinsbindung", f"={Z['rest_bind']}", EUR,
     f"=IF({mehr}<={T(TM,'C')},0,IF({mehr}<={T(TM,'D')},1,2))",
     f"=\"Nach \"&{A['bind']}&\" Jahren sind noch \"&FIXED({Z['rest_bind']},0)&\" € offen. Steigt der Zins dann um 2 Prozentpunkte, zahlst du ca. \"&FIXED({mehr},0)&\" € mehr im Monat.\""),
    ("Eigene Instandhaltungsrücklage", f"={A['instand']}", EUR2,
     f"=IF({A['instand']}>={Z['empf_rl']},0,1)",
     f"=IF({A['instand']}>={Z['empf_rl']},\"Deine eigene Rücklage reicht nach der Faustformel.\","
     f"\"Deine Rücklage liegt unter der Faustformel (\"&FIXED({Z['empf_rl']},2)&\" €/m²) – für Bad, Böden und Küche mehr zurücklegen.\")"),
    ("Finanzierung", f"={Z['beleih']}", PCT,
     f"=IF({Z['beleih']}<=1,0,IF({Z['beleih']}<=1.1,1,2))",
     f"=IF({Z['beleih']}<=1,\"Dein Eigenkapital deckt mindestens die Nebenkosten – gute Ausgangslage bei der Bank.\","
     f"\"Die Bank müsste \"&FIXED({Z['beleih']}*100,0)&\" % des Kaufpreises finanzieren. Das geht nur mit guter Bonität und meist mit Zinsaufschlag.\")"),
    ("Verkauf oder Bestand", f"=IF({VKJ},\"Verkauf\",\"Bestand\")", None,
     f"=IF(AND({VKJ},{A['halte']}<=10),1,0)",
     f"=IF(NOT({VKJ}),\"Du behältst die Immobilie: kein Makler, keine Verkaufssteuer. Der Wert ist eine Schätzung (\"&FIXED({A['wertpl']}*100,1)&\" % Wertsteigerung pro Jahr) – Geld fließt erst bei einem Verkauf oder über eine neue Beleihung.\",IF({A['halte']}<=10,\"Verkauf innerhalb von 10 Jahren: Der Gewinn ist steuerpflichtig (Spekulationsfrist).\",\"Verkauf nach mehr als 10 Jahren – der Gewinn ist steuerfrei.\"))"),
    ("Vermietungsstand", f"={A['vermietet']}", None,
     f"=IF({A['vermietet']}=\"Ja\",0,1)",
     f"=IF({A['vermietet']}=\"Ja\",\"Vermietet: Mietvertrag, Kaution und Zahlungseingänge prüfen. Du übernimmst den Mieter mit allen Rechten\","
     f"IF({NBJ},\"Neubau: vermietbar erst nach Fertigstellung\",\"Nicht vermietet: Leerstand und Kosten für die Mietersuche einplanen – dafür Neuvermietung zum Marktpreis\"))"
     f"&IF({A['leer']}>0,\". Die \"&{A['leer']}&\" Monate ohne Miete kosten dich einmalig ca. \"&FIXED({Z['leer_kn']},0)&\" € nach Steuern.\",\".\")"),
    ("Ferien- oder Kuranlage", f"={A['ferien']}", None,
     f"=IF({A['ferien']}=\"Ja\",2,0)",
     f"=IF({A['ferien']}=\"Ja\",\"Klären, ob Dauerwohnen und Dauervermietung laut Teilungserklärung und Bebauungsplan erlaubt sind. Banken finanzieren Ferienwohnungen oft schlechter.\","
     f"\"Normale Wohnanlage.\")"),
]
CK0 = 6
for i, (t, v, f, st, txt) in enumerate(CHECKS):
    r = CK0 + i
    an.cell(row=r, column=2, value=t).alignment = WRAP
    z = an.cell(row=r, column=3, value=v); z.alignment = Alignment(horizontal="right", vertical="top")
    if f:
        z.number_format = f
    an.cell(row=r, column=7, value=st)                                           # Status 0..3
    d = an.cell(row=r, column=4, value=f"=CHOOSE(G{r}+1,\"✔ gut\",\"⚠ prüfen\",\"✘ kritisch\",\"? erfragen\")")
    d.alignment = Alignment(horizontal="center", vertical="top")
    e = an.cell(row=r, column=5, value=txt); e.alignment = WRAP
    an.cell(row=r, column=6, value=f"=CHOOSE(G{r}+1,0,2,3,1)*100+{100-i}")        # Priorität für die Übersicht
    for c in range(2, 6):
        an.cell(row=r, column=c).border = RA
    an.row_dimensions[r].height = 31
CK1 = CK0 + len(CHECKS) - 1
for k, col in ((0, GRUEN), (1, GELB), (2, ROT), (3, GRAU_A)):
    an.conditional_formatting.add(f"D{CK0}:D{CK1}", FormulaRule(formula=[f"$G{CK0}={k}"], fill=col))
for c in "FG":
    an.column_dimensions[c].hidden = True

# Übersicht: die 4 wichtigsten Punkte
for k in range(1, 5):
    r = TOPR + k
    key = f"LARGE(Analyse!$F${CK0}:$F${CK1},{k})"
    m = f"MATCH({key},Analyse!$F${CK0}:$F${CK1},0)"
    ub.merge_cells(start_row=r, start_column=3, end_row=r, end_column=13)
    ic = ub.cell(row=r, column=2, value=f"=IF({key}<100,IF({k}=1,\"✔\",\"\"),LEFT(INDEX(Analyse!$D${CK0}:$D${CK1},{m}),1))")
    ic.font = Font(bold=True, size=13); ic.alignment = CEN
    tx = ub.cell(row=r, column=3, value=f"=IF({key}<100,IF({k}=1,\"Keine kritischen Punkte gefunden – trotzdem die Unterlagen prüfen.\",\"\"),"
                                       f"INDEX(Analyse!$B${CK0}:$B${CK1},{m})&\": \"&INDEX(Analyse!$E${CK0}:$E${CK1},{m}))")
    tx.alignment = Alignment(wrap_text=True, vertical="center"); tx.font = Font(size=10)
    for c in range(2, 14):
        ub.cell(row=r, column=c).fill = CARD; ub.cell(row=r, column=c).border = UL
    ub.row_dimensions[r].height = 30
    for sym, col in (("✘", R_), ("⚠", Y), ("?", GREY), ("✔", G)):
        ub.conditional_formatting.add(f"B{r}", FormulaRule(formula=[f"B{r}=\"{sym}\""], font=Font(bold=True, color=col)))

# Einschätzung zum Objekt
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
    items = OV.get(key) or ["(eigene Notizen)"]
    for j, it in enumerate(items):
        note_row(r, title if j == 0 else None, f"{icon}  {it}")
        r += 1

r += 1
sec(an, r, "3  Typische Fallen beim " + ("Wohnungskauf" if WEG_PY else "Neubau" if NB_PY else "Hauskauf") + " – und wie du dich schützt", 2, 5)
r += 1
an.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
for c, t in ((2, "Falle"), (5, "So schützt du dich")):
    z = an.cell(row=r, column=c, value=t); z.font = B
for c in range(2, 6):
    an.cell(row=r, column=c).fill = BAND
r += 1
FALLEN = [
    ("Beschlossene Sonderumlagen", "Protokolle der letzten 3 Eigentümerversammlungen lesen. Im Kaufvertrag regeln: Was vor der Übergabe beschlossen wurde, zahlt der Verkäufer."),
    ("Zu niedrige Rücklage der Gemeinschaft", "Stand des Rücklagenkontos und Wirtschaftsplan anfordern; anstehende Arbeiten (Dach, Fassade, Heizung) gegenrechnen."),
    ("Hausgeldrückstände des Verkäufers", "Bestätigung des Verwalters anfordern, dass keine Rückstände bestehen."),
    ("Haken im Mietvertrag", "Mietvertrag mit allen Nachträgen lesen: Staffel- oder Indexmiete, Kündigungsverzicht, Mietminderung, Kaution, Rückstände. Kontoauszüge der letzten Monate zeigen lassen."),
    ("Miete über dem Mietspiegel", "Mit der ortsüblichen Miete rechnen – bei einem Mieterwechsel kann die Miete sinken."),
    ("Falsche Wohnfläche", "Wohnflächenberechnung und Grundriss anfordern. Balkone und Terrassen zählen meist nur zu 25–50 %."),
    ("Stellplatz, Garten oder Keller nur „mündlich“", "In Teilungserklärung und Grundbuch prüfen, ob es Sondereigentum oder ein Sondernutzungsrecht ist."),
    ("Lasten im Grundbuch", "Grundbuchauszug Abteilung II lesen (Wegerecht, Nießbrauch, Vorkaufsrecht). Bei Unklarheiten den Notar fragen."),
    ("Verwalterzustimmung nötig (§ 12 WEG)", "In der Teilungserklärung nachsehen – sie kann die Eigentumsumschreibung verzögern."),
    ("Heizung und Energie", "Alter der Heizung und Energieausweis prüfen. Bei Klasse F–H mit Sanierungskosten und hohem CO₂-Kostenanteil rechnen."),
    ("Feuchtigkeit, Schimmel, alte Leitungen", "Bei Tageslicht besichtigen, Keller und Bad genau ansehen. Bei älteren Häusern einen Gutachter mitnehmen (ca. 300–600 €)."),
    ("Kaufvertrag unter Zeitdruck", "Vertragsentwurf mindestens 14 Tage vor dem Termin lesen. Die Finanzierungszusage muss vor dem Notartermin vorliegen."),
    ("Kaufpreisaufteilung vergessen", "Gebäudeanteil im Kaufvertrag festhalten (mehr AfA). Küche oder Inventar separat ausweisen – darauf fällt keine Grunderwerbsteuer an."),
    ("15-%-Grenze überschritten", "Renovierungen in den ersten 3 Jahren unter 15 % des Gebäudewerts (netto) halten, sonst sind sie nur über die AfA absetzbar."),
    ("Verkauf vor 10 Jahren", "Gewinne sind dann steuerpflichtig – die Haltedauer bewusst planen."),
    ("Maklerprovision", "Bei Wohnungen gilt meist die Halbteilung, wenn der Verkäufer den Makler beauftragt hat. Höhe vorher schriftlich klären."),
]
WEG_FALLEN = {"Beschlossene Sonderumlagen", "Zu niedrige Rücklage der Gemeinschaft", "Hausgeldrückstände des Verkäufers",
              "Stellplatz, Garten oder Keller nur „mündlich“", "Verwalterzustimmung nötig (§ 12 WEG)"}
if not WEG_PY:
    FALLEN = [f for f in FALLEN if f[0] not in WEG_FALLEN and f[0] != "Maklerprovision"]
    FALLEN[0:0] = [
        ("Instandhaltungsstau am Haus", "Dach, Fassade, Fenster, Heizung, Leitungen und Keller mit einem Bausachverständigen ansehen (ca. 500–800 €). Fällige Arbeiten vom Preis abziehen."),
        ("Wohnungen nicht genehmigt", "Bei Zwei- und Mehrfamilienhäusern beim Bauamt prüfen, ob alle Wohnungen genehmigt sind (Baugenehmigung, Brandschutz, Stellplätze). Sonst droht eine Nutzungsuntersagung."),
        ("Fehlende Zähler und Heizkostenabrechnung", "Ab zwei Mietparteien ist eine verbrauchsabhängige Heizkostenabrechnung Pflicht (HeizkostenV). Getrennte Strom- und Wärmezähler vorher prüfen."),
        ("Grenzen, Zufahrt und Baulasten", "Liegenschaftskarte und Baulastenverzeichnis prüfen: Stimmen Grenzen, Zufahrt und Leitungsrechte?"),
    ]
    FALLEN.append(("Maklerprovision", "Die Halbteilung (§ 656c BGB) gilt nur für Wohnungen und Einfamilienhäuser. Bei Zwei- und Mehrfamilienhäusern kann die volle Provision beim Käufer landen – Höhe vorher schriftlich klären."))
if NB_PY:
    FALLEN = [f for f in FALLEN if f[0] not in ("Feuchtigkeit, Schimmel, alte Leitungen", "Instandhaltungsstau am Haus", "Haken im Mietvertrag",
                                                "Fehlende Zähler und Heizkostenabrechnung", "Heizung und Energie")]
    FALLEN[0:0] = [
        ("Unklar, was im Preis steckt", "Baubeschreibung genau lesen: Grundstück, Bodenplatte, Hausanschlüsse, Ausbaustufe, Außenanlagen. Alles, was fehlt, vorher schriftlich anfragen."),
        ("Bauzeit und Mehrkosten", "Festpreis, Fertigstellungstermin und Vertragsstrafe in den Bauvertrag; Zahlungen nur nach Baufortschritt. Bauvertrag vor der Unterschrift prüfen lassen (Fachanwalt oder Verbraucherzentrale)."),
        ("Bereitstellungszinsen", "Mit der Bank eine bereitstellungszinsfreie Zeit von mindestens 12 Monaten vereinbaren – Bauzeiten ziehen sich."),
        ("Baumängel", "Bauabnahme mit einem unabhängigen Sachverständigen machen; Gewährleistung 5 Jahre (BGB) im Vertrag lassen."),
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
sec(an, r, "4  Tipps für Verhandlung und Kauf", 2, 5)
r += 1
TIPPS = [
    "Verhandle mit Zahlen: Preis = Zielfaktor × Jahreskaltmiete. Diese Rechnung zeigt der Prüfpunkt „Kaufpreisfaktor“.",
    "Ziehe bekannte Kosten vom Preis ab: " + ("Sonderumlagen, Instandhaltungsstau, Renovierungsbedarf." if WEG_PY else
                                               "fehlende Leistungen und Bauzeit-Kosten." if NB_PY else "Dach, Heizung, Fenster, Zähler – alles, was bald fällig ist."),
    "Hol dir vorab eine Finanzierungsbestätigung der Bank – damit bist du für Verkäufer ein ernsthafter Käufer.",
    "Mach dein Angebot schriftlich und knüpfe es an Bedingungen: vollständige Unterlagen, Finanzierung, Besichtigung.",
    "Lass dich nicht hetzen: Ein seriöser Verkäufer gibt dir Zeit für Unterlagen und Bank.",
    "Plane immer einen Puffer ein: Rücklage für mindestens 3–6 Monatsraten plus Reparaturen.",
]
for t in TIPPS:
    an.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    z = an.cell(row=r, column=2, value="•  " + t); z.alignment = WRAP
    an.row_dimensions[r].height = 17
    r += 1
an.cell(row=r + 1, column=2, value="Keine Steuer-, Rechts- oder Finanzberatung – im Zweifel Steuerberater oder Notar fragen.").font = KLEIN_I
an.freeze_panes = "A4"
setup_print(an)

# ================================================================ TEXTBAUSTEINE (Nachricht)
for c, w in zip("ABCDEFGHI", [2.5, 5, 26, 7, 7, 100, 7, 8, 12]):
    tb.column_dimensions[c].width = w
tb["B1"] = "Textbausteine für die Nachricht"; tb["B1"].font = TITEL
tb["B2"] = ("Spalte „Text“ darfst du frei ändern. „Aktiv“ entscheidet automatisch (1 = kommt in die Nachricht). "
            "„Frage“ = 1 bekommt eine Nummer. Leerzeile = ein Leerzeichen.")
tb["B2"].font = KLEIN_I
for c, t in enumerate(["Nr", "Wann?", "Aktiv", "Frage", "Text", "Zeile", "Frage-Nr", "fertig"], 2):
    z = tb.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
vm, ob, ort = A["vermietet"], A["objektart"], A["ort"]
SPACE = " "
BAUST = [
    ("immer", 1, 0, f"=\"Hallo \"&{A['ansprech']}&\",\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, f"=\"ich habe Ihre Anzeige gesehen (\"&{ob}&\" in \"&{ort}&\") und finde das Angebot wirklich interessant. Ich baue mir gerade Schritt für Schritt "
                    f"ein kleines Standbein mit vermieteten Immobilien auf und komme selbst aus der Gegend. Damit ich mir ein gutes Bild machen und Ihnen zügig "
                    f"eine Rückmeldung geben kann, hätte ich vorab ein paar Fragen:\""),
    ("immer", 1, 0, SPACE),
    ("wenn vermietet", f"=IF({vm}=\"Ja\",1,0)", 1, "Wie hoch sind die aktuelle Kaltmiete und die Nebenkostenvorauszahlung, seit wann besteht das Mietverhältnis und wann war die letzte Mieterhöhung? Gibt es eine Staffel- oder Indexmiete?"),
    ("wenn vermietet", f"=IF({vm}=\"Ja\",1,0)", 1, "Zahlt der Mieter zuverlässig, gab es Mietrückstände oder Streit, und wie hoch ist die Kaution?"),
    ("wenn nicht vermietet", f"=IF(OR({vm}=\"Ja\",{NBJ}),0,1)", 1, f"=\"Ab wann ist \"&IF({WEGJ},\"die Wohnung\",\"das Haus\")&\" frei, und ist sicher, dass bei der Übergabe niemand mehr dort wohnt?\""),
    ("wenn Neubau", f"=IF({NBJ},1,0)", 1, "Ist das Grundstück im Preis enthalten, und wo genau liegt es?"),
    ("wenn Neubau", f"=IF({NBJ},1,0)", 1, "Welche Leistungen sind im Preis enthalten (Bodenplatte, Hausanschlüsse, Ausbaustufe, Außenanlagen), und was würde die schlüsselfertige Variante kosten?"),
    ("wenn Neubau", f"=IF({NBJ},1,0)", 1, "Wie lange dauert der Bau, und gibt es einen Festpreis und einen verbindlichen Fertigstellungstermin?"),
    ("wenn WEG", f"=IF({WEGJ},1,0)", 1, "Wie hoch ist das Hausgeld, und wie teilt es sich auf (umlagefähig, nicht umlagefähig, Erhaltungsrücklage)?"),
    ("wenn WEG", f"=IF({WEGJ},1,0)", 1, "Wie hoch ist die Erhaltungsrücklage der Gemeinschaft aktuell, und wie viele Wohnungen gibt es im Haus?"),
    ("wenn WEG", f"=IF({WEGJ},1,0)", 1, "Sind Sonderumlagen beschlossen oder in Planung, oder stehen größere Arbeiten an – zum Beispiel an Dach, Fassade, Fenstern, Heizung oder Leitungen?"),
    ("wenn Haus", f"=IF(OR({WEGJ},{NBJ}),0,1)", 1, "Wie hoch waren die Nebenkosten im letzten Jahr (Heizung, Wasser, Müll, Versicherung, Grundsteuer), und gibt es getrennte Zähler für jede Wohnung?"),
    ("wenn Haus", f"=IF(OR({WEGJ},{NBJ}),0,1)", 1, "Sind alle Wohnungen baurechtlich genehmigt, und stehen größere Arbeiten an – zum Beispiel an Dach, Fassade, Fenstern oder Heizung?"),
    ("wenn Baujahr unbekannt", f"=IF({A['baujahr']}=0,1,0)", 1, "In welchem Jahr wurde das Haus gebaut?"),
    ("wenn Sonderumlage bekannt", f"=IF({A['sonder']}>0,1,0)", 1,
     f"=\"Zur bekannten Sonderumlage von \"&FIXED({A['sonder']},0)&\" €: Wann wird sie fällig, und wäre es möglich, dass Sie sie übernehmen oder der Kaufpreis entsprechend angepasst wird?\""),
    ("wenn Baujahr vor 1995", f"=IF(AND({A['baujahr']}<1995,NOT({NBJ})),1,0)", 1, "Wurden im Haus schon Wasser- und Abwasserleitungen, Elektrik, Fenster oder das Dach erneuert? Wenn ja, wann ungefähr?"),
    ("wenn kein Neubau", f"=IF({NBJ},0,1)", 1, "Welche Heizung hat das Haus, und wie alt ist sie?"),
    ("wenn Ferienanlage", f"=IF({A['ferien']}=\"Ja\",1,0)", 1, "Ist laut Teilungserklärung und Bebauungsplan ein dauerhaftes Wohnen und eine normale Dauervermietung erlaubt?"),
    ("wenn WEG", f"=IF({WEGJ},1,0)", 1, "Gehören Keller, Stellplatz oder Garten fest zur Wohnung (Sondereigentum oder Sondernutzungsrecht)?"),
    ("wenn kein Neubau", f"=IF({NBJ},0,1)", 1, "Sind Ihnen Mängel bekannt, zum Beispiel Feuchtigkeit, Schimmel oder frühere Wasserschäden?"),
    ("immer", 1, 1, f"=IF({NBJ},\"Ab wann wäre ein Vertragsabschluss möglich, und wie läuft die Zahlung ab (Raten nach Baufortschritt)?\",\"Warum wird \"&IF({WEGJ},\"die Wohnung\",\"das Haus\")&\" verkauft, und ab wann wäre ein Kauf möglich?\")"),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, f"=\"Wenn Sie die Unterlagen schon griffbereit haben, würde ich mich außerdem sehr freuen über: \"&IF({NBJ},\"Baubeschreibung, Grundriss mit Wohnflächenberechnung, Lageplan und einen Entwurf des Bau- bzw. Kaufvertrags\","
                    f"IF({WEGJ},\"Energieausweis, Wirtschaftsplan und letzte Hausgeldabrechnung, die Protokolle der letzten drei Eigentümerversammlungen, die Teilungserklärung\","
                    f"\"Energieausweis, Grundriss mit Wohnflächenberechnung, die letzte Nebenkostenabrechnung, die Baugenehmigung und Unterlagen zu Modernisierungen\"))"
                    f"&IF({vm}=\"Ja\",\" und den Mietvertrag\",\"\")&\". "
                    f"Das muss aber nicht sofort sein – vieles können wir sicher auch bei einer Besichtigung besprechen.\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, f"=\"Wann würde es Ihnen für eine Besichtigung passen? Ich bin zeitlich flexibel\"&IF({vm}=\"Ja\",\" und richte mich gern nach Ihnen und dem Mieter\",\"\")&\". "
                    f"Gern können Sie mich auch einfach kurz anrufen, falls das unkomplizierter ist.\""),
    ("immer", 1, 0, SPACE),
    ("immer", 1, 0, "Vielen Dank, dass Sie sich die Zeit für meine Fragen nehmen – ich weiß, dass das einiges ist. Ich freue mich auf Ihre Antwort und wünsche Ihnen bis dahin eine schöne Woche!"),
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
NMAX = 34
na["B2"] = (f"Fertig zum Kopieren: Zellen B5 bis B{4+NMAX} markieren → kopieren → in E-Mail oder Portal einfügen. Die Fragen passen sich dem Objekt an "
            "(vermietet, Baujahr, Sonderumlage …). Namen im Reiter „Eingaben“ (Abschnitt 9), Texte im Reiter „Textbausteine“ ändern.")
na["B2"].font = KLEIN_I; na["B2"].alignment = WRAP; na.row_dimensions[2].height = 28
sec(na, 4, "Deine Nachricht", 2, 2)
for k in range(1, NMAX + 1):
    r = 4 + k
    z = na.cell(row=r, column=2, value=f"=IFERROR(INDEX(Textbausteine!$I${TB0}:$I${TB1},MATCH({k},Textbausteine!$G${TB0}:$G${TB1},0)),\"\")")
    z.alignment = Alignment(wrap_text=True, vertical="top")
r = 6 + NMAX
sec(na, r, "Bevor du abschickst", 2, 2)
for i, t in enumerate(["Nur Fragen stellen, die die Anzeige nicht schon beantwortet – sonst wirkt es, als hättest du nicht gelesen.",
                       "Noch kein Preisangebot in der ersten Nachricht – erst Unterlagen und Besichtigung.",
                       "Antworten im Reiter „Eingaben“ nachtragen (" + ("Miete, Hausgeld, Rücklage, Sonderumlage" if WEG_PY else "Miete, Nebenkosten, Investitionen") + ") – die Rechnung passt sich an.",
                       "Erhaltene Unterlagen im Reiter „Checkliste“ abhaken."]):
    z = na.cell(row=r + 1 + i, column=2, value="•  " + t); z.alignment = WRAP; z.font = Font(size=10)
setup_print(na)

# ================================================================ CHECKLISTE
for c, w in zip("ABCDE", [2.5, 42, 14, 80, 24]):
    cl.column_dimensions[c].width = w
cl["B1"] = "Checkliste Unterlagen"; cl["B1"].font = TITEL
cl["B2"] = "Status per Auswahlliste setzen. Erst kaufen, wenn alles „geprüft“ ist."; cl["B2"].font = KLEIN_I
for c, t in enumerate(["Unterlage", "Status", "Worauf achten?", "Notiz"], 2):
    z = cl.cell(row=4, column=c, value=t); z.font, z.fill = WHITE_B, NAVYF
STV = dv(cl, "st", '"offen,angefragt,erhalten,geprüft,nicht nötig"')
UNTERL = [
    ("Energieausweis", "Klasse, Verbrauch, Alter der Heizung"),
    ("Grundbuchauszug", "Abt. II: Wegerecht, Nießbrauch, Vorkaufsrecht · Abt. III: Grundschulden (werden beim Kauf gelöscht)"),
    ("Teilungserklärung und Gemeinschaftsordnung", "Sondereigentum, Sondernutzungsrechte, Kostenverteilung, Vermietungsbeschränkungen, Verwalterzustimmung"),
    ("Protokolle der letzten 3 Eigentümerversammlungen", "Beschlossene Maßnahmen, Sonderumlagen, Streit, Hausgeldrückstände"),
    ("Wirtschaftsplan und letzte Jahresabrechnung", "Hausgeld, Aufteilung umlagefähig/nicht umlagefähig, Rücklage"),
    ("Stand der Erhaltungsrücklage", "Betrag auf dem Rücklagenkonto – reicht er für anstehende Arbeiten?"),
    ("Hausgeldbestätigung des Verwalters", "Keine Rückstände des Verkäufers"),
    ("Mietvertrag mit allen Nachträgen", "Miethöhe, Staffel/Index, Kaution, Kündigungsverzicht, Mieterhöhungen"),
    ("Nachweis der Mietzahlungen", "Kontoauszüge der letzten 6–12 Monate"),
    ("Letzte Nebenkostenabrechnung an den Mieter", "Nachzahlungen, Streitpunkte"),
    ("Grundriss und Wohnflächenberechnung", "Stimmt die Fläche? Balkon und Terrasse anteilig"),
    ("Rechnungen zu Modernisierungen", "Was wurde wann gemacht (Bad, Fenster, Heizung)?"),
    ("Baulastenverzeichnis (Auskunft der Gemeinde)", "Baulasten auf dem Grundstück"),
    ("Finanzierungszusage der Bank", "Liegt vor dem Notartermin vor"),
    ("Kaufvertragsentwurf", "14 Tage Prüfzeit; Sonderumlagen, Übergabe, Kaufpreisaufteilung (Gebäude, Inventar)"),
]
WEG_UNT = {"Teilungserklärung und Gemeinschaftsordnung", "Protokolle der letzten 3 Eigentümerversammlungen", "Wirtschaftsplan und letzte Jahresabrechnung",
           "Stand der Erhaltungsrücklage", "Hausgeldbestätigung des Verwalters"}
if not WEG_PY:
    UNTERL = [u for u in UNTERL if u[0] not in WEG_UNT]
    UNTERL[2:2] = [("Baugenehmigung und genehmigte Wohneinheiten", "Sind alle Wohnungen genehmigt? Auskunft beim Bauamt"),
                   ("Nebenkosten des Eigentümers (letztes Jahr)", "Heizung, Wasser, Müll, Gebäudeversicherung, Grundsteuer"),
                   ("Liegenschaftskarte / Lageplan", "Grenzen, Zufahrt, Leitungsrechte")]
    UNTERL = [(t, "14 Tage Prüfzeit; Übergabe, Gewährleistung, Kaufpreisaufteilung (Gebäude, Inventar)") if t == "Kaufvertragsentwurf" else (t, w) for t, w in UNTERL]
if NB_PY:
    UNTERL = [u for u in UNTERL if u[0] not in ("Mietvertrag mit allen Nachträgen", "Nachweis der Mietzahlungen", "Letzte Nebenkostenabrechnung an den Mieter",
                                                "Rechnungen zu Modernisierungen", "Nebenkosten des Eigentümers (letztes Jahr)")]
    UNTERL[0:0] = [("Baubeschreibung mit Ausbaustufe", "Was ist enthalten: Grundstück, Bodenplatte, Anschlüsse, Innenausbau, Außenanlagen?"),
                   ("Bauvertrag mit Festpreis und Zahlungsplan", "Fertigstellungstermin, Vertragsstrafe, Zahlung nach Baufortschritt, Gewährleistung 5 Jahre"),
                   ("Baugrundgutachten", "Tragfähigkeit, Grundwasser – sonst Mehrkosten bei der Bodenplatte")]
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

# ================================================================ VERKAUF
for c, w in zip("ABCDEFGH", [2.5, 46, 15, 15, 15, 16, 16, 16]):
    vs.column_dimensions[c].width = w
vs["B1"] = f'=IF({VKJ},"Was passiert, wenn du nach "&{A["halte"]}&" Jahren verkaufst","Was du nach "&{A["halte"]}&" Jahren im Bestand hast")'; vs["B1"].font = TITEL
vs["B2"] = "Haltedauer auf der „Übersicht“ ändern – alles hier passt sich an."; vs["B2"].font = KLEIN_I
IFV = lambda a, b: f'=IF({VKJ},"{a}","{b}")'
VK = [("h", IFV("1  Was du beim Verkauf bekommst", "1  Was dir die Immobilie im Bestand wert ist")),
      ("Kaufpreis heute (zum Vergleich)", f"={A['kp']}"), (IFV("Wert beim Verkauf", "Geschätzter Wert der Immobilie"), f"={Z['wertv']}"),
      (IFV("− Makler beim Verkauf", "− Makler (entfällt, du behältst die Immobilie)"), f"=-{Z['wertv']}*IF({VKJ},{A['vk']},0)"),
      (IFV("− Restschuld an die Bank", "− Restschuld (noch offen)"), f"=-{Z['rest']}"),
      (IFV("− Steuer auf den Verkaufsgewinn", "− Steuer (entfällt ohne Verkauf)"), f"=-{Z['stv']}"),
      ("t", IFV("→ Geld, das auf deinem Konto landet", "→ Dein Eigenkapital in der Immobilie"), "=SUM(C6:C9)"),
      ("h", "2  Dein Gewinn über die ganze Zeit"),
      (IFV("Geld beim Verkauf", "Eigenkapital in der Immobilie"), "=C10"), ("+ Summe aller Cashflows nach Steuern", f"={Z['sumcf']}"), ("− dein Eigenkapital", f"=-{Z['ek']}"),
      ("t", "→ DEIN GEWINN", "=SUM(C13:C15)"),
      ("Gewinn pro Jahr", f"=C16/{A['halte']}"), ("Rendite auf dein Eigenkapital p. a.", f"=IF({Z['irr']}<=-0.99,\"negativ\",{Z['irr']})")]
rr = 4
for it in VK:
    if it[0] == "h":
        rr += 1 if rr > 4 else 0
        sec(vs, rr, it[1], 2, 3)
    elif it[0] == "t":
        vs.cell(row=rr, column=2, value=it[1]).font = B
        z = vs.cell(row=rr, column=3, value=it[2]); z.number_format = EUR; z.font = Font(bold=True, size=12); z.fill = SUMF
    else:
        vs.cell(row=rr, column=2, value=it[0]).border = UL
        z = vs.cell(row=rr, column=3, value=it[1]); z.border = UL
        z.number_format = PCT if "Rendite" in it[0] else EUR
    rr += 1
assert vs["C6"].value == f"={Z['wertv']}" and vs["C13"].value == "=C10" and vs["C16"].value == "=SUM(C13:C15)"
VR = 21
sec(vs, VR, IFV("3  Vergleich: Verkauf nach … Jahren", "3  Vergleich: Bestand nach … Jahren"), 2, 8)
for c, t in enumerate(["nach", "Wert", "Restschuld", "Steuer", "Summe Cashflow", "GEWINN", "Gewinn pro Jahr"], 2):
    z = vs.cell(row=VR + 1, column=c, value=t); z.font, z.fill, z.border = B, BAND, RA
for i, n in enumerate([5, 10, 11, 15, 20, 25, 30]):
    r = VR + 2 + i; jr = H + n
    for c, v in enumerate([n, f"='Jahr für Jahr'!Y{jr}", f"='Jahr für Jahr'!Z{jr}", f"='Jahr für Jahr'!AA{jr}",
                           f"='Jahr für Jahr'!X{jr}", f"='Jahr für Jahr'!AB{jr}", f"=G{r}/B{r}"], 2):
        z = vs.cell(row=r, column=c, value=v); z.border = RA
        z.number_format = '0 "Jahre"' if c == 2 else EUR
vs.conditional_formatting.add(f"B{VR+2}:H{VR+8}", FormulaRule(formula=[f"$B{VR+2}={A['halte']}"], fill=SUMF, font=Font(bold=True)))
vs.cell(row=VR + 9, column=2, value=IFV("Nach 10 Jahren ist der Verkauf steuerfrei – deshalb der Sprung von 10 auf 11 Jahre.", "Im Bestand fallen weder Makler noch Verkaufssteuer an; der Wert ist eine Schätzung.")).font = KLEIN_I
bc = BarChart(); bc.title = "Dein Gewinn je nach Haltedauer"; bc.height, bc.width = 7.5, 15; bc.legend = None
bc.add_data(Reference(vs, min_col=7, min_row=VR + 1, max_row=VR + 8), titles_from_data=True)
bc.set_categories(Reference(vs, min_col=2, min_row=VR + 2, max_row=VR + 8))
bc.y_axis.numFmt = '#,##0 "€"'
axes(bc, 1)
vs.add_chart(bc, "E4")
setup_print(vs, landscape=True)

# ================================================================ BANKGESPRÄCH
bk.column_dimensions["A"].width = 2.5; bk.column_dimensions["B"].width = 48; bk.column_dimensions["C"].width = 24
bk["B1"] = "Investitionsübersicht für das Bankgespräch"; bk["B1"].font = TITEL
bk["B2"] = f'={A["objektart"]}&"  ·  "&{A["adresse"]}'; bk["B2"].font = B
BK = [("h", "Objekt"), ("Wohnfläche", f"={A['wfl']}", '0.0 "m²"'), ("Baujahr", f"={A['baujahr']}", "0"),
      ("Energieklasse", f"=IF({A['energie']}=\"\",\"–\",{A['energie']})", None), ("Vermietet", f"={A['vermietet']}", None),
      ("h", "Investition"), ("Kaufpreis", f"={A['kp']}", EUR), ("Kaufpreis pro m²", f"={Z['kpqm']}", EUR),
      ("Kaufnebenkosten", f"={Z['nk']}", EUR), ("Investitionen", f"={Z['inv']}", EUR), ("Gesamtinvestition", f"={Z['ges']}", EUR),
      ("h", "Finanzierung"), ("Eigenkapital", f"={Z['ek']}", EUR), ("Darlehen I", f"={Z['d1']}", EUR),
      ("  Zins / Tilgung / Bindung", f'=FIXED({A["z1"]}*100,2)&" % / "&FIXED({A["t1"]}*100,2)&" % / "&{A["bind"]}&" Jahre"', None),
      ("Darlehen II", f"={A['d2']}", EUR), ("Beleihung (Darlehen ÷ Kaufpreis)", f"={Z['beleih']}", PCT),
      ("Kapitaldienst pro Monat", f"={Z['kd']}", EUR2),
      ("h", "Rentabilität"), ("Nettokaltmiete pro Monat", f"={Z['nkm_m']}", EUR2), ("Bruttomietrendite", f"={Z['brutto']}", PCT),
      ("Kaufpreisfaktor", f"={Z['faktor']}", "0.0"),
      ("Kapitaldienstdeckung (Kaltmiete ÷ Kapitaldienst)", f"=IFERROR({Z['nkm_m']}/{Z['kd']},0)", "0.00"),
      ("Cashflow nach Steuern pro Monat", f"={Z['cfn']}", EUR2)]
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

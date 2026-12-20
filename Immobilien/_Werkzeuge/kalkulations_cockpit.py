"""Kalkulations-Cockpit (eigene Umsetzung, Aufbau angelehnt an ein Cockpit-Kalkulationstool):
Objekt & Investition · Miete, Rücklagen, Steuern · Bewirtschaftungskosten · Finanzierung (2 Darlehen) ·
Kennzahlen heute · Kennzahlen im Betrachtungsjahr · Jahr für Jahr (30 J.) · Verkauf · Bankgespräch · Einstellungen.
Alles mit Formeln, ein Wert je Annahme.

Aufruf: python3 kalkulations_cockpit.py AUSGABE_roh.xlsx [werte.json]
Danach: python3 excel_werte_speichern.py AUSGABE_roh.xlsx ZIEL.xlsx
"""
import json
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
OV = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else {}

BLAU = PatternFill("solid", fgColor="DDEBF7")
KOPF = PatternFill("solid", fgColor="1F3A5F")
BAND = PatternFill("solid", fgColor="E7EEF6")
SUMF = PatternFill("solid", fgColor="FCE4D6")
GRUEN, GELB, ROT = (PatternFill("solid", fgColor=c, bgColor=c) for c in ("C6EFCE", "FFEB9C", "FFC7CE"))
HF, B = Font(bold=True, color="FFFFFF"), Font(bold=True)
TITEL, H2, KLEIN = Font(bold=True, size=16), Font(bold=True, size=12, color="1F3A5F"), Font(italic=True, size=9, color="666666")
S_ = Side(style="thin", color="BFBFBF"); RA = Border(top=S_, bottom=S_, left=S_, right=S_)
EUR, EUR2, PCT, PCT2 = '#,##0 "€";[Red]-#,##0 "€"', '#,##0.00 "€";[Red]-#,##0.00 "€"', "0.0%", "0.00%"

wb = openpyxl.Workbook()
ck = wb.active; ck.title = "Cockpit"
ck["A1"] = OV.get("_titel", "Kalkulations-Cockpit – Buy & Hold"); ck["A1"].font = TITEL
ck["A2"] = OV.get("_hinweis", "Nur hellblaue Felder ändern – alles andere rechnet sich über Formeln. Keine Steuer-, Rechts- oder Finanzberatung.")
ck["A2"].font = KLEIN

JN = DataValidation(type="list", formula1='"Ja,Nein"'); ck.add_data_validation(JN)
SA = DataValidation(type="list", formula1='"Aktivieren,Sofort absetzen"'); ck.add_data_validation(SA)


def band(row, col, text, width=4):
    for c in range(col, col + width):
        ck.cell(row=row, column=c).fill = KOPF
    z = ck.cell(row=row, column=col, value=text); z.font = HF


# ---------------------------------------------------------------- Eingaben (linke Spalte A–D)
E = [  # key, Text, Einheit, Default, Format, Hinweis
    ("h", "Objekt"),
    ("adresse", "Adresse", "", "Musterstraße 1, 49401 Damme", None, ""),
    ("kuerzel", "Kürzel", "", "OBJ01", None, ""),
    ("kaufjahr", "Kaufjahr", "", 2027, "0", "für die Jahreszahlen im Verlauf"),
    ("wfl", "Wohnfläche", "m²", 80, "0.0", ""),
    ("baujahr", "Baujahr", "", 1964, "0", ""),
    ("h", "Kaufpreis und Kaufnebenkosten"),
    ("kp", "Kaufpreis", "€", 100000, EUR, ""),
    ("makler", "Makler (Käufer)", "%", 0.0357, PCT2, "üblich 3,57 % inkl. MwSt."),
    ("notar", "Notar", "%", 0.015, PCT2, "üblich 1,5 %"),
    ("grundbuch", "Grundbuchamt", "%", 0.005, PCT2, "üblich 0,5 %"),
    ("grest", "Grunderwerbsteuer", "%", 0.05, PCT2, "Niedersachsen 5 %"),
    ("nksonst", "Sonstige Kaufnebenkosten", "%", 0.0, PCT2, ""),
    ("h", "Anfängliche Investitionen (bei Kauf)"),
    ("inv1", "Investition 1 – Kosten", "€", 0, EUR, "z. B. Küche, Bad, Böden"),
    ("inv1s", "  steuerlich", "", "Aktivieren", None, "Aktivieren = über AfA, Sofort absetzen = Werbungskosten Jahr 1"),
    ("inv1w", "  erhöht den Wert um", "€", 0, EUR, ""),
    ("inv2", "Investition 2 – Kosten", "€", 0, EUR, ""),
    ("inv2s", "  steuerlich", "", "Aktivieren", None, ""),
    ("inv2w", "  erhöht den Wert um", "€", 0, EUR, ""),
    ("h", "Miete"),
    ("miete", "Kaltmiete Wohnfläche", "€/m²", 7.3, EUR2, ""),
    ("stellanz", "Stellplätze (Anzahl, extra vermietet)", "", 0, "0", ""),
    ("stellmiete", "Miete je Stellplatz", "€/Monat", 30, EUR, ""),
    ("msonst", "Sonstige Miete", "€/Monat", 0, EUR, "z. B. Garten, Keller"),
    ("mieterh", "Miete schrittweise auf ortsübliche anheben?", "Ja/Nein", "Nein", None, "nur bei Bestandsmiete unter Markt"),
    ("zielmiete", "  Ortsübliche Vergleichsmiete", "€/m²", 7.3, EUR2, ""),
    ("kapp", "  Kappungsgrenze in 3 Jahren", "%", 0.2, PCT, "20 %, angespannte Gemeinden 15 %"),
    ("h", "Hausgeld und Bewirtschaftung"),
    ("hg_uml", "Hausgeld umlagefähig (zahlt der Mieter)", "€/Monat", 170, EUR, "Heizung, Wasser, Müll, Versicherung …"),
    ("grundsteuer", "Grundsteuer (umlagefähig)", "€/Monat", 15, EUR, ""),
    ("hg_nu", "Hausgeld nicht umlagefähig", "€/Monat", 110, EUR, "Verwaltung + Instandhaltungsrücklage der WEG"),
    ("weg_rl", "  davon WEG-Rücklage", "€/Monat", 80, EUR, "steuerlich erst absetzbar, wenn die WEG sie ausgibt"),
    ("instand", "Eigene Instandhaltungsrücklage", "€/m² p. a.", 8, EUR2, "für deine Wohnung (Bad, Böden …)"),
    ("ausfall", "Kalkulatorischer Mietausfall", "% der Kaltmiete", 0.02, PCT, ""),
    ("h", "Finanzierung"),
    ("ekin", "EIGENKAPITAL (dein Einsatz)", "€", 20000, EUR, "Darlehen I = Gesamtinvestition − Eigenkapital − Darlehen II"),
    ("z1", "  Sollzins", "%", 0.044, PCT2, ""),
    ("t1", "  Anfängliche Tilgung", "%", 0.02, PCT2, ""),
    ("bind", "  Zinsbindung", "Jahre", 10, "0", ""),
    ("anschl", "  Anschlusszins danach", "%", 0.044, PCT2, ""),
    ("d2", "Darlehen II (z. B. KfW, Bausparer)", "€", 0, EUR, ""),
    ("z2", "  Sollzins", "%", 0.03, PCT2, ""),
    ("t2", "  Anfängliche Tilgung", "%", 0.04, PCT2, ""),
    ("h", "Steuern"),
    ("geb", "Gebäudeanteil am Kaufpreis", "%", 0.8, PCT, "Rest = Grundstück, nicht abschreibbar"),
    ("afa", "AfA-Satz", "% p. a.", 0.02, PCT, "Baujahr 1925–2022: 2 %, ab 2023: 3 %"),
    ("steuer", "Persönlicher Grenzsteuersatz", "%", 0.30, PCT, ""),
    ("h", "Prognose"),
    ("mietpl", "Mietsteigerung", "% p. a.", 0.015, PCT, ""),
    ("kostpl", "Kostensteigerung", "% p. a.", 0.02, PCT, ""),
    ("wertpl", "Wertsteigerung", "% p. a.", 0.01, PCT, ""),
    ("halte", "BETRACHTUNGSZEITPUNKT – Jahre nach Kauf", "Jahre", 10, "0", "1–30; Verkauf nach mehr als 10 Jahren steuerfrei"),
    ("vk", "Verkaufskosten (Makler)", "%", 0.0357, PCT2, ""),
]
A = {}
r = 4
ck.column_dimensions["A"].width = 44; ck.column_dimensions["B"].width = 11
ck.column_dimensions["C"].width = 16; ck.column_dimensions["D"].width = 44
for item in E:
    if item[0] == "h":
        r += 1 if r > 4 else 0
        band(r, 1, item[1]); r += 1
        continue
    k, t, e, v, f, q = item
    if k in OV:
        v, q = OV[k][0], (OV[k][1] if len(OV[k]) > 1 else q)
    ck.cell(row=r, column=1, value=t).border = RA
    ck.cell(row=r, column=2, value=e).border = RA
    z = ck.cell(row=r, column=3, value=v); z.fill, z.border = BLAU, RA
    if f:
        z.number_format = f
    ck.cell(row=r, column=4, value=q).font = KLEIN
    if k in ("mieterh",):
        JN.add(z.coordinate)
    if k in ("inv1s", "inv2s"):
        SA.add(z.coordinate)
    A[k] = f"$C${r}"
    r += 1
LASTIN = r
X = lambda k: f"Cockpit!{A[k]}"

# ---------------------------------------------------------------- Zwischenrechnungen (rechte Spalte F–I, unten)
ck.column_dimensions["E"].width = 3
for c, w in zip("FGHI", [44, 16, 16, 40]):
    ck.column_dimensions[c].width = w
Z = {}


def calc(row, key, text, formula, fmt=EUR, hint="", bold=False):
    ck.cell(row=row, column=6, value=text).font = B if bold else Font()
    z = ck.cell(row=row, column=7, value=formula)
    if fmt:
        z.number_format = fmt
    if bold:
        z.font = B; z.fill = SUMF
    if hint:
        ck.cell(row=row, column=9, value=hint).font = KLEIN
    Z[key] = f"$G${row}"


R0 = 48
band(R0, 6, "Investition und Finanzierung")
NKQ = f"({A['makler']}+{A['notar']}+{A['grundbuch']}+{A['grest']}+{A['nksonst']})"
calc(R0 + 1, "nk", "Kaufnebenkosten", f"={A['kp']}*{NKQ}", hint="Makler + Notar + Grundbuch + Grunderwerbsteuer")
calc(R0 + 2, "inv", "Anfängliche Investitionen", f"={A['inv1']}+{A['inv2']}")
calc(R0 + 3, "ges", "Gesamtinvestition", f"={A['kp']}+G{R0+1}+G{R0+2}", bold=True)
calc(R0 + 4, "d1", "Darlehen I", f"=MAX(0,G{R0+3}-{A['ekin']}-{A['d2']})", hint="Gesamtinvestition − Eigenkapital − Darlehen II")
calc(R0 + 5, "dar", "Darlehen gesamt", f"=G{R0+4}+{A['d2']}")
calc(R0 + 6, "ek", "Eigenkapital", f"=G{R0+3}-G{R0+5}", bold=True, hint="deine Eingabe (höchstens die Gesamtinvestition)")
calc(R0 + 7, "r1", "Rate Darlehen I pro Monat", f"=G{R0+4}*({A['z1']}+{A['t1']})/12", EUR2)
calc(R0 + 8, "r2", "Rate Darlehen II pro Monat", f"={A['d2']}*({A['z2']}+{A['t2']})/12", EUR2)
calc(R0 + 9, "grenze15", "15-%-Grenze (brutto) für Renovierung in den ersten 3 Jahren", f"=0.15*{A['geb']}*({A['kp']}+G{R0+1})*1.19",
     hint="darüber: anschaffungsnahe Kosten → nur AfA")
calc(R0 + 10, "inv_akt", "Investitionen mit AfA (aktiviert)",
     f"=IF(G{R0+2}>G{R0+9},G{R0+2},IF({A['inv1s']}=\"Aktivieren\",{A['inv1']},0)+IF({A['inv2s']}=\"Aktivieren\",{A['inv2']},0))",
     hint="über der 15-%-Grenze automatisch alles aktiviert")
calc(R0 + 11, "inv_sof", "Investitionen sofort absetzbar (Jahr 1)", f"=G{R0+2}-G{R0+10}")
calc(R0 + 12, "afab", "AfA-Basis", f"=({A['kp']}+G{R0+1})*{A['geb']}+G{R0+10}")
calc(R0 + 13, "wert0", "Wert nach Investitionen", f"={A['kp']}+{A['inv1w']}+{A['inv2w']}")
calc(R0 + 14, "empf_rl", "Empfohlene eigene Instandhaltungsrücklage", f"=MAX(0,({A['geb']}*{A['kp']}*1.5/80-12*{A['weg_rl']})/{A['wfl']})", EUR2,
     hint="€/m² p. a. – Faustformel Gebäudewert × 1,5 ÷ 80 minus WEG-Rücklage")
calc(R0 + 15, "anz15", "Renovierung über der 15-%-Grenze?", f'=IF(G{R0+2}>G{R0+9},"Ja – nur über AfA absetzbar","Nein")', None)

# ---------------------------------------------------------------- Jahr für Jahr (Motor)
jt = wb.create_sheet("Jahr für Jahr")
jt["A1"] = "Jahr für Jahr – alle Werte aus dem Cockpit"; jt["A1"].font = TITEL
jt["A2"] = ("Raten monatlich, Zinsen und Tilgung monatsgenau. Steuer: Nettokaltmiete − Mietausfall − (nicht umlagefähiges Hausgeld ohne WEG-Rücklage) "
            "− Zinsen − AfA − sofort absetzbare Investitionen. Eigene Instandhaltungsrücklage ist Vorsorge, keine Werbungskosten.")
jt["A2"].font = KLEIN
H = 4
SP = ["Jahr", "Kalenderjahr", "Zins Darl. I", "Nettokaltmiete", "Umlagefähig (Mieter)", "Warmmiete", "Mietausfall", "Hausgeld nicht uml.",
      "davon WEG-Rücklage", "Eigene Instandh.-Rückl.", "Schuld I Anfang", "Schuld I Ende", "Zinsen I", "Tilgung I", "Schuld II Anfang",
      "Schuld II Ende", "Zinsen II", "Tilgung II", "Cashflow operativ", "AfA", "Zu versteuern", "Steuer (− = Erstattung)",
      "Cashflow nach Steuern", "Summe Cashflow", "Wert", "Restschuld gesamt", "Steuer bei Verkauf", "Vermögenszuwachs bei Verkauf",
      "Cashflow pro Monat"]
for c, t in enumerate(SP, 1):
    z = jt.cell(row=H, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, RA
    z.alignment = Alignment(wrap_text=True, vertical="center")
jt.row_dimensions[H].height = 45
for j in range(1, 31):
    rr = H + j
    kf = f"(1+{X('kostpl')})^(A{rr}-1)"
    qm = (f"IF({X('mieterh')}=\"Ja\",MAX({X('miete')},MIN({X('zielmiete')}*(1+{X('mietpl')})^(A{rr}-1),"
          f"{X('miete')}*(1+{X('kapp')})^INT((A{rr}+1)/3))),{X('miete')}*(1+{X('mietpl')})^(A{rr}-1))")
    q1, q2 = f"(1+C{rr}/12)", f"(1+{X('z2')}/12)"
    F = {
        1: j,
        2: f"={X('kaufjahr')}+A{rr}-1",
        3: f"=IF(A{rr}<={X('bind')},{X('z1')},{X('anschl')})",
        4: f"=({qm}*{X('wfl')}+{X('stellanz')}*{X('stellmiete')}+{X('msonst')})*12",
        5: f"=({X('hg_uml')}+{X('grundsteuer')})*12*{kf}",
        6: f"=D{rr}+E{rr}",
        7: f"=-({qm}*{X('wfl')})*12*{X('ausfall')}",
        8: f"=-{X('hg_nu')}*12*{kf}",
        9: f"=-{X('weg_rl')}*12*{kf}",
        10: f"=-{X('instand')}*{X('wfl')}*{kf}",
        11: f"=Cockpit!{Z['d1']}" if j == 1 else f"=L{rr-1}",
        12: f"=IF(K{rr}<=0,0,MAX(0,K{rr}*{q1}^12-Cockpit!{Z['r1']}*({q1}^12-1)/(C{rr}/12)))",
        13: f"=IF(K{rr}<=0,0,IF(L{rr}=0,K{rr}*C{rr}/2,12*Cockpit!{Z['r1']}-(K{rr}-L{rr})))",
        14: f"=K{rr}-L{rr}",
        15: f"={X('d2')}" if j == 1 else f"=P{rr-1}",
        16: f"=IF(O{rr}<=0,0,MAX(0,O{rr}*{q2}^12-Cockpit!{Z['r2']}*({q2}^12-1)/({X('z2')}/12)))",
        17: f"=IF(O{rr}<=0,0,IF(P{rr}=0,O{rr}*{X('z2')}/2,12*Cockpit!{Z['r2']}-(O{rr}-P{rr})))",
        18: f"=O{rr}-P{rr}",
        19: f"=F{rr}-E{rr}+G{rr}+H{rr}+J{rr}-M{rr}-N{rr}-Q{rr}-R{rr}",
        20: f"=Cockpit!{Z['afab']}*{X('afa')}",
        21: f"=D{rr}+G{rr}+(H{rr}-I{rr})-M{rr}-Q{rr}-T{rr}-IF(A{rr}=1,Cockpit!{Z['inv_sof']},0)",
        22: f"=U{rr}*{X('steuer')}",
        23: f"=S{rr}-V{rr}",
        24: f"=W{rr}" if j == 1 else f"=X{rr-1}+W{rr}",
        25: f"=Cockpit!{Z['wert0']}*(1+{X('wertpl')})^A{rr}",
        26: f"=L{rr}+P{rr}",
        27: (f"=IF(A{rr}>10,0,MAX(0,Y{rr}*(1-{X('vk')})-({X('kp')}+Cockpit!{Z['nk']}+Cockpit!{Z['inv_akt']}-SUM($T${H+1}:T{rr})))*{X('steuer')})"),
        28: f"=Y{rr}*(1-{X('vk')})-Z{rr}-AA{rr}+X{rr}-Cockpit!{Z['ek']}",
        29: f"=W{rr}/12",
    }
    for c, v in F.items():
        z = jt.cell(row=rr, column=c, value=v); z.border = RA
        z.number_format = "0" if c in (1, 2) else PCT2 if c == 3 else EUR
jt.conditional_formatting.add(f"A{H+1}:AC{H+30}", FormulaRule(formula=[f"$A{H+1}={X('halte')}"], fill=SUMF, font=Font(bold=True)))
for c in range(1, 30):
    jt.column_dimensions[L(c)].width = 6 if c == 1 else 9 if c in (2, 3) else 12
jt.freeze_panes = f"C{H+1}"
RNG = lambda col: f"'Jahr für Jahr'!${col}${H+1}:${col}${H+30}"
IX = lambda col: f"INDEX({RNG(col)},{A['halte']})"
J1 = lambda col: f"'Jahr für Jahr'!{col}{H+1}"

lc = LineChart(); lc.title = "Wert und Restschuld"; lc.height, lc.width = 8, 16
lc.add_data(Reference(jt, min_col=25, min_row=H, max_row=H + 30), titles_from_data=True)
lc.add_data(Reference(jt, min_col=26, min_row=H, max_row=H + 30), titles_from_data=True)
lc.set_categories(Reference(jt, min_col=2, min_row=H + 1, max_row=H + 30))
jt.add_chart(lc, "A37")
cc = LineChart(); cc.title = "Cashflow nach Steuern pro Monat"; cc.height, cc.width = 8, 14
cc.add_data(Reference(jt, min_col=29, min_row=H, max_row=H + 30), titles_from_data=True)
cc.set_categories(Reference(jt, min_col=2, min_row=H + 1, max_row=H + 30))
jt.add_chart(cc, "J37")
vc = BarChart(); vc.title = "Vermögenszuwachs bei Verkauf im Jahr …"; vc.height, vc.width = 8, 14
vc.add_data(Reference(jt, min_col=28, min_row=H, max_row=H + 30), titles_from_data=True)
vc.set_categories(Reference(jt, min_col=2, min_row=H + 1, max_row=H + 30))
jt.add_chart(vc, "R37")

# ---------------------------------------------------------------- Kennzahlen heute / im Betrachtungsjahr (rechts oben im Cockpit)
band(4, 6, "Kennzahlen heute (Jahr 1, pro Monat)")
K = [
    ("warm", "Warmmiete", f"={J1('F')}/12", EUR2),
    ("bew", "− Bewirtschaftungskosten", f"=({J1('E')}-{J1('G')}-{J1('H')}-{J1('J')})/-12", EUR2),
    ("zins", "− Zinsen", f"=-({J1('M')}+{J1('Q')})/12", EUR2),
    ("tilg", "− Tilgung", f"=-({J1('N')}+{J1('R')})/12", EUR2),
    ("cfop", "→ Cashflow operativ", f"={J1('S')}/12", EUR2),
    ("st", "− Steuern (+ = Erstattung)", f"=-{J1('V')}/12", EUR2),
    ("cfn", "→ CASHFLOW NACH STEUERN", f"={J1('W')}/12", EUR2),
    ("vz", "Vermögenszuwachs (Cashflow + Tilgung)", f"=G11-G8", EUR2),
    ("nkm", "Nettokaltmiete pro Jahr", f"={J1('D')}", EUR),
    ("brutto", "Bruttomietrendite", f"=G13/{A['kp']}", PCT),
    ("faktor", "Kaufpreisfaktor", f"={A['kp']}/G13", "0.0"),
    ("netto", "Nettomietrendite", f"=({J1('D')}+{J1('G')}+{J1('H')})/Cockpit!{Z['ges']}", PCT),
    ("ekr", "Eigenkapitalrendite p. a. (Jahr 1)", f"=IFERROR(({J1('W')}+{J1('N')}+{J1('R')})/Cockpit!{Z['ek']},0)", PCT),
    ("zinsrisk", "Zinsänderungsrisiko: Zins Darl. I für Cashflow 0", f"=IFERROR({A['z1']}+G11*12/(Cockpit!{Z['d1']}*(1-{A['steuer']})),0)", PCT2),
]
for i, (k, t, f, fm) in enumerate(K):
    rr = 5 + i
    ck.cell(row=rr, column=6, value=t).font = B if t.isupper() or t.startswith("→") else Font()
    z = ck.cell(row=rr, column=7, value=f); z.number_format = fm
    if t.isupper():
        z.font = B
    Z[k] = f"$G${rr}"
ck.cell(row=18, column=9, value="steigt der Zins nach der Bindung darüber, zahlst du zu").font = KLEIN
for k, rng in (("cfn", "G11"), ("brutto", "G14"), ("netto", "G16"), ("ekr", "G17"), ("cfop", "G9")):
    key = {"cfn": "cf", "cfop": "cf", "brutto": "brutto", "netto": "netto", "ekr": "ekr"}[k]
    ck.conditional_formatting.add(rng, FormulaRule(formula=[f"{rng}>=Einstellungen!$C${ {'brutto':5,'netto':6,'ekr':7,'cf':8}[key] }"], fill=GRUEN))
    ck.conditional_formatting.add(rng, FormulaRule(formula=[f"AND({rng}<Einstellungen!$C${ {'brutto':5,'netto':6,'ekr':7,'cf':8}[key] },{rng}>=Einstellungen!$D${ {'brutto':5,'netto':6,'ekr':7,'cf':8}[key] })"], fill=GELB))
    ck.conditional_formatting.add(rng, FormulaRule(formula=[f"{rng}<Einstellungen!$D${ {'brutto':5,'netto':6,'ekr':7,'cf':8}[key] }"], fill=ROT))

band(21, 6, "Im Betrachtungsjahr (Verkauf am Ende)")
ck["F22"] = '="Betrachtungszeitpunkt: "&' + A["halte"] + '&" Jahre nach Kauf (Jahr "&(' + A["kaufjahr"] + '+' + A["halte"] + '-1)&")"'
ck["F22"].font = B
FU = [
    ("Nettokaltmiete pro Monat", f"={IX('D')}/12", EUR2),
    ("Cashflow nach Steuern pro Monat", f"={IX('W')}/12", EUR2),
    ("Wert der Immobilie", f"={IX('Y')}", EUR),
    ("Restschuld", f"={IX('Z')}", EUR),
    ("Summe Cashflow bis dahin", f"={IX('X')}", EUR),
    ("Steuer bei Verkauf", f"={IX('AA')}", EUR),
    ("Geld beim Verkauf (nach Makler, Schulden, Steuer)", f"=G25*(1-{A['vk']})-G26-G28", EUR),
    ("VERMÖGENSZUWACHS", f"={IX('AB')}", EUR),
    ("RENDITE AUF DEIN EIGENKAPITAL P. A.", "=IRR(G90:AK90)", PCT),
]
for i, (t, f, fm) in enumerate(FU):
    rr = 23 + i
    ck.cell(row=rr, column=6, value=t).font = B if t.isupper() else Font()
    z = ck.cell(row=rr, column=7, value=f); z.number_format = fm
    if t.isupper():
        z.font = B; z.fill = SUMF
# Zahlungsreihe für IRR (Zeile 89/90, Spalte G..AK = Jahr 0..30)
ck.cell(row=89, column=6, value="Zahlungsreihe für die Rendite").font = KLEIN
for c in range(31):
    col = 7 + c
    ck.cell(row=89, column=col, value=f"Jahr {c}").font = KLEIN
    v = (f"=-Cockpit!{Z['ek']}" if c == 0 else
         f"=IF({c}<{A['halte']},'Jahr für Jahr'!W{H+c},IF({c}={A['halte']},'Jahr für Jahr'!W{H+c}+$G$29,0))")
    z = ck.cell(row=90, column=col, value=v); z.number_format = EUR; z.font = KLEIN

band(34, 6, "Hinweise")
NOTES = [
    '=IF(G11>=0,"✔ Die Wohnung trägt sich selbst.","✘ Du zahlst im 1. Jahr "&TEXT(-G11,"0")&" € im Monat zu.")',
    f'=IF(Cockpit!{Z["anz15"]}="Nein","✔ Renovierung unter der 15-%-Grenze.","⚠ Renovierung über der 15-%-Grenze – nur über AfA.")',
    f'=IF({A["instand"]}>=Cockpit!{Z["empf_rl"]},"✔ Eigene Instandhaltungsrücklage reicht.","⚠ Eigene Rücklage unter der Empfehlung von "&TEXT(Cockpit!{Z["empf_rl"]},"0")&" €/m².")',
    '=IF(G18>' + A["anschl"] + ',"✔ Zinsanstieg nach der Bindung verkraftbar.","⚠ Anschlusszins höher als dein Zins für Cashflow 0.")',
]
for i, f in enumerate(NOTES):
    ck.cell(row=35 + i, column=6, value=f)

ck.freeze_panes = "A4"

# ---------------------------------------------------------------- Verkauf (anschaulich)
vs = wb.create_sheet("Verkauf")
vs["A1"] = f'="Was passiert, wenn du nach "&{X("halte")}&" Jahren verkaufst"'; vs["A1"].font = TITEL
vs["A2"] = "Betrachtungszeitpunkt im Cockpit ändern – alles hier passt sich an."; vs["A2"].font = KLEIN
VK = [
    ("h", "1  Was du beim Verkauf bekommst"),
    ("Kaufpreis heute", f"={X('kp')}"),
    ("Wert beim Verkauf", f"=Cockpit!$G$25"),
    ("− Makler beim Verkauf", f"=-C6*{X('vk')}"),
    ("− Restschuld an die Bank", "=-Cockpit!$G$26"),
    ("− Steuer auf den Verkaufsgewinn", "=-Cockpit!$G$28"),
    ("t", "→ Geld, das beim Verkauf auf deinem Konto landet", "=SUM(C6:C9)"),
    ("h", "2  Dein Gewinn über die ganze Zeit"),
    ("Geld beim Verkauf", "=C10"),
    ("+ Summe aller Cashflows nach Steuern", "=Cockpit!$G$27"),
    ("− dein Eigenkapital", f"=-Cockpit!{Z['ek']}"),
    ("t", "→ DEIN GEWINN", "=SUM(C12:C14)"),
    ("Gewinn pro Jahr", f"=C15/{X('halte')}"),
    ("Rendite auf dein Eigenkapital p. a.", "=Cockpit!$G$31"),
]
rr = 4
for it in VK:
    if it[0] == "h":
        vs.cell(row=rr, column=1, value=it[1]).font = H2
    elif it[0] == "t":
        vs.cell(row=rr, column=1, value=it[1]).font = B
        z = vs.cell(row=rr, column=3, value=it[2]); z.number_format = EUR; z.font = Font(bold=True, size=12); z.fill = SUMF
    else:
        vs.cell(row=rr, column=1, value=it[0])
        z = vs.cell(row=rr, column=3, value=it[1]); z.number_format = PCT if "Rendite" in it[0] else EUR
    rr += 1
vs.cell(row=20, column=1, value="3  Vergleich: Verkauf nach … Jahren").font = H2
for c, t in enumerate(["Verkauf nach", "Wert", "Restschuld", "Steuer", "Summe Cashflow", "GEWINN", "Gewinn pro Jahr"], 1):
    z = vs.cell(row=21, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, RA
for i, n in enumerate([5, 10, 11, 15, 20, 25, 30]):
    rr = 22 + i; jr = H + n
    for c, v in enumerate([n, f"='Jahr für Jahr'!Y{jr}", f"='Jahr für Jahr'!Z{jr}", f"='Jahr für Jahr'!AA{jr}",
                           f"='Jahr für Jahr'!X{jr}", f"='Jahr für Jahr'!AB{jr}", f"=F{rr}/A{rr}"], 1):
        z = vs.cell(row=rr, column=c, value=v); z.border = RA
        z.number_format = '0 "Jahre"' if c == 1 else EUR
vs.conditional_formatting.add("A22:G28", FormulaRule(formula=[f"$A22={X('halte')}"], fill=SUMF))
vs.cell(row=29, column=1, value="Nach 10 Jahren ist der Verkauf steuerfrei – deshalb der Sprung von 10 auf 11 Jahre.").font = KLEIN
for c, w in zip("ABCDEFG", [46, 14, 16, 14, 16, 16, 16]):
    vs.column_dimensions[c].width = w
bc = BarChart(); bc.title = "Dein Gewinn je nach Haltedauer"; bc.height, bc.width = 8, 16
bc.add_data(Reference(vs, min_col=6, min_row=21, max_row=28), titles_from_data=True)
bc.set_categories(Reference(vs, min_col=1, min_row=22, max_row=28))
vs.add_chart(bc, "I4")

# ---------------------------------------------------------------- Bankgespräch (druckfertige Übersicht)
bk = wb.create_sheet("Bankgespräch")
bk["A1"] = "Investitionsübersicht für das Bankgespräch"; bk["A1"].font = TITEL
bk["A2"] = f'={X("adresse")}&"  ·  "&{X("kuerzel")}'; bk["A2"].font = B
BK = [
    ("h", "Objekt"), ("Wohnfläche", f"={X('wfl')}", '0.0 "m²"'), ("Baujahr", f"={X('baujahr')}", "0"),
    ("Kaufpreis", f"={X('kp')}", EUR), ("Kaufpreis pro m²", f"={X('kp')}/{X('wfl')}", EUR),
    ("Kaufnebenkosten", f"=Cockpit!{Z['nk']}", EUR), ("Anfängliche Investitionen", f"=Cockpit!{Z['inv']}", EUR),
    ("Gesamtinvestition", f"=Cockpit!{Z['ges']}", EUR),
    ("h", "Finanzierung"), ("Eigenkapital", f"=Cockpit!{Z['ek']}", EUR), ("Darlehen I", f"=Cockpit!{Z['d1']}", EUR),
    ("  Zins / Tilgung", f'=TEXT({X("z1")}*100,"0.00")&" % / "&TEXT({X("t1")}*100,"0.00")&" %"', None),
    ("Darlehen II", f"={X('d2')}", EUR), ("Beleihung (Darlehen ÷ Kaufpreis)", f"=Cockpit!{Z['dar']}/{X('kp')}", PCT),
    ("Kapitaldienst pro Monat", f"=Cockpit!{Z['r1']}+Cockpit!{Z['r2']}", EUR2),
    ("h", "Rentabilität"), ("Nettokaltmiete pro Monat", f"=Cockpit!$G$13/12", EUR2), ("Bruttomietrendite", "=Cockpit!$G$14", PCT),
    ("Kaufpreisfaktor", "=Cockpit!$G$15", "0.0"),
    ("Kapitaldienstdeckung (Kaltmiete ÷ Kapitaldienst)", f"=(Cockpit!$G$13/12)/(Cockpit!{Z['r1']}+Cockpit!{Z['r2']})", "0.00"),
    ("Cashflow nach Steuern pro Monat", "=Cockpit!$G$11", EUR2),
]
rr = 4
for it in BK:
    if it[0] == "h":
        for c in (1, 2):
            bk.cell(row=rr, column=c).fill = KOPF
        bk.cell(row=rr, column=1, value=it[1]).font = HF
    else:
        bk.cell(row=rr, column=1, value=it[0]).border = RA
        z = bk.cell(row=rr, column=2, value=it[1]); z.border = RA
        if it[2]:
            z.number_format = it[2]
    rr += 1
bk.column_dimensions["A"].width = 46; bk.column_dimensions["B"].width = 22

# ---------------------------------------------------------------- Einstellungen (Ampel)
es = wb.create_sheet("Einstellungen")
es["A1"] = "Einstellungen – Schwellen für die Ampelfarben im Cockpit"; es["A1"].font = TITEL
es["A2"] = "Grün ab dem ersten Wert, Gelb ab dem zweiten, darunter Rot."; es["A2"].font = KLEIN
for c, t in enumerate(["Kennzahl", "", "Grün ab", "Gelb ab"], 1):
    z = es.cell(row=4, column=c, value=t); z.font, z.fill = HF, KOPF
for i, (t, g, y, f) in enumerate([("Bruttomietrendite", 0.06, 0.05, PCT), ("Nettomietrendite", 0.04, 0.03, PCT),
                                  ("Eigenkapitalrendite", 0.10, 0.05, PCT), ("Cashflow pro Monat", 0, -100, EUR)]):
    es.cell(row=5 + i, column=1, value=t)
    for c, v in ((3, g), (4, y)):
        z = es.cell(row=5 + i, column=c, value=v); z.fill = BLAU; z.number_format = f
es.column_dimensions["A"].width = 30

wb.active = 0
wb.save(OUT)
print("ok", OUT)

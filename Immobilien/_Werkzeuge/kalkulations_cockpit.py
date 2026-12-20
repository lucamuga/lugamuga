"""Kalkulations-Cockpit im Spalten-Layout (6 Blöcke nebeneinander, ):
Objekt und Investition · Miete, Steuern, Rücklagen · Bewirtschaftungskosten · Finanzierung · Kennzahlen heute · Kennzahlen in der Zukunft.
Dazu: Jahr für Jahr (30 J.), Verkauf, Bankgespräch, Einstellungen. Alles mit Formeln, kein Blattschutz, ein Wert je Annahme.
Erläuterungen zu den Eingaben stehen als Kommentar an der Beschriftung.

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



# ---------------------------------------------------------------- Cockpit im Spalten-Layout (6 Blöcke nebeneinander)
from openpyxl.comments import Comment

H = 4  # Kopfzeile im Blatt „Jahr für Jahr“
RNG = lambda col: f"'Jahr für Jahr'!${col}${H+1}:${col}${H+30}"
J1 = lambda col: f"'Jahr für Jahr'!{col}{H+1}"
BLOCKS = ["Objekt und Investition", "Miete, Steuern, Rücklagen", "Bewirtschaftungskosten", "Finanzierung",
          "Kennzahlen heute", "Kennzahlen in der Zukunft"]
COL = lambda b: 1 + b * 4                      # erste Spalte des Blocks
for b, t in enumerate(BLOCKS):
    c = COL(b)
    for cc in range(c, c + 3):
        ck.cell(row=4, column=cc).fill = KOPF
    ck.cell(row=4, column=c, value=t).font = Font(bold=True, color="FFFFFF", size=12)
    ck.column_dimensions[L(c)].width = 34
    ck.column_dimensions[L(c + 1)].width = 8
    ck.column_dimensions[L(c + 2)].width = 14
    ck.column_dimensions[L(c + 3)].width = 2
ck.row_dimensions[4].height = 22
CUR = {b: 6 for b in range(6)}
A, Z = {}, {}


def sub(b, text):
    r = CUR[b] + (1 if CUR[b] > 6 else 0)
    c = COL(b)
    for cc in range(c, c + 3):
        ck.cell(row=r, column=cc).fill = BAND
    ck.cell(row=r, column=c, value=text).font = H2
    CUR[b] = r + 1


def _hint(cell, text):
    if text:
        cell.comment = Comment(text, "Kalkulation")


def inp(b, k, t, e, v, f=None, q=""):
    if k in OV:
        v = OV[k][0]
        q = OV[k][1] if len(OV[k]) > 1 else q
    r, c = CUR[b], COL(b)
    lab = ck.cell(row=r, column=c, value=t); lab.border = RA
    if t.isupper():
        lab.font = B
    ck.cell(row=r, column=c + 1, value=e).border = RA
    z = ck.cell(row=r, column=c + 2, value=v); z.fill, z.border = BLAU, RA
    if f:
        z.number_format = f
    _hint(lab, q)
    A[k] = f"${L(c+2)}${r}"
    CUR[b] = r + 1
    return z


def out(b, k, t, formula, f=EUR, e="", bold=False, q=""):
    r, c = CUR[b], COL(b)
    lab = ck.cell(row=r, column=c, value=t)
    if bold or t.isupper():
        lab.font = B
    ck.cell(row=r, column=c + 1, value=e)
    z = ck.cell(row=r, column=c + 2, value=formula)
    if f:
        z.number_format = f
    if bold or t.isupper():
        z.font = B; z.fill = SUMF
    _hint(lab, q)
    Z[k] = f"${L(c+2)}${r}"
    CUR[b] = r + 1
    return z


X = lambda k: f"Cockpit!{A[k]}"

# ---- Block 1: Objekt und Investition
sub(0, "Objekt und Kaufdatum")
inp(0, "adresse", "Adresse", "", "Musterstraße 1, 49401 Damme")
inp(0, "kuerzel", "Kürzel", "", "OBJ01")
inp(0, "kaufjahr", "Kaufjahr", "", 2027, "0", "für die Jahreszahlen im Verlauf")
inp(0, "wfl", "Wohnfläche", "m²", 80, "0.0")
inp(0, "baujahr", "Baujahr", "", 1964, "0")
sub(0, "Kaufpreis und Kaufnebenkosten")
inp(0, "kp", "Kaufpreis", "€", 100000, EUR)
out(0, "kpqm", "pro m²", f"={A['kp']}/{A['wfl']}", EUR, "€/m²")
inp(0, "makler", "Makler (Käufer)", "%", 0.0357, PCT2, "üblich 3,57 % inkl. MwSt.")
inp(0, "notar", "Notar", "%", 0.015, PCT2, "üblich 1,5 %")
inp(0, "grundbuch", "Grundbuchamt", "%", 0.005, PCT2, "üblich 0,5 %")
inp(0, "grest", "Grunderwerbsteuer", "%", 0.05, PCT2, "Niedersachsen 5 %")
inp(0, "nksonst", "Sonstige", "%", 0.0, PCT2)
NKQ = f"({A['makler']}+{A['notar']}+{A['grundbuch']}+{A['grest']}+{A['nksonst']})"
out(0, "nk", "Kaufnebenkosten gesamt", f"={A['kp']}*{NKQ}", EUR, "€")
sub(0, "Anfängliche Investitionen")
inp(0, "inv1", "Investition 1 – Kosten", "€", 0, EUR, "z. B. Küche, Bad, Böden")
z = inp(0, "inv1s", "  steuerlich", "", "Aktivieren", None, "Aktivieren = über die AfA; Sofort absetzen = Werbungskosten im 1. Jahr"); SA.add(z.coordinate)
inp(0, "inv1w", "  erhöht den Wert um", "€", 0, EUR)
inp(0, "inv2", "Investition 2 – Kosten", "€", 0, EUR)
z = inp(0, "inv2s", "  steuerlich", "", "Aktivieren"); SA.add(z.coordinate)
inp(0, "inv2w", "  erhöht den Wert um", "€", 0, EUR)
out(0, "inv", "Summe Investitionen", f"={A['inv1']}+{A['inv2']}", EUR, "€")
out(0, "grenze15", "15-%-Grenze (brutto, erste 3 Jahre)", f"=0.15*{A['geb'] if 'geb' in A else '$G$1'}", EUR, "€")  # wird unten ersetzt
GRENZ_ROW = CUR[0] - 1
out(0, "anz15", "Über der 15-%-Grenze?", "", None)
ANZ_ROW = CUR[0] - 1
sub(0, "Gesamtinvestition")
out(0, "ges", "GESAMTINVESTITION", f"={A['kp']}+{Z['nk']}+{Z['inv']}", EUR, "€")
out(0, "wert0", "Wert nach Investitionen", f"={A['kp']}+{A['inv1w']}+{A['inv2w']}", EUR, "€")

# ---- Block 2: Miete, Steuern, Rücklagen
sub(1, "Soll-Miete pro Monat")
inp(1, "miete", "Kaltmiete Wohnfläche", "€/m²", 7.3, EUR2)
inp(1, "stellanz", "Stellplätze extra vermietet", "Anz.", 0, "0")
inp(1, "stellmiete", "Miete je Stellplatz", "€", 30, EUR)
inp(1, "msonst", "Sonstige Miete", "€", 0, EUR, "z. B. Garten, Keller")
out(1, "nkm_m", "→ Nettokaltmiete (Jahr 1)", f"={J1('D')}/12", EUR2, "€")
out(1, "warm_m", "→ Warmmiete (Jahr 1)", f"={J1('F')}/12", EUR2, "€")
z = inp(1, "mieterh", "Miete auf ortsübliche anheben?", "", "Nein", None, "Ja = alle 3 Jahre um die Kappungsgrenze, höchstens bis zur ortsüblichen Miete"); JN.add(z.coordinate)
inp(1, "zielmiete", "  Ortsübliche Vergleichsmiete", "€/m²", 7.3, EUR2)
inp(1, "kapp", "  Kappungsgrenze in 3 Jahren", "%", 0.2, PCT, "20 %, angespannte Gemeinden 15 %")
sub(1, "Steuern")
inp(1, "geb", "Anteil Gebäude am Kaufpreis", "%", 0.8, PCT, "Rest = Grundstück, nicht abschreibbar")
inp(1, "afa", "AfA-Satz", "% p. a.", 0.02, PCT, "Baujahr 1925–2022: 2 %, ab 2023: 3 %")
inp(1, "steuer", "Persönlicher Grenzsteuersatz", "%", 0.30, PCT)
sub(1, "Rücklagen")
inp(1, "ausfall", "Kalkulatorischer Mietausfall", "%", 0.02, PCT, "von der Kaltmiete")
inp(1, "instand", "Eigene Instandhaltungsrücklage", "€/m² p.a.", 8, EUR2, "für deine Wohnung – keine Werbungskosten, erst Reparaturen sind absetzbar")
sub(1, "Prognose")
inp(1, "mietpl", "Mietsteigerung", "% p. a.", 0.015, PCT)
inp(1, "kostpl", "Kostensteigerung", "% p. a.", 0.02, PCT)
inp(1, "wertpl", "Wertsteigerung", "% p. a.", 0.01, PCT)
inp(1, "vk", "Verkaufskosten (Makler)", "%", 0.0357, PCT2)

# ---- Block 3: Bewirtschaftungskosten
sub(2, "Umlagefähige Kosten (zahlt der Mieter)")
inp(2, "hg_uml", "Hausgeld umlagefähiger Teil", "€", 170, EUR, "Heizung, Wasser, Müll, Versicherung …")
inp(2, "grundsteuer", "Grundsteuer", "€", 15, EUR)
out(2, "uml", "Summe umlagefähig", f"={A['hg_uml']}+{A['grundsteuer']}", EUR, "€")
sub(2, "Nicht umlagefähige Kosten")
inp(2, "hg_nu", "Hausgeld nicht umlagefähiger Teil", "€", 110, EUR, "Verwaltung + Instandhaltungsrücklage der WEG")
inp(2, "weg_rl", "  davon WEG-Rücklage", "€", 80, EUR, "steuerlich erst absetzbar, wenn die WEG sie ausgibt")
out(2, "eig_m", "+ Eigene Instandhaltungsrücklage", f"={A['instand']}*{A['wfl']}/12", EUR, "€")
out(2, "ausf_m", "+ Kalkulatorischer Mietausfall", f"=-{J1('G')}/12", EUR, "€")
out(2, "nu", "Summe nicht umlagefähig", f"={A['hg_nu']}+{Z['eig_m']}+{Z['ausf_m']}", EUR, "€")
out(2, "nu_pct", "entspricht % der Nettokaltmiete", f"=IFERROR({Z['nu']}/{Z['nkm_m']},0)", PCT)
sub(2, "Insgesamt")
out(2, "bew", "BEWIRTSCHAFTUNGSKOSTEN PRO MONAT", f"={Z['uml']}+{Z['nu']}", EUR, "€")
out(2, "empf_rl", "Empfohlene eigene Rücklage", f"=MAX(0,({A['geb']}*{A['kp']}*1.5/80-12*{A['weg_rl']})/{A['wfl']})", EUR2, "€/m² p.a.",
    q="Faustformel: Gebäudewert × 1,5 ÷ 80 pro Jahr, minus WEG-Rücklage")

# ---- Block 4: Finanzierung
sub(3, "Eigenkapital und Darlehen")
inp(3, "ekin", "EIGENKAPITAL (dein Einsatz)", "€", 20000, EUR, "Darlehen I = Gesamtinvestition − Eigenkapital − Darlehen II")
sub(3, "Darlehen I")
out(3, "d1", "Darlehenssumme", "", EUR, "€")
D1_ROW = CUR[3] - 1
inp(3, "z1", "Sollzins", "%", 0.044, PCT2)
inp(3, "t1", "Anfängliche Tilgung", "%", 0.02, PCT2)
inp(3, "bind", "Zinsbindung", "Jahre", 10, "0")
inp(3, "anschl", "Anschlusszins danach", "%", 0.044, PCT2)
out(3, "r1", "Kapitaldienst pro Monat", "", EUR2, "€")
R1_ROW = CUR[3] - 1
out(3, "voll1", "Jahr der Volltilgung", f"=IFERROR(INDEX({RNG('B')},MATCH(0,{RNG('L')},0)),\"nach \"&({A['kaufjahr']}+29))", "0")
sub(3, "Darlehen II (z. B. KfW, Bausparer)")
inp(3, "d2", "Darlehenssumme", "€", 0, EUR)
inp(3, "z2", "Sollzins", "%", 0.03, PCT2)
inp(3, "t2", "Anfängliche Tilgung", "%", 0.04, PCT2)
out(3, "r2", "Kapitaldienst pro Monat", f"={A['d2']}*({A['z2']}+{A['t2']})/12", EUR2, "€")
sub(3, "Gesamt-Finanzierung")
out(3, "dar", "Darlehen gesamt", "", EUR, "€")
DAR_ROW = CUR[3] - 1
out(3, "ek", "EIGENKAPITAL", "", EUR, "€")
EK_ROW = CUR[3] - 1
out(3, "kd", "Kapitaldienst gesamt pro Monat", f"={Z['r1']}+{Z['r2']}", EUR2, "€")
out(3, "beleih", "Beleihung (Darlehen ÷ Kaufpreis)", f"={Z['dar']}/{A['kp']}", PCT)

# Formeln, die Werte aus mehreren Blöcken brauchen
c4 = L(COL(3) + 2)
ck[f"{c4}{D1_ROW}"] = f"=MAX(0,{Z['ges']}-{A['ekin']}-{A['d2']})"
ck[f"{c4}{R1_ROW}"] = f"={Z['d1']}*({A['z1']}+{A['t1']})/12"
ck[f"{c4}{DAR_ROW}"] = f"={Z['d1']}+{A['d2']}"
ck[f"{c4}{EK_ROW}"] = f"={Z['ges']}-{Z['dar']}"
c1 = L(COL(0) + 2)
ck[f"{c1}{GRENZ_ROW}"] = f"=0.15*{A['geb']}*({A['kp']}+{Z['nk']})*1.19"
ck[f"{c1}{ANZ_ROW}"] = f'=IF({Z["inv"]}>{Z["grenze15"]},"Ja – nur AfA","Nein")'

# Hilfswerte für die Steuer (unten, klein)
hr = max(CUR.values()) + 3
ck.cell(row=hr, column=1, value="Hilfswerte").font = KLEIN
HV = [("inv_akt", "Investitionen mit AfA (aktiviert)",
       f"=IF({Z['inv']}>{Z['grenze15']},{Z['inv']},IF({A['inv1s']}=\"Aktivieren\",{A['inv1']},0)+IF({A['inv2s']}=\"Aktivieren\",{A['inv2']},0))"),
      ("inv_sof", "Investitionen sofort absetzbar (Jahr 1)", f"={Z['inv']}-$C${hr+1}"),
      ("afab", "AfA-Basis", f"=({A['kp']}+{Z['nk']})*{A['geb']}+$C${hr+1}")]
for i, (k, t, f) in enumerate(HV):
    r = hr + 1 + i
    ck.cell(row=r, column=1, value=t).font = KLEIN
    z = ck.cell(row=r, column=3, value=f); z.number_format = EUR; z.font = KLEIN
    Z[k] = f"$C${r}"
HILF_END = hr + len(HV) + 1

sub(5, "Betrachtungszeitpunkt")
inp(5, "halte", "VERKAUF NACH … JAHREN", "Jahre", 10, "0", "1–30; Verkauf nach mehr als 10 Jahren ist steuerfrei")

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


# ---------------------------------------------------------------- Block 5 + 6: Kennzahlen heute / in der Zukunft
IX = lambda col: f"INDEX({RNG(col)},{A['halte']})"
sub(4, "Cashflow pro Monat (Jahr 1)")
out(4, "warm", "Warmmiete", f"={J1('F')}/12", EUR2, "€")
out(4, "bewk", "− Bewirtschaftungskosten", f"=-({J1('E')}-{J1('G')}-{J1('H')}-{J1('J')})/12", EUR2, "€")
out(4, "zins", "− Zinsen", f"=-({J1('M')}+{J1('Q')})/12", EUR2, "€")
out(4, "tilg", "− Tilgung", f"=-({J1('N')}+{J1('R')})/12", EUR2, "€")
out(4, "cfop", "→ Cashflow operativ", f"={J1('S')}/12", EUR2, "€", bold=True)
out(4, "st", "− Steuern (+ = Erstattung)", f"=-{J1('V')}/12", EUR2, "€")
out(4, "cfn", "→ CASHFLOW NACH STEUERN", f"={J1('W')}/12", EUR2, "€")
out(4, "vz", "Vermögenszuwachs (Cashflow + Tilgung)", f"={Z['cfn']}-{Z['tilg']}", EUR2, "€")
sub(4, "Miete und Mietrendite")
out(4, "nkm", "Nettokaltmiete pro Jahr", f"={J1('D')}", EUR, "€")
out(4, "brutto", "Bruttomietrendite", f"={Z['nkm']}/{A['kp']}", PCT)
out(4, "faktor", "Kaufpreisfaktor", f"={A['kp']}/{Z['nkm']}", "0.0")
out(4, "netto", "Nettomietrendite", f"=({J1('D')}+{J1('G')}+{J1('H')})/{Z['ges']}", PCT)
sub(4, "Eigenkapitalrendite und Zinsrisiko")
out(4, "ekr", "Eigenkapitalrendite p. a. (Jahr 1)", f"=IFERROR(({J1('W')}+{J1('N')}+{J1('R')})/{Z['ek']},0)", PCT)
out(4, "zinsrisk", "Zins Darlehen I für Cashflow 0", f"=IFERROR({A['z1']}+{Z['cfn']}*12/({Z['d1']}*(1-{A['steuer']})),0)", PCT2,
    q="steigt der Zins nach der Bindung darüber, zahlst du zu")
sub(4, "Hinweise")
NOTES = [
    f'=IF({Z["cfn"]}>=0,"✔ Die Wohnung trägt sich selbst.","✘ Du zahlst im 1. Jahr "&TEXT(-{Z["cfn"]},"0")&" € im Monat zu.")',
    f'=IF({Z["anz15"]}="Nein","✔ Investitionen unter der 15-%-Grenze.","⚠ Investitionen über der 15-%-Grenze – nur AfA.")',
    f'=IF({A["instand"]}>={Z["empf_rl"]},"✔ Eigene Rücklage reicht.","⚠ Eigene Rücklage unter Empfehlung ("&TEXT({Z["empf_rl"]},"0")&" €/m²).")',
    f'=IF({Z["zinsrisk"]}>{A["anschl"]},"✔ Anschlusszins verkraftbar.","⚠ Anschlusszins über deinem Zins für Cashflow 0.")',
]
for f in NOTES:
    r = CUR[4]; ck.cell(row=r, column=COL(4), value=f); CUR[4] = r + 1

out(5, "jahr", "entspricht dem Jahr", f"={A['kaufjahr']}+{A['halte']}-1", "0")
sub(5, "Miete und Wert")
out(5, "nkm_z", "Nettokaltmiete pro Monat", f"={IX('D')}/12", EUR2, "€")
out(5, "nkm_qm", "pro m²", f"={Z['nkm_z']}/{A['wfl']}", EUR2, "€/m²")
out(5, "wertv", "Wert der Immobilie", f"={IX('Y')}", EUR, "€")
out(5, "wert_qm", "pro m²", f"={Z['wertv']}/{A['wfl']}", EUR, "€/m²")
sub(5, "Cashflow")
out(5, "cf_z", "Cashflow nach Steuern pro Monat", f"={IX('W')}/12", EUR2, "€")
out(5, "sumcf", "Summe Cashflow bis dahin", f"={IX('X')}", EUR, "€")
sub(5, "Verkauf am Ende")
out(5, "rest", "Restschuld", f"={IX('Z')}", EUR, "€")
out(5, "stv", "Steuer auf den Verkaufsgewinn", f"={IX('AA')}", EUR, "€")
out(5, "geld", "Geld beim Verkauf", f"={Z['wertv']}*(1-{A['vk']})-{Z['rest']}-{Z['stv']}", EUR, "€", q="nach Makler, Restschuld und Steuer")
out(5, "verm", "VERMÖGENSZUWACHS", f"={IX('AB')}", EUR, "€")
out(5, "irr", "RENDITE AUF DEIN EIGENKAPITAL P. A.", "", PCT)
IRR_ROW = CUR[5] - 1
ck.cell(row=CUR[5] + 1, column=COL(5), value="Details: Blätter „Verkauf“ und „Jahr für Jahr“").font = KLEIN

# Ampelfarben
AMP = {"brutto": 5, "netto": 6, "ekr": 7, "cfn": 8, "cfop": 8}
for k, er in AMP.items():
    cell = Z[k].replace("$", "")
    ck.conditional_formatting.add(cell, FormulaRule(formula=[f"{cell}>=Einstellungen!$C${er}"], fill=GRUEN))
    ck.conditional_formatting.add(cell, FormulaRule(formula=[f"AND({cell}<Einstellungen!$C${er},{cell}>=Einstellungen!$D${er})"], fill=GELB))
    ck.conditional_formatting.add(cell, FormulaRule(formula=[f"{cell}<Einstellungen!$D${er}"], fill=ROT))

# Zahlungsreihe für die Rendite (unter den Hilfswerten)
zr = HILF_END + 2
ck.cell(row=zr, column=1, value="Zahlungsreihe für die Rendite (Jahr 0 bis 30)").font = KLEIN
for c in range(31):
    col = 2 + c
    ck.cell(row=zr, column=col, value=f"Jahr {c}").font = KLEIN
    v = (f"=-{Z['ek']}" if c == 0 else
         f"=IF({c}<{A['halte']},'Jahr für Jahr'!W{H+c},IF({c}={A['halte']},'Jahr für Jahr'!W{H+c}+{Z['geld']},0))")
    z = ck.cell(row=zr + 1, column=col, value=v); z.number_format = EUR; z.font = KLEIN
ck[Z["irr"].replace("$", "")] = f'=IFERROR(IRR(B{zr+1}:AF{zr+1},0.05),IFERROR(IRR(B{zr+1}:AF{zr+1},-0.2),"negativ"))'
ck.freeze_panes = "A5"

# ---------------------------------------------------------------- Verkauf (anschaulich)
vs = wb.create_sheet("Verkauf")
vs["A1"] = f'="Was passiert, wenn du nach "&{X("halte")}&" Jahren verkaufst"'; vs["A1"].font = TITEL
vs["A2"] = "Betrachtungszeitpunkt im Cockpit ändern – alles hier passt sich an."; vs["A2"].font = KLEIN
VK = [
    ("h", "1  Was du beim Verkauf bekommst"),
    ("Kaufpreis heute", f"={X('kp')}"),
    ("Wert beim Verkauf", f"=Cockpit!{Z['wertv']}"),
    ("− Makler beim Verkauf", f"=-C6*{X('vk')}"),
    ("− Restschuld an die Bank", f"=-Cockpit!{Z['rest']}"),
    ("− Steuer auf den Verkaufsgewinn", f"=-Cockpit!{Z['stv']}"),
    ("t", "→ Geld, das beim Verkauf auf deinem Konto landet", "=SUM(C6:C9)"),
    ("h", "2  Dein Gewinn über die ganze Zeit"),
    ("Geld beim Verkauf", "=C10"),
    ("+ Summe aller Cashflows nach Steuern", f"=Cockpit!{Z['sumcf']}"),
    ("− dein Eigenkapital", f"=-Cockpit!{Z['ek']}"),
    ("t", "→ DEIN GEWINN", "=SUM(C12:C14)"),
    ("Gewinn pro Jahr", f"=C15/{X('halte')}"),
    ("Rendite auf dein Eigenkapital p. a.", f"=Cockpit!{Z['irr']}"),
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
    ("h", "Rentabilität"), ("Nettokaltmiete pro Monat", f"=Cockpit!{Z['nkm']}/12", EUR2), ("Bruttomietrendite", f"=Cockpit!{Z['brutto']}", PCT),
    ("Kaufpreisfaktor", f"=Cockpit!{Z['faktor']}", "0.0"),
    ("Kapitaldienstdeckung (Kaltmiete ÷ Kapitaldienst)", f"=(Cockpit!{Z['nkm']}/12)/(Cockpit!{Z['r1']}+Cockpit!{Z['r2']})", "0.00"),
    ("Cashflow nach Steuern pro Monat", f"=Cockpit!{Z['cfn']}", EUR2),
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

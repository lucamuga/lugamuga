"""Buy & Hold mit frei wählbarer Haltedauer (1–30 Jahre): ein Wert je Annahme, alles mit Formeln.

Aufruf: python3 buy_hold_haltedauer.py AUSGABE_roh.xlsx [werte.json]
Danach: python3 excel_werte_speichern.py AUSGABE_roh.xlsx ZIEL.xlsx
"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
BLAU = PatternFill("solid", fgColor="DDEBF7")
KOPF = PatternFill("solid", fgColor="1F3A5F")
SUM = PatternFill("solid", fgColor="FCE4D6")
GRUEN, GELB, ROT = (PatternFill("solid", fgColor=c, bgColor=c) for c in ("C6EFCE", "FFEB9C", "FFC7CE"))
HF, B = Font(bold=True, color="FFFFFF"), Font(bold=True)
TITEL, H2, KLEIN = Font(bold=True, size=15), Font(bold=True, size=12, color="1F3A5F"), Font(italic=True, size=9, color="666666")
S_ = Side(style="thin", color="BFBFBF"); RAHMEN = Border(top=S_, bottom=S_, left=S_, right=S_)
EUR, EUR2, PCT, PCT2 = '#,##0 "€";[Red]-#,##0 "€"', '#,##0.00 "€";[Red]-#,##0.00 "€"', "0.0%", "0.00%"

wb = openpyxl.Workbook()
ws = wb.active; ws.title = "Kalkulation"
ws["A1"] = "Eigentumswohnung Bohmte – Buy & Hold"; ws["A1"].font = TITEL
ws["A2"] = ("1. OG, Baujahr 1964, 80 m², vermietet · Kleinanzeigen 3563162731 · Stand 01.12.2026. "
            "Nur die hellblauen Felder ändern – alles andere rechnet sich über Formeln automatisch. "
            "Keine Steuer- oder Rechtsberatung."); ws["A2"].font = KLEIN


def kopf(row, texte):
    for c, t in enumerate(texte, 1):
        z = ws.cell(row=row, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, RAHMEN


# ---------------------------------------------------------------- 1 Eingaben
ws["A4"] = "1  Eingaben"; ws["A4"].font = H2
kopf(5, ["Annahme", "Einheit", "Wert", "Woher der Wert kommt"])
EIN = [
    ("kp", "Kaufpreis", "€", 102000, EUR, "Anzeige"),
    ("grest", "Grunderwerbsteuer", "%", 0.05, PCT, "Niedersachsen"),
    ("notar", "Notar und Grundbuch", "%", 0.02, PCT, "üblich 1,5–2 %"),
    ("makler", "Makler (Käufer)", "%", 0.0357, PCT2, "Anzeige: 3,57 % inkl. MwSt."),
    ("sofort", "Sofortmaßnahmen (Rauchmelder, Kleinreparaturen)", "€", 1000, EUR, "Wohnung vermietet, Heizung 2019 – nur Reserve"),
    ("ek", "Eigenkapital", "€", 25000, EUR, "deckt Nebenkosten + ca. 14 % des Preises"),
    ("zins", "Sollzins (10 Jahre fest)", "%", 0.044, PCT2, "Interhyp 12.11.2026: 4,3 %; bei ca. 87 % Beleihung etwas höher"),
    ("tilg", "Anfängliche Tilgung", "%", 0.02, PCT2, "üblich 2 %"),
    ("anschluss", "Zins nach 10 Jahren (Anschluss)", "%", 0.044, PCT2, "Annahme: wie heute"),
    ("miete", "Kaltmiete", "€/m²", 7.30, EUR2, "Bohmte Median 7,33 €/m² (mietpreise.info) – echte Miete erfragen"),
    ("mieterh", "Miete schrittweise auf die ortsübliche Miete anheben?", "Ja/Nein", "Nein", None, "Ja = alle 3 Jahre um die Kappungsgrenze, höchstens bis zur ortsüblichen Miete"),
    ("zielmiete", "  Ortsübliche Vergleichsmiete", "€/m²", 7.30, EUR2, "für vergleichbare Wohnungen (Baujahr, Lage, Zustand)"),
    ("kapp", "  Kappungsgrenze (höchstens in 3 Jahren)", "%", 0.20, PCT, "gesetzlich 20 %, in angespannten Gemeinden 15 %"),
    ("stell", "Stellplatz-Miete extra", "€/Monat", 0, EUR, "2 Stellplätze – vermutlich in der Miete enthalten"),
    ("ausfall", "Mietausfall", "% der Kaltmiete", 0.02, PCT, "üblich 2 % bei vermieteter Wohnung"),
    ("mietpl", "Mietsteigerung", "% pro Jahr", 0.015, PCT, "üblich bei Bestandsmieten auf dem Land"),
    ("verw", "WEG-Verwaltung (nicht umlagefähig, absetzbar)", "€/Monat", 30, EUR, "üblich 20–50 € je Wohnung (immowelt)"),
    ("ruecklage", "Erhaltungsrücklage (nicht umlagefähig, NICHT absetzbar)", "€/Monat", 80, EUR, "üblich ca. 1 €/m² im Monat"),
    ("instand", "Instandhaltung deiner Wohnung", "€/m² im Jahr", 6, EUR2, "Bad, Böden, Kleinreparaturen; Dach/Fassade zahlt die WEG"),
    ("kostpl", "Kostensteigerung", "% pro Jahr", 0.02, PCT, "üblich 2 %"),
    ("wertpl", "Wertsteigerung", "% pro Jahr", 0.01, PCT, "Altbau auf dem Land eher niedrig"),
    ("geb", "Gebäudeanteil (abschreibbar)", "%", 0.8, PCT, "Wohnung: kleiner Grundstücksanteil"),
    ("afa", "Abschreibung (AfA)", "% pro Jahr", 0.02, PCT, "Baujahr 1925–2022: 2 %"),
    ("steuer", "Dein Grenzsteuersatz", "%", 0.30, PCT, "üblich bei mittlerem Einkommen – deinen eintragen"),
    ("vk", "Verkaufskosten (Makler)", "%", 0.0357, PCT2, "Makler beim Verkauf"),
    ("halte", "HALTEDAUER – Verkauf nach", "Jahren", 10, "0", "1 bis 30 – nach mehr als 10 Jahren ist der Verkauf steuerfrei"),
    ("wfl", "Wohnfläche", "m²", 80, "0", "Anzeige"),
    ("modja", "Modernisieren beim Mieterwechsel?", "Ja/Nein", "Nein", None, "Ja = Rechnung mit den vier Zeilen darunter"),
    ("mod", "  Kosten Modernisierung (Böden, Wände, Elektro, Türen)", "€", 13000, EUR, "aus deiner Renovierungsplanung, mit Eigenleistung"),
    ("modjahr", "  im Jahr", "Jahr", 3, "0", ""),
    ("modleer", "  Leerstand dabei", "Monate", 2, "0", ""),
    ("modmiete", "  Miete danach", "€/m²", 8.30, EUR2, "Bohmte Durchschnitt 8,32 €/m² (immoportal)"),
]
# Optional: Werte überschreiben (JSON: {"key": [wert, "Quelle"]}, "_titel": "...")
if len(sys.argv) > 2:
    import json
    OV = json.load(open(sys.argv[2], encoding="utf-8"))
    EIN = [(k, t, e, OV[k][0] if k in OV else v, f, OV[k][1] if k in OV else q) for (k, t, e, v, f, q) in EIN]
    if "_titel" in OV:
        ws["A1"] = OV["_titel"]
    if "_hinweis" in OV:
        ws["A2"] = OV["_hinweis"]
A = {}
for i, (k, t, e, v, f, q) in enumerate(EIN):
    r = 6 + i
    ws.cell(row=r, column=1, value=t).border = RAHMEN
    ws.cell(row=r, column=2, value=e).border = RAHMEN
    z = ws.cell(row=r, column=3, value=v); z.fill, z.border = BLAU, RAHMEN
    if f:
        z.number_format = f
    ws.cell(row=r, column=4, value=q).font = KLEIN
    A[k] = f"$C${r}"
dv = DataValidation(type="list", formula1='"Ja,Nein"'); ws.add_data_validation(dv); dv.add(A["modja"].replace("$", "")); dv.add(A["mieterh"].replace("$", ""))
MODON = f'({A["modja"]}="Ja")'

# ---------------------------------------------------------------- 2 Kauf und Finanzierung
r0 = 40
ws.cell(row=r0, column=1, value="2  Kauf und Finanzierung").font = H2
kopf(r0 + 1, ["Position", "", "Betrag", "So gerechnet"])
KF = [
    ("nk", "Kaufnebenkosten", f"={A['kp']}*({A['grest']}+{A['notar']}+{A['makler']})", EUR, "Kaufpreis × (Grunderwerbsteuer + Notar + Makler)"),
    ("ges", "Gesamtinvestition", f"={A['kp']}+C{r0+2}+{A['sofort']}", EUR, "Kaufpreis + Nebenkosten + Sofortmaßnahmen"),
    ("dar", "Darlehen", f"=MAX(0,C{r0+3}-{A['ek']})", EUR, "Gesamtinvestition − Eigenkapital"),
    ("rate", "Kreditrate pro Monat", f"=C{r0+4}*({A['zins']}+{A['tilg']})/12", EUR2, "Darlehen × (Zins + Tilgung) ÷ 12 – bleibt über die ganze Laufzeit gleich"),
    ("afab", "Abschreibungsbasis", f"=({A['kp']}+C{r0+2})*{A['geb']}+{A['sofort']}", EUR, "(Kaufpreis + Nebenkosten) × Gebäudeanteil + Sofortmaßnahmen"),
    ("ans", "Modernisierung „anschaffungsnah“? (1 = ja)", f"=IF(AND({MODON},{A['modjahr']}<=3,{A['mod']}/1.19>0.15*({A['kp']}+C{r0+2})*{A['geb']}),1,0)", "0",
     "1 = in den ersten 3 Jahren über 15 % des Gebäudewerts (netto) → nur abschreiben, nicht sofort absetzen"),
]
K = {}
for i, (k, t, f, fm, erk) in enumerate(KF):
    r = r0 + 2 + i
    ws.cell(row=r, column=1, value=t)
    z = ws.cell(row=r, column=3, value=f); z.number_format = fm
    ws.cell(row=r, column=4, value=erk).font = KLEIN
    K[k] = f"$C${r}"

# ---------------------------------------------------------------- 4 Jahrestabelle (eigenes Blatt) – zuerst, damit Bezüge stehen
jt = wb.create_sheet("Jahr für Jahr")
jt["A1"] = "Jahr für Jahr – alles aus den Eingaben im Blatt „Kalkulation“"; jt["A1"].font = TITEL
jt["A2"] = ("Kreditrate monatlich, Zinsen und Tilgung monatsgenau. Steuer: Miete − Mietausfall − Verwaltung − Instandhaltung − Zinsen − AfA "
            "(die Rücklage ist erst absetzbar, wenn die WEG sie ausgibt)."); jt["A2"].font = KLEIN
H = 4
SP = ["Jahr", "Zinssatz", "Kaltmiete", "Stellplatz", "Mietausfall", "Verwaltung", "Rücklage", "Instandhaltung", "Schuld am Jahresanfang",
      "Schuld am Jahresende", "Tilgung", "Zinsen", "Modernisierung", "Cashflow vor Steuern", "Abschreibung", "Steuerliches Ergebnis",
      "Steuer (− = Erstattung)", "Cashflow nach Steuern", "Cashflow pro Monat", "Summe Cashflow", "Wert der Wohnung", "Dein Eigenkapital in der Wohnung", "Steuer auf Verkaufsgewinn (bei Verkauf in diesem Jahr)", "Vermögenszuwachs bei Verkauf in diesem Jahr"]
for c, t in enumerate(SP, 1):
    z = jt.cell(row=H, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, RAHMEN
    z.alignment = Alignment(wrap_text=True, vertical="center")
jt.row_dimensions[H].height = 45
for j in range(1, 31):
    r = H + j
    mon = f"(12-IF(AND(Kalkulation!{A['modja']}=\"Ja\",A{r}=Kalkulation!{A['modjahr']}),Kalkulation!{A['modleer']},0))"
    qm = (f"IF(AND(Kalkulation!{A['modja']}=\"Ja\",A{r}>=Kalkulation!{A['modjahr']}),"
          f"Kalkulation!{A['modmiete']}*(1+Kalkulation!{A['mietpl']})^(A{r}-Kalkulation!{A['modjahr']}),"
          f"IF(Kalkulation!{A['mieterh']}=\"Ja\",MAX(Kalkulation!{A['miete']},MIN(Kalkulation!{A['zielmiete']}*(1+Kalkulation!{A['mietpl']})^(A{r}-1),"
          f"Kalkulation!{A['miete']}*(1+Kalkulation!{A['kapp']})^INT((A{r}+1)/3))),"
          f"Kalkulation!{A['miete']}*(1+Kalkulation!{A['mietpl']})^(A{r}-1)))")
    kf = f"(1+Kalkulation!{A['kostpl']})^(A{r}-1)"
    q = f"(1+B{r}/12)"
    F = {
        1: j,
        2: f"=IF(A{r}<=10,Kalkulation!{A['zins']},Kalkulation!{A['anschluss']})",
        3: f"={qm}*Kalkulation!{A['wfl']}*{mon}",
        4: f"=Kalkulation!{A['stell']}*{mon}",
        5: f"=-C{r}*Kalkulation!{A['ausfall']}",
        6: f"=-Kalkulation!{A['verw']}*12*{kf}",
        7: f"=-Kalkulation!{A['ruecklage']}*12*{kf}",
        8: f"=-Kalkulation!{A['instand']}*Kalkulation!{A['wfl']}*{kf}",
        9: f"=Kalkulation!{K['dar']}" if j == 1 else f"=J{r-1}",
        10: f"=MAX(0,I{r}*{q}^12-Kalkulation!{K['rate']}*({q}^12-1)/(B{r}/12))",
        11: f"=I{r}-J{r}",
        12: f"=IF(J{r}=0,I{r}*B{r}/2,12*Kalkulation!{K['rate']}-K{r})",  # im Jahr der Volltilgung nur Restzins
        13: f"=IF(AND(Kalkulation!{A['modja']}=\"Ja\",A{r}=Kalkulation!{A['modjahr']}),-Kalkulation!{A['mod']},0)",
        14: f"=SUM(C{r}:H{r})-K{r}-L{r}+M{r}",
        15: f"=(Kalkulation!{K['afab']}+IF(AND(Kalkulation!{K['ans']}=1,A{r}>=Kalkulation!{A['modjahr']}),Kalkulation!{A['mod']},0))*Kalkulation!{A['afa']}",
        16: f"=C{r}+D{r}+E{r}+F{r}+H{r}-L{r}-O{r}+IF(Kalkulation!{K['ans']}=1,0,M{r})",
        17: f"=P{r}*Kalkulation!{A['steuer']}",
        18: f"=N{r}-Q{r}",
        19: f"=R{r}/12",
        20: f"=R{r}" if j == 1 else f"=T{r-1}+R{r}",
        21: f"=Kalkulation!{A['kp']}*(1+Kalkulation!{A['wertpl']})^A{r}",
        22: f"=U{r}-J{r}",
        # Spekulationsfrist: bis 10 Jahre ist der Gewinn (Verkaufserlös − Restbuchwert) steuerpflichtig
        23: (f"=IF(A{r}>10,0,MAX(0,U{r}*(1-Kalkulation!{A['vk']})-(Kalkulation!{A['kp']}+Kalkulation!{K['nk']}+Kalkulation!{A['sofort']}"
             f"+IF(AND(Kalkulation!{K['ans']}=1,A{r}>=Kalkulation!{A['modjahr']}),Kalkulation!{A['mod']},0)-SUM($O${H+1}:O{r})))*Kalkulation!{A['steuer']})"),
        24: f"=U{r}*(1-Kalkulation!{A['vk']})-J{r}-W{r}+T{r}-MIN(Kalkulation!{A['ek']},Kalkulation!{K['ges']})",
    }
    for c, v in F.items():
        z = jt.cell(row=r, column=c, value=v); z.border = RAHMEN
        z.number_format = "0" if c == 1 else PCT2 if c == 2 else EUR
jt.conditional_formatting.add(f"A{H+1}:X{H+30}", FormulaRule(formula=[f"$A{H+1}=Kalkulation!{A['halte']}"], fill=PatternFill("solid", fgColor="FCE4D6", bgColor="FCE4D6"), font=Font(bold=True)))
for c in range(1, 25):
    jt.column_dimensions[L(c)].width = 6 if c == 1 else 8 if c == 2 else 12
jt.freeze_panes = f"B{H+1}"
J1 = H + 1
RNG = lambda col: f"'Jahr für Jahr'!${col}${H+1}:${col}${H+30}"
HD = f"Kalkulation!{A['halte']}"
lc = LineChart(); lc.title = "Wert der Wohnung und Restschuld"; lc.x_axis.title = "Jahr"; lc.height, lc.width = 8, 16
lc.add_data(Reference(jt, min_col=21, min_row=H, max_row=H + 30), titles_from_data=True)
lc.add_data(Reference(jt, min_col=10, min_row=H, max_row=H + 30), titles_from_data=True)
lc.set_categories(Reference(jt, min_col=1, min_row=H + 1, max_row=H + 30))
jt.add_chart(lc, "A37")
cc = LineChart(); cc.title = "Cashflow nach Steuern pro Monat"; cc.x_axis.title = "Jahr"; cc.height, cc.width = 8, 14
cc.add_data(Reference(jt, min_col=19, min_row=H, max_row=H + 30), titles_from_data=True)
cc.set_categories(Reference(jt, min_col=1, min_row=H + 1, max_row=H + 30))
jt.add_chart(cc, "J37")
vc = LineChart(); vc.title = "Vermögenszuwachs je nach Verkaufsjahr"; vc.x_axis.title = "Verkauf nach … Jahren"; vc.height, vc.width = 8, 14
vc.add_data(Reference(jt, min_col=24, min_row=H, max_row=H + 30), titles_from_data=True)
vc.set_categories(Reference(jt, min_col=1, min_row=H + 1, max_row=H + 30))
jt.add_chart(vc, "R37")
T = lambda col, row: f"'Jahr für Jahr'!{col}{row}"
IX = lambda col: f"INDEX({RNG(col)},{A['halte']})"

# ---------------------------------------------------------------- 3 Monatsrechnung Jahr 1
m0 = 49
ws.cell(row=m0, column=1, value="3  Monatsrechnung im ersten Jahr").font = H2
kopf(m0 + 1, ["Position", "", "pro Monat", "So gerechnet"])
MR = [
    ("Kaltmiete", f"={T('C', J1)}/12", "Miete €/m² × Wohnfläche"),
    ("Stellplatz", f"={T('D', J1)}/12", ""),
    ("Mietausfall", f"={T('E', J1)}/12", "Kaltmiete × Mietausfall %"),
    ("WEG-Verwaltung", f"={T('F', J1)}/12", "nicht auf den Mieter umlegbar"),
    ("Erhaltungsrücklage", f"={T('G', J1)}/12", "nicht umlegbar, steuerlich erst bei Ausgabe"),
    ("Instandhaltung deiner Wohnung", f"={T('H', J1)}/12", "€/m² im Jahr × Wohnfläche ÷ 12"),
    ("Kreditrate", f"=-{K['rate']}", "Zins + Tilgung"),
    ("CASHFLOW VOR STEUERN", f"=SUM(C{m0+2}:C{m0+8})", "was vor der Steuer übrig bleibt"),
    ("Steuer (+ = Erstattung)", f"=-{T('Q', J1)}/12", "Verlust auf dem Papier mindert deine Steuer"),
    ("CASHFLOW NACH STEUERN", f"={T('S', J1)}", "das zahlst du jeden Monat zu (−) oder behältst (+)"),
    ("Tilgung", f"={T('K', J1)}/12", "Teil der Rate, der deine Schuld senkt"),
    ("DEIN VERMÖGENSZUWACHS PRO MONAT", f"=C{m0+11}+C{m0+12}", "Cashflow nach Steuern + Tilgung"),
]
for i, (t, f, erk) in enumerate(MR):
    r = m0 + 2 + i
    ws.cell(row=r, column=1, value=t)
    z = ws.cell(row=r, column=3, value=f); z.number_format = EUR2
    ws.cell(row=r, column=4, value=erk).font = KLEIN
    if t.isupper():
        ws.cell(row=r, column=1).font = B; z.font = B; z.fill = SUM
CF1 = f"$C${m0+11}"

# ---------------------------------------------------------------- 4 Ergebnis
e0 = 64
HALTE = A["halte"]
ws.cell(row=e0, column=1, value=f'="4  Ergebnis bei Verkauf nach "&{HALTE}&" Jahren"').font = H2
kopf(e0 + 1, ["Kennzahl", "", "Wert", "Bedeutung"])
ERG = [
    ("Urteil", f'=IF({CF1}>=0,"Trägt sich selbst",IF({CF1}>-150,"Kleiner Zuschuss nötig","Deutlicher Zuschuss nötig"))', None, "Ampel: grün ab 0 €, gelb bis −150 €, rot darunter"),
    ("Kaufpreisfaktor", f"={A['kp']}/(({A['miete']}*{A['wfl']}+{A['stell']})*12)", "0.0", "Kaufpreis ÷ Jahreskaltmiete – unter 18 gut, über 22 teuer"),
    ("Bruttomietrendite", f"=1/C{e0+3}", PCT, "Jahreskaltmiete ÷ Kaufpreis"),
    ("Summe Cashflow bis zum Verkauf", f"={IX('T')}", EUR, "alle Zuschüsse und Überschüsse während der Haltedauer"),
    ("Restschuld beim Verkauf", f"={IX('J')}", EUR, ""),
    ("Wert beim Verkauf", f"={IX('U')}", EUR, "Kaufpreis × (1 + Wertsteigerung) hoch Haltedauer"),
    ("Verkaufserlös nach Schulden, Makler und Steuer", f"=C{e0+7}*(1-{A['vk']})-C{e0+6}-C{e0+13}", EUR, "Steuer nur bei Verkauf innerhalb von 10 Jahren"),
    ("VERMÖGENSZUWACHS AM ENDE DER HALTEDAUER", f"=C{e0+8}+C{e0+5}-MIN({A['ek']},{K['ges']})", EUR, "Verkaufserlös + Summe Cashflow − eingesetztes Eigenkapital"),
    ("RENDITE AUF DEIN EIGENKAPITAL PRO JAHR", f"=IRR(C{e0+20}:AG{e0+20})", PCT, "interner Zinsfuß über die Haltedauer"),
    ("Kaufpreis, bei dem der Cashflow 0 ist", f"={A['kp']}-{CF1}*12/C{e0+16}", EUR, "lineare Rechnung aus Jahr 1"),
    ("Miete, bei der der Cashflow 0 ist", f"={A['miete']}-{CF1}*12/({A['wfl']}*12*(1-{A['ausfall']})*(1-{A['steuer']}))", EUR2, "€/m² kalt"),
    ("Steuer auf den Verkaufsgewinn", f"={IX('W')}", EUR, "0 € bei mehr als 10 Jahren Haltedauer (Spekulationsfrist)"),
]
for i, (t, f, fm, erk) in enumerate(ERG):
    r = e0 + 2 + i
    ws.cell(row=r, column=1, value=t)
    z = ws.cell(row=r, column=3, value=f)
    if fm:
        z.number_format = fm
    ws.cell(row=r, column=4, value=erk).font = KLEIN
    if t.isupper():
        ws.cell(row=r, column=1).font = B; z.font = B; z.fill = SUM
u = f"C{e0+2}"
ws[u].font = B
ws.conditional_formatting.add(u, FormulaRule(formula=[f'{CF1}>=0'], fill=GRUEN))
ws.conditional_formatting.add(u, FormulaRule(formula=[f'AND({CF1}<0,{CF1}>-150)'], fill=GELB))
ws.conditional_formatting.add(u, FormulaRule(formula=[f'{CF1}<=-150'], fill=ROT))
# Hilfswerte (klein): Cashflow-Änderung je € Kaufpreis im Jahr 1
ws.cell(row=e0 + 15, column=1, value="Hilfswert: Tilgungsanteil Jahr 1 je € Darlehen").font = KLEIN
ws.cell(row=e0 + 15, column=3, value=f"=1-(1+{A['zins']}/12)^12+({A['zins']}+{A['tilg']})/12*((1+{A['zins']}/12)^12-1)/({A['zins']}/12)").number_format = "0.0000"
ws.cell(row=e0 + 16, column=1, value="Hilfswert: Cashflow-Änderung je € Kaufpreis (Jahr)").font = KLEIN
ws.cell(row=e0 + 16, column=3, value=(f"=(1+{A['grest']}+{A['notar']}+{A['makler']})*(-({A['zins']}+{A['tilg']})"
                                      f"+{A['steuer']}*(({A['zins']}+{A['tilg']})-C{e0+15})+{A['steuer']}*{A['geb']}*{A['afa']})")).number_format = "0.0000"
ws.cell(row=e0 + 19, column=1, value="Zahlungsreihe für die Rendite (Jahr 0 bis 30, nach dem Verkauf 0)").font = KLEIN
for c in range(31):
    v = (f"=-MIN({A['ek']},{K['ges']})" if c == 0 else
         f"=IF({c}<{A['halte']},{T('R', H + c)},IF({c}={A['halte']},{T('R', H + c)}+$C${e0+8},0))")
    z = ws.cell(row=e0 + 20, column=3 + c, value=v); z.number_format = EUR; z.font = KLEIN
    ws.cell(row=e0 + 19, column=3 + c, value=f"Jahr {c}").font = KLEIN

# ---------------------------------------------------------------- Blatt „Verkauf“: was beim Verkauf passiert
from openpyxl.chart import BarChart
vs = wb.create_sheet("Verkauf", 1)
vs["A1"] = f'="Was passiert, wenn du nach "&Kalkulation!{HALTE}&" Jahren verkaufst"'; vs["A1"].font = TITEL
vs["A2"] = "Haltedauer im Blatt „Kalkulation“ (Zeile HALTEDAUER) ändern – alles hier passt sich an."; vs["A2"].font = KLEIN
KA = lambda k: f"Kalkulation!{A[k]}"
EK = f"MIN({KA('ek')},Kalkulation!{K['ges']})"
IXV = lambda col: f"INDEX({RNG(col)},Kalkulation!{A['halte']})"
VK = [
    ("h", "1  Was du beim Verkauf bekommst"),
    ("Kaufpreis heute", f"={KA('kp')}", "zum Vergleich"),
    ("Wert der Wohnung beim Verkauf", f"={IXV('U')}", "Kaufpreis plus Wertsteigerung pro Jahr (Eingabe im Blatt Kalkulation)"),
    ("− Makler beim Verkauf", f"=-C6*{KA('vk')}", "Verkaufskosten"),
    ("− Restschuld an die Bank", f"=-{IXV('J')}", "was vom Kredit noch offen ist"),
    ("− Steuer auf den Verkaufsgewinn", f"=-{IXV('W')}", f'=IF({KA("halte")}>10,"steuerfrei – mehr als 10 Jahre gehalten","steuerpflichtig – innerhalb von 10 Jahren verkauft")'),
    ("t", "→ Geld, das beim Verkauf auf deinem Konto landet", "=SUM(C6:C9)", ""),
    ("h", "2  Dein Gewinn über die ganze Zeit"),
    ("Geld beim Verkauf", "=C10", ""),
    ("+ Summe aller Mietüberschüsse (Cashflow nach Steuern)", f"={IXV('T')}", "minus, wenn du jeden Monat zuschießt"),
    ("− dein eingesetztes Eigenkapital", f"=-{EK}", "was du am Anfang eingezahlt hast"),
    ("t", "→ DEIN GEWINN", "=SUM(C12:C14)", "Vermögenszuwachs vor deiner Einkommensteuer auf laufende Mieten (bereits im Cashflow)"),
    ("Gewinn pro Jahr", f"=C15/{KA('halte')}", ""),
    ("Rendite auf dein Eigenkapital pro Jahr", f"=Kalkulation!C{e0+10}", "interner Zinsfuß"),
    ("Aus 1 € Eigenkapital werden", f"=(C10+C13)/{EK}", "€ (Vervielfachung)"),
]
r = 4
for item in VK:
    if item[0] == "h":
        vs.cell(row=r, column=1, value=item[1]).font = H2
    elif item[0] == "t":
        vs.cell(row=r, column=1, value=item[1]).font = B
        z = vs.cell(row=r, column=3, value=item[2]); z.number_format = EUR; z.font = Font(bold=True, size=12); z.fill = SUM
        vs.cell(row=r, column=4, value=item[3]).font = KLEIN
    else:
        t, f, erk = item
        vs.cell(row=r, column=1, value=t)
        z = vs.cell(row=r, column=3, value=f)
        z.number_format = PCT if "Rendite" in t else '0.00 "€"' if "1 €" in t else EUR
        vs.cell(row=r, column=4, value=erk).font = KLEIN
    r += 1
# Vergleichstabelle Haltedauern
v0 = 21
vs.cell(row=v0, column=1, value="3  Vergleich: Verkauf nach … Jahren").font = H2
for c, t in enumerate(["Verkauf nach", "Wert", "Restschuld", "Steuer Verkauf", "Summe Cashflow", "Geld beim Verkauf", "GEWINN", "Gewinn pro Jahr"], 1):
    z = vs.cell(row=v0 + 1, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, RAHMEN
for i, n in enumerate([5, 10, 11, 15, 20, 25, 30]):
    rr = v0 + 2 + i; jr = H + n
    vals = [n, f"={T('U', jr)}", f"={T('J', jr)}", f"={T('W', jr)}", f"={T('T', jr)}",
            f"=B{rr}*(1-{KA('vk')})-C{rr}-D{rr}", f"={T('X', jr)}", f"=G{rr}/A{rr}"]
    for c, v in enumerate(vals, 1):
        z = vs.cell(row=rr, column=c, value=v); z.border = RAHMEN
        z.number_format = '0 "Jahre"' if c == 1 else EUR
vs.conditional_formatting.add(f"A{v0+2}:H{v0+8}", FormulaRule(formula=[f"$A{v0+2}=Kalkulation!{A['halte']}"], fill=PatternFill("solid", fgColor="FCE4D6", bgColor="FCE4D6")))
vs.cell(row=v0 + 9, column=1, value="Nach 10 Jahren fällt beim Verkauf keine Steuer mehr an (Spekulationsfrist) – deshalb springt der Gewinn von 10 auf 11 Jahre.").font = KLEIN
for c, w in zip("ABCDEFGH", [52, 14, 16, 16, 16, 18, 16, 16]):
    vs.column_dimensions[c].width = w
vs.column_dimensions["D"].width = 18
bc = BarChart(); bc.title = "Dein Gewinn je nach Haltedauer"; bc.y_axis.title = "€"; bc.height, bc.width = 8, 16
bc.add_data(Reference(vs, min_col=7, min_row=v0 + 1, max_row=v0 + 8), titles_from_data=True)
bc.set_categories(Reference(vs, min_col=1, min_row=v0 + 2, max_row=v0 + 8))
vs.add_chart(bc, "J4")
wc = BarChart(); wc.title = "Vom Verkaufswert zum Gewinn"; wc.height, wc.width = 8, 16
HL = [("Wert beim Verkauf", "=C6"), ("Makler", "=C7"), ("Restschuld", "=C8"), ("Steuer", "=C9"),
      ("Geld beim Verkauf", "=C10"), ("Summe Cashflow", "=C13"), ("Eigenkapital", "=C14"), ("Gewinn", "=C15")]
vs.cell(row=40, column=1, value="Hilfstabelle für das Diagramm").font = KLEIN
for i, (t, f) in enumerate(HL):
    vs.cell(row=41 + i, column=1, value=t).font = KLEIN
    z = vs.cell(row=41 + i, column=3, value=f); z.number_format = EUR; z.font = KLEIN
wc.add_data(Reference(vs, min_col=3, min_row=41, max_row=48))
wc.set_categories(Reference(vs, min_col=1, min_row=41, max_row=48))
wc.legend = None
vs.add_chart(wc, "J21")

ws.column_dimensions["A"].width = 58; ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 16; ws.column_dimensions["D"].width = 70
ws.freeze_panes = "A4"
wb.active = 0
wb.save(OUT)
print("ok", OUT)

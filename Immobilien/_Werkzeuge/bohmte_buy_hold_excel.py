"""Buy-&-Hold-Excel für die ETW Bohmte (gleiche Rechnung wie bohmte_buy_and_hold.html).

Aufruf: python3 bohmte_buy_hold_excel.py AUSGABE_roh.xlsx
Danach: python3 excel_werte_speichern.py AUSGABE_roh.xlsx ZIEL.xlsx
"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
BLAU = PatternFill("solid", fgColor="DDEBF7")
KOPF = PatternFill("solid", fgColor="1F3A5F")
GRAU = PatternFill("solid", fgColor="F2F2F2")
SUM = PatternFill("solid", fgColor="FCE4D6")
HF, B = Font(bold=True, color="FFFFFF"), Font(bold=True)
TITEL, KLEIN = Font(bold=True, size=14), Font(italic=True, size=9, color="666666")
D = Side(style="thin", color="BFBFBF"); R = Border(top=D, bottom=D, left=D, right=D)
EUR, EUR2, PCT, PCT2 = '#,##0 "€";[Red]-#,##0 "€"', '#,##0.00 "€";[Red]-#,##0.00 "€"', "0.0%", "0.00%"

wb = openpyxl.Workbook()

# ---------------------------------------------------------------- Annahmen
an = wb.active; an.title = "Annahmen"
an["A1"] = "ETW Bohmte – Buy & Hold: Annahmen"; an["A1"].font = TITEL
an["A2"] = ("Hellblau = änderbar. Spalte C wird gerechnet und kommt aus der Auswahl in C4. Miete und Hausgeld stehen nicht in der Anzeige – "
            "bei der Maklerin erfragen. Stand 01.12.2026, keine Steuer- oder Rechtsberatung."); an["A2"].font = KLEIN
an["A4"] = "Auswahl Annahmen"; an["A4"].font = B
an["C4"] = "vorsichtig"; an["C4"].fill = BLAU; an["C4"].border = R
dv = DataValidation(type="list", formula1='"vorsichtig,günstig"'); an.add_data_validation(dv); dv.add("C4")
for c, t in zip("ABCDE", ["Annahme", "Einheit", "gerechnet", "vorsichtig", "günstig"]):
    z = an[f"{c}6"]; z.value, z.font, z.fill, z.border = t, HF, KOPF, R
P = [  # key, Text, Einheit, vorsichtig, günstig, Format, Quelle
    ("kp", "Kaufpreis", "€", 102000, 92000, EUR, "Anzeige 102.000 €; günstig ca. 10 % verhandelt"),
    ("nk", "Kaufnebenkosten (GrESt 5 %, Notar, Makler 3,57 %)", "%", 0.1057, 0.1007, PCT2, "Notar 2,0 bzw. 1,5 %"),
    ("sofort", "Sofortmaßnahmen", "€", 1000, 0, EUR, "vermietet, Heizung 2019 → nur Reserve"),
    ("ek", "Eigenkapital", "€", 25000, 25000, EUR, "deine Annahme anpassen"),
    ("zins", "Sollzins", "%", 0.045, 0.039, PCT2, "Dez. 2026 ca. 4,0–4,3 %"),
    ("tilg", "Anfängliche Tilgung", "%", 0.02, 0.02, PCT2, ""),
    ("bindung", "Zinsbindung", "Jahre", 10, 10, "0", ""),
    ("anschluss", "Anschlusszins nach der Zinsbindung", "%", 0.05, 0.04, PCT2, "Rate bleibt gleich"),
    ("miete", "Kaltmiete", "€/m²", 6.5, 7.5, EUR2, "Bohmte Median ca. 7,33 €/m² – tatsächliche Miete erfragen"),
    ("stell", "Stellplatz-Miete", "€/Monat", 0, 30, EUR, "2 Stellplätze laut Anzeige"),
    ("ausfall", "Mietausfall", "% der Kaltmiete", 0.03, 0.02, PCT, ""),
    ("mietpl", "Mietsteigerung", "% pro Jahr", 0.015, 0.02, PCT, ""),
    ("hausgeld", "Hausgeld nicht umlagefähig (Verwaltung, Rücklage)", "€/Monat", 130, 80, EUR, "Hausgeld erfragen"),
    ("instand", "Instandhaltung Sondereigentum", "€/m²·Jahr", 8, 5, EUR2, ""),
    ("kostpl", "Kostensteigerung", "% pro Jahr", 0.02, 0.02, PCT, ""),
    ("wertpl", "Wertsteigerung", "% pro Jahr", 0.01, 0.02, PCT, ""),
    ("geb", "Gebäudeanteil (abschreibbar)", "%", 0.8, 0.85, PCT, "Wohnung: kleiner Grundstücksanteil"),
    ("steuer", "Dein Grenzsteuersatz", "%", 0.25, 0.35, PCT, ""),
    ("vk", "Verkaufskosten nach 10 Jahren", "%", 0.0357, 0.0357, PCT2, "Makler"),
    ("mod", "Modernisierung beim Mieterwechsel (Böden, Wände, Elektro, Türen)", "€", 13000, 10000, EUR, "nur im Blatt „Modernisierung“"),
    ("modJahr", "Modernisierung im Jahr", "Jahr", 3, 3, "0", ""),
    ("modLeer", "Leerstand bei Modernisierung", "Monate", 2, 1, "0", ""),
    ("modMiete", "Neue Miete nach Modernisierung", "€/m²", 8.0, 8.5, EUR2, ""),
    ("wfl", "Wohnfläche", "m²", 80, 80, "0", "Anzeige"),
]
A = {}
for i, (k, t, e, v, g, f, q) in enumerate(P):
    r = 7 + i
    an.cell(row=r, column=1, value=t).border = R
    an.cell(row=r, column=2, value=e).border = R
    z = an.cell(row=r, column=3, value=f'=IF($C$4="günstig",E{r},D{r})'); z.number_format, z.border, z.font = f, R, B
    for col, val in ((4, v), (5, g)):
        z = an.cell(row=r, column=col, value=val); z.number_format, z.fill, z.border = f, BLAU, R
    an.cell(row=r, column=6, value=q).font = KLEIN
    A[k] = f"Annahmen!$C${r}"
for c, w in zip("ABCDEF", [58, 16, 13, 13, 13, 50]):
    an.column_dimensions[c].width = w

# ---------------------------------------------------------------- Szenario-Blätter
def szenario(name, modern):
    ws = wb.create_sheet(name)
    ws["A1"] = f"ETW Bohmte – Buy & Hold, 20 Jahre: {name}"; ws["A1"].font = TITEL
    ws["A2"] = ("Kreditrate monatlich (Annuität), Werte je Jahr. Steuer vereinfacht: Werbungskosten inkl. Hausgeld, AfA 2 % linear. "
                + ("Modernisierung: in den ersten 3 Jahren über 15 % des Gebäudewerts (netto) → nur Abschreibung, sonst sofort absetzbar." if modern
                   else "Mieter bleibt, keine Renovierung.")); ws["A2"].font = KLEIN
    # Kopfwerte
    K = [("Gesamtinvestition (Kauf + Nebenkosten + Sofortmaßnahmen)", f"={A['kp']}*(1+{A['nk']})+{A['sofort']}", EUR),
         ("Eingesetztes Eigenkapital", f"=MIN({A['ek']},C4)", EUR),
         ("Darlehen", "=MAX(0,C4-C5)", EUR),
         ("Kreditrate pro Monat", f"=C6*({A['zins']}+{A['tilg']})/12", EUR2),
         ("Gebäudewert netto (für 15-%-Grenze)", f"={A['kp']}*(1+{A['nk']})*{A['geb']}", EUR),
         ("Modernisierung anschaffungsnah? (1 = ja)", (f"=IF(AND({A['modJahr']}<=3,{A['mod']}/1.19>0.15*C8),1,0)" if modern else "=0"), "0"),
         ("AfA-Basis Kauf", f"=C8+{A['sofort']}", EUR),
         ("Modernisierung aktiv (1 = ja)", 1 if modern else 0, "0")]
    for i, (t, f, fm) in enumerate(K):
        r = 4 + i
        ws.cell(row=r, column=4, value=t)
        z = ws.cell(row=r, column=3, value=f); z.number_format = fm
    MOD, ANS = "$C$11", "$C$9"
    H = 14
    heads = ["Jahr", "Zinssatz", "Kaltmiete", "Stellplatz", "Mietausfall", "Hausgeld", "Instandhaltung", "Schuld Anfang",
             "Schuld Ende", "Tilgung", "Zinsen", "Modernisierung", "Cashflow vor Steuern", "AfA", "Steuerl. Ergebnis",
             "Steuer (− = Erstattung)", "Cashflow nach Steuern", "Summe Cashflow", "Wert der Wohnung", "Eigenkapital im Objekt", "Cashflow/Monat"]
    for c, t in enumerate(heads, 1):
        z = ws.cell(row=H, column=c, value=t); z.font, z.fill, z.border = HF, KOPF, R
        z.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[H].height = 32
    W = A["wfl"]
    for j in range(1, 21):
        r = H + j
        # Monate mit Miete in diesem Jahr (Leerstand nur im Modernisierungsjahr)
        mon = f"(12-IF(AND({MOD}=1,A{r}={A['modJahr']}),{A['modLeer']},0))"
        qm = (f"IF(AND({MOD}=1,A{r}>={A['modJahr']}),{A['modMiete']}*(1+{A['mietpl']})^(A{r}-{A['modJahr']}),"
              f"{A['miete']}*(1+{A['mietpl']})^(A{r}-1))")
        q = f"(1+B{r}/12)"
        cells = {
            1: j,
            2: f"=IF(A{r}<={A['bindung']},{A['zins']},{A['anschluss']})",
            3: f"={qm}*{W}*{mon}",
            4: f"={A['stell']}*{mon}",
            5: f"=-C{r}*{A['ausfall']}",
            6: f"=-{A['hausgeld']}*12*(1+{A['kostpl']})^(A{r}-1)",
            7: f"=-{A['instand']}*{W}*(1+{A['kostpl']})^(A{r}-1)",
            8: "=$C$6" if j == 1 else f"=I{r-1}",
            9: f"=MAX(0,H{r}*{q}^12-$C$7*({q}^12-1)/(B{r}/12))",
            10: f"=H{r}-I{r}",
            11: f"=MIN(12*$C$7,H{r}*{q}^12-H{r}+$C$7*0)-J{r}+J{r}*0+0" ,
            12: f"=IF(AND({MOD}=1,A{r}={A['modJahr']}),-{A['mod']},0)",
            13: f"=C{r}+D{r}+E{r}+F{r}+G{r}-J{r}-K{r}+L{r}",
            14: f"=($C$10+IF(AND({ANS}=1,A{r}>={A['modJahr']}),{A['mod']},0))*0.02",
            15: f"=C{r}+D{r}+E{r}+F{r}+G{r}-K{r}-N{r}+IF({ANS}=1,0,L{r})",
            16: f"=O{r}*{A['steuer']}",
            17: f"=M{r}-P{r}",
            18: f"=Q{r}" if j == 1 else f"=R{r-1}+Q{r}",
            19: f"={A['kp']}*(1+{A['wertpl']})^A{r}",
            20: f"=S{r}-I{r}",
            21: f"=Q{r}/12",
        }
        # Zinsen = gezahlte Raten − Tilgung (Rate läuft 12 Monate)
        cells[11] = f"=12*$C$7-J{r}"
        for c, v in cells.items():
            z = ws.cell(row=r, column=c, value=v); z.border = R
            z.number_format = "0" if c == 1 else PCT2 if c == 2 else EUR
        if j == 10:
            for c in range(1, 22):
                ws.cell(row=r, column=c).fill = SUM; ws.cell(row=r, column=c).font = B
    r10 = H + 10
    # Ergebnis
    E0 = 37
    ws.cell(row=E0, column=1, value="Ergebnis").font = TITEL
    ERG = [("Cashflow nach Steuern pro Monat, Jahr 1", f"=U{H+1}", EUR2),
           ("Cashflow nach Steuern pro Monat, Jahr 5", f"=U{H+5}", EUR2),
           ("Summe Cashflow nach 10 Jahren", f"=R{r10}", EUR),
           ("Restschuld nach 10 Jahren", f"=I{r10}", EUR),
           ("Wert nach 10 Jahren", f"=S{r10}", EUR),
           ("Verkaufserlös netto nach 10 Jahren (steuerfrei)", f"=S{r10}*(1-{A['vk']})-I{r10}", EUR),
           ("VERMÖGENSZUWACHS NACH 10 JAHREN", f"=C{E0+6}+C{E0+3}-C5", EUR),
           ("Rendite auf dein Eigenkapital (interner Zinsfuß, 10 Jahre)", "=IRR(B52:L52)", PCT)]
    for i, (t, f, fm) in enumerate(ERG):
        r = E0 + 1 + i
        ws.cell(row=r, column=4, value=t)
        z = ws.cell(row=r, column=3, value=f); z.number_format = fm
        if t.isupper() or "Rendite" in t:
            ws.cell(row=r, column=4).font = B; z.font = B; z.fill = SUM
    ws.cell(row=51, column=1, value="Zahlungsreihe für die Rendite").font = KLEIN
    for c in range(0, 11):
        ws.cell(row=51, column=2 + c, value=f"Jahr {c}").font = KLEIN
        if c == 0:
            v = "=-C5"
        elif c < 10:
            v = f"=Q{H+c}"
        else:
            v = f"=Q{H+10}+C{E0+6}"
        z = ws.cell(row=52, column=2 + c, value=v); z.number_format = EUR
    widths = [7, 9] + [12] * 19
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    ws.column_dimensions["A"].width = 9
    ws.freeze_panes = f"B{H+1}"
    # Diagramme
    lc = LineChart(); lc.title = "Wert und Restschuld"; lc.y_axis.title = "€"; lc.x_axis.title = "Jahr"; lc.height, lc.width = 8, 16
    lc.add_data(Reference(ws, min_col=19, min_row=H, max_row=H + 20), titles_from_data=True)
    lc.add_data(Reference(ws, min_col=9, min_row=H, max_row=H + 20), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=1, min_row=H + 1, max_row=H + 20))
    ws.add_chart(lc, "A55")
    bc = LineChart(); bc.title = "Cashflow nach Steuern pro Monat"; bc.height, bc.width = 8, 14
    bc.add_data(Reference(ws, min_col=21, min_row=H, max_row=H + 20), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=H + 1, max_row=H + 20))
    ws.add_chart(bc, "K55")
    return ws

szenario("Bestand", False)
szenario("Modernisierung", True)

# ---------------------------------------------------------------- Übersicht
ue = wb.create_sheet("Übersicht", 0)
ue["A1"] = "ETW Bohmte, 1. OG, Bj. 1964, 80 m² – Buy & Hold"; ue["A1"].font = TITEL
ue["A2"] = ("Kleinanzeigen 3563162731 · 102.000 € + 3,57 % Makler · vermietet · Gas 2019, Klasse E. "
            "Annahmen im Blatt „Annahmen“ (Auswahl vorsichtig/günstig in C4)."); ue["A2"].font = KLEIN
ue["A4"] = "Gerechnet mit:"; ue["C4"] = "=Annahmen!C4"; ue["C4"].font = B
ue["A6"] = "Monatsrechnung Jahr 1 (Bestand)"; ue["A6"].font = B
J1 = "Bestand!{}15"
MON = [("Kaltmiete", f"=Bestand!C15/12"), ("Stellplatz", f"=Bestand!D15/12"), ("Mietausfall", f"=Bestand!E15/12"),
       ("Hausgeld nicht umlagefähig", f"=Bestand!F15/12"), ("Instandhaltung", f"=Bestand!G15/12"),
       ("Kreditrate", "=-Bestand!C7"), ("CASHFLOW VOR STEUERN", "=SUM(C7:C12)"),
       ("Zinsen (steuerlich)", "=-Bestand!K15/12"), ("Abschreibung", "=-Bestand!N15/12"),
       ("Steuerliches Ergebnis", "=Bestand!O15/12"), ("Steuer (− = Erstattung)", "=-Bestand!P15/12"),
       ("CASHFLOW NACH STEUERN", "=Bestand!U15"), ("Tilgung (Vermögensaufbau)", "=Bestand!J15/12"),
       ("VERMÖGENSZUWACHS PRO MONAT", "=C18+C19")]
for i, (t, f) in enumerate(MON):
    r = 7 + i
    ue.cell(row=r, column=1, value=t)
    z = ue.cell(row=r, column=3, value=f); z.number_format = EUR2
    if t.isupper():
        ue.cell(row=r, column=1).font = B; z.font = B; z.fill = SUM

ue["A23"] = "Kennzahlen"; ue["A23"].font = B
ws_ = "Bestand"
KZ = [("Kaufpreisfaktor", f"={A['kp']}/(({A['miete']}*{A['wfl']}+{A['stell']})*12)", "0.0"),
      ("Bruttomietrendite", f"=(({A['miete']}*{A['wfl']}+{A['stell']})*12)/{A['kp']}", PCT),
      ("Gesamtinvestition", "=Bestand!C4", EUR), ("Darlehen", "=Bestand!C6", EUR),
      # Steigung Cashflow je € Kaufpreis (Jahr 1, linear) für den Kaufpreis mit Cashflow 0
      ("Hilfswert Tilgungsanteil Jahr 1 je € Darlehen", f"=1-(1+{A['zins']}/12)^12+({A['zins']}+{A['tilg']})/12*((1+{A['zins']}/12)^12-1)/({A['zins']}/12)", "0.0000"),
      ("Hilfswert Cashflow-Änderung je € Kaufpreis (Jahr)", f"=(1+{A['nk']})*(-({A['zins']}+{A['tilg']})+{A['steuer']}*(({A['zins']}+{A['tilg']})-C28)+{A['steuer']}*{A['geb']}*0.02)", "0.0000"),
      ("KAUFPREIS FÜR CASHFLOW 0", f"={A['kp']}+Bestand!Q15/-C29", EUR),
      ("MIETE FÜR CASHFLOW 0 (€/m²)", f"={A['miete']}-Bestand!Q15/({A['wfl']}*12*(1-{A['ausfall']})*(1-{A['steuer']}))", EUR2)]
for i, (t, f, fm) in enumerate(KZ):
    r = 24 + i
    ue.cell(row=r, column=1, value=t)
    z = ue.cell(row=r, column=3, value=f); z.number_format = fm
    if t.isupper():
        ue.cell(row=r, column=1).font = B; z.font = B; z.fill = SUM
    if t.startswith("Hilfswert"):
        ue.cell(row=r, column=1).font = KLEIN

ue["A34"] = "Zwei Wege im Vergleich"; ue["A34"].font = B
for c, t in zip("ACD", ["", "Bestand (so lassen)", "Modernisieren beim Mieterwechsel"]):
    z = ue[f"{c}35"]; z.value, z.font, z.fill = t, HF, KOPF
VG = [("Cashflow nach Steuern / Monat, Jahr 1", "C38", EUR2), ("Cashflow nach Steuern / Monat, Jahr 5", "C39", EUR2),
      ("Summe Cashflow nach 10 Jahren", "C40", EUR), ("Restschuld nach 10 Jahren", "C41", EUR),
      ("Vermögenszuwachs nach 10 Jahren", "C44", EUR), ("Rendite auf das Eigenkapital", "C45", PCT)]
for i, (t, ref, fm) in enumerate(VG):
    r = 36 + i
    ue.cell(row=r, column=1, value=t)
    for col, sh in ((3, "Bestand"), (4, "Modernisierung")):
        z = ue.cell(row=r, column=col, value=f"={sh}!{ref}"); z.number_format = fm
ue["A43"] = ("Modernisierung: Kosten, Jahr, Leerstand und neue Miete im Blatt „Annahmen“. In den ersten 3 Jahren über 15 % des Gebäudewerts "
             "(netto) gilt sie als anschaffungsnah und wird nur abgeschrieben."); ue["A43"].font = KLEIN
ue["A45"] = "Worauf es ankommt"; ue["A45"].font = B
for i, t in enumerate([
    "• Miete und Hausgeld erfragen – beides fehlt in der Anzeige.",
    "• Rücklage der Eigentümergemeinschaft und Protokolle prüfen: Sonderumlagen (Dach, Fenster, Fassade) stehen nicht in dieser Rechnung.",
    "• Bestandsmieter: Miete nur bis zur ortsüblichen Miete erhöhbar, in 3 Jahren um höchstens 20 %.",
    "• Verkauf nach mehr als 10 Jahren ist für Privatleute steuerfrei."]):
    ue.cell(row=46 + i, column=1, value=t)
ue.column_dimensions["A"].width = 56
for c in "BCD":
    ue.column_dimensions[c].width = 22
ue.column_dimensions["D"].width = 34
ue.column_dimensions["B"].width = 2

wb.active = 0
wb.save(OUT)
print("ok", OUT)

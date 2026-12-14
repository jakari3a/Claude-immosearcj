import datetime, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import LineChart, Reference
from openpyxl.workbook.properties import CalcProperties

OUT = sys.argv[1]
N = 600            # Monate im Plan (50 Jahre)
P0, P1 = 5, 5 + N - 1
ST0, ST1 = 16, 35  # Sondertilgungszeilen
YRS = 50

ACC = "0E5B57"; INK = "14201E"; MUT = "5A6966"; LINE = "D5DEDB"
F_IN = PatternFill("solid", fgColor="FFF4C7")
F_HEAD = PatternFill("solid", fgColor=ACC)
F_SOFT = PatternFill("solid", fgColor="E3EFED")
F_KEY = PatternFill("solid", fgColor="EEF2F1")
thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR = '#,##0.00 "€"'; EUR0 = '#,##0 "€"'; PCT = '0.00%'; MON = 'mmm yyyy'
H1 = Font(name="Calibri", size=18, bold=True, color=ACC)
H2 = Font(name="Calibri", size=12, bold=True, color=INK)
WH = Font(name="Calibri", bold=True, color="FFFFFF")
MUTF = Font(name="Calibri", size=9, italic=True, color=MUT)
B = Font(name="Calibri", bold=True, color=INK)

wb = Workbook()
ws = wb.active; ws.title = "Rechner"
pl = wb.create_sheet("Tilgungsplan")
yr = wb.create_sheet("Jahresübersicht")
R = "Rechner!"
def P(col): return f"Tilgungsplan!${col}${P0}:${col}${P1}"

# ---------------- Rechner ----------------
ws.sheet_view.showGridLines = False
for c, w in {"A": 2, "B": 30, "C": 16, "D": 12, "E": 16, "F": 3, "G": 34, "H": 20, "I": 30}.items():
    ws.column_dimensions[c].width = w
ws["B1"] = "Tilgungsrechner Annuitätendarlehen"; ws["B1"].font = H1
ws["B2"] = "Gelbe Felder ausfüllen. Alle anderen Werte, der Tilgungsplan und die Jahresübersicht rechnen automatisch."; ws["B2"].font = MUTF

def head(cell, text, span):
    ws[cell] = text; ws[cell].font = WH
    r = ws[cell].row; c0 = ws[cell].column
    for c in range(c0, c0 + span):
        ws.cell(r, c).fill = F_HEAD

head("B4", "Darlehen", 3)
inputs = [
    (5, "Darlehenssumme", 400000, EUR, ""),
    (6, "Sollzins p. a.", 0.036, '0.000%', ""),
    (7, "Monatliche Rate", 1900, EUR, ""),
    (8, "Erste Rate (Monat)", datetime.date(2024, 1, 1), MON, "1. des Monats"),
    (9, "Zinsbindung", 10, '0 "Jahre"', ""),
    (10, "Kostenfreie Sondertilgung p. a.", 0.05, '0.0%', "der Darlehenssumme"),
    (11, "Stichtag für Restlaufzeit", "=TODAY()", 'dd.mm.yyyy', "Standard: heute"),
]
for r, lab, val, fmt, note in inputs:
    ws.cell(r, 2, lab).font = B
    c = ws.cell(r, 3, val); c.number_format = fmt; c.fill = F_IN; c.border = BOX
    c.alignment = Alignment(horizontal="right")
    ws.cell(r, 4, note).font = MUTF
ws["B12"] = "Anfängliche Tilgung"; ws["B12"].font = B
ws["C12"] = "=IFERROR(C7*12/C5-C6,0)"; ws["C12"].number_format = PCT; ws["C12"].border = BOX

head("B14", "Sondertilgungen", 4)
for i, t in enumerate(["Jahr", "bis Jahr (optional)", "Monat (1–12)", "Betrag"]):
    c = ws.cell(15, 2 + i, t); c.font = B; c.fill = F_SOFT; c.border = BOX
    c.alignment = Alignment(horizontal="center", wrap_text=True)
ws.row_dimensions[15].height = 30
sample = [(2026, None, 12, 15000), (2028, 2035, 12, 5000)]
for r in range(ST0, ST1 + 1):
    vals = sample[r - ST0] if r - ST0 < len(sample) else (None, None, None, None)
    for i, v in enumerate(vals):
        c = ws.cell(r, 2 + i, v); c.fill = F_IN; c.border = BOX
        c.number_format = EUR if i == 3 else "0"
        c.alignment = Alignment(horizontal="center" if i < 3 else "right")
ws.cell(ST1 + 1, 2, "„bis Jahr“ ausfüllen = jährlich wiederkehrend. Verrechnung im gewählten Monat nach der regulären Rate.").font = MUTF

dv_m = DataValidation(type="whole", operator="between", formula1="1", formula2="12", allow_blank=True,
                      errorTitle="Monat", error="Bitte einen Monat von 1 bis 12 eingeben.")
dv_y = DataValidation(type="whole", operator="between", formula1="1900", formula2="2200", allow_blank=True,
                      errorTitle="Jahr", error="Bitte ein vierstelliges Jahr eingeben.")
dv_z = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.3", allow_blank=False,
                      errorTitle="Sollzins", error="Bitte den Zins als Prozent eingeben, z. B. 3,6 %.")
for dv in (dv_m, dv_y, dv_z): ws.add_data_validation(dv)
dv_m.add(f"D{ST0}:D{ST1}"); dv_y.add(f"B{ST0}:C{ST1}"); dv_z.add("C6")

# Ergebnisse
head("G4", "Ergebnis", 3)
n = f"COUNTIF({P('E')},\">0\")"
k = f"COUNTIFS({P('B')},\"<=\"&$C$11,{P('E')},\">0\")"
def dur(cell):
    return (f'=IF({cell}<=0,"–",IF(INT({cell}/12)>0,INT({cell}/12)&IF(INT({cell}/12)=1," Jahr"," Jahre")&'
            f'IF(MOD({cell},12)>0," und ",""),"")&IF(MOD({cell},12)>0,MOD({cell},12)&IF(MOD({cell},12)=1," Monat"," Monate"),""))')
res = [
    (5, "Restlaufzeit ab Stichtag", dur("H6"), None, '=IF(H8=0,"Erste Rate liegt nach dem Stichtag","Stand nach der Rate im "&TEXT(MONTH(EDATE($C$8,H8-1)),"00")&"."&YEAR(EDATE($C$8,H8-1)))'),
    (6, "Restlaufzeit in Monaten", "=H9-H8", "0", None),
    (7, "Letzte Rate", "=EDATE($C$8,H9-1)", MON, None),
    (8, "Bereits gezahlte Raten", f"={k}", "0", '="von "&H9&" Raten"'),
    (9, "Anzahl Raten gesamt", f"={n}", "0", None),
    (10, "Restschuld zum Stichtag", f"=IF(H8=0,$C$5,INDEX({P('H')},H8))", EUR, None),
    (11, "Restschuld Ende Zinsbindung", f"=IF($C$9>0,INDEX({P('H')},$C$9*12),\"–\")", EUR, '=IF($C$9>0,"nach der Rate im "&TEXT(MONTH(EDATE($C$8,$C$9*12-1)),"00")&"."&YEAR(EDATE($C$8,$C$9*12-1)),"")'),
    (12, "Gesamtlaufzeit", dur("H9"), None, '=TEXT(MONTH($C$8),"00")&"."&YEAR($C$8)&" bis "&TEXT(MONTH(H7),"00")&"."&YEAR(H7)'),
    (13, "Zinsanteil der ersten Rate", f"=Tilgungsplan!D{P0}", EUR, None),
    (14, "Zinsen gesamt", f"=SUM({P('D')})", EUR, None),
    (15, "Zinsen noch offen (nach Stichtag)", f"=SUMIFS({P('D')},{P('B')},\">\"&$C$11)", EUR, None),
    (16, "Sondertilgungen gesamt", f"=SUM({P('G')})", EUR, f'=COUNTIF({P("G")},">0")&" Zahlungen"'),
    (17, "Gesamtaufwand (Raten + Sondertilgungen)", f"=SUM({P('E')})+H16", EUR, None),
]
for r, lab, f, fmt, note in res:
    ws.cell(r, 7, lab).font = B
    c = ws.cell(r, 8, f); c.border = BOX; c.alignment = Alignment(horizontal="right")
    if fmt: c.number_format = fmt
    if note: ws.cell(r, 9, note).font = MUTF
for r in (5,):
    ws.cell(r, 8).font = Font(name="Calibri", size=13, bold=True, color=ACC)
    ws.cell(r, 8).fill = F_SOFT

head("G19", "Vergleich ohne Sondertilgungen", 3)
n2 = f"COUNTIF({P('L')},\">0\")"
cmp_ = [
    (20, "Laufzeit ohne Sondertilgungen", dur("H24"), None, '="bis "&TEXT(MONTH(EDATE($C$8,H24-1)),"00")&"."&YEAR(EDATE($C$8,H24-1))'),
    (21, "Zinsen ohne Sondertilgungen", f"=SUM({P('K')})", EUR, None),
    (22, "Zinsersparnis", "=H21-H14", EUR, None),
    (23, "Laufzeitverkürzung", dur("(H24-H9)"), None, None),
    (24, "Anzahl Raten ohne Sondertilgungen", f"={n2}", "0", None),
]
for r, lab, f, fmt, note in cmp_:
    ws.cell(r, 7, lab).font = B
    c = ws.cell(r, 8, f); c.border = BOX; c.alignment = Alignment(horizontal="right")
    if fmt: c.number_format = fmt
    if note: ws.cell(r, 9, note).font = MUTF
for r in (22, 23):
    ws.cell(r, 8).font = Font(name="Calibri", bold=True, color="2B7347")

head("G26", "Hinweise", 3)
ws["G27"] = ('=IF($C$7<=ROUND($C$5*$C$6/12,2),"Achtung: Die Rate deckt nicht die Zinsen des ersten Monats ("&FIXED(ROUND($C$5*$C$6/12,2),2)&" €). Rate erhöhen.",'
             f'IF(Tilgungsplan!H{P1}>0,"Achtung: Nach 50 Jahren ist das Darlehen nicht getilgt. Rate erhöhen.","Rate und Laufzeit plausibel."))')
cnt = f"COUNTIF(Jahresübersicht!$H$5:$H${4+YRS},\"über Limit\")"
ws["G28"] = f'=IF({cnt}>0,"In "&{cnt}&" Jahr(en) liegt die Sondertilgung über dem vertraglichen Limit von "&FIXED($C$5*$C$10,0)&" € (siehe Jahresübersicht).","Alle Sondertilgungen liegen im vertraglichen Limit.")'
ws["G29"] = ws["G28"].value; ws["G28"] = None
for c in ("G27", "G29"):
    ws.merge_cells(f"{c}:I{ws[c].row+1}"); ws[c].alignment = Alignment(wrap_text=True, vertical="top")
ws.conditional_formatting.add("G27:I27", FormulaRule(formula=['LEFT($G27,7)="Achtung"'], font=Font(bold=True, color="B0412A")))
ws.conditional_formatting.add("G29:I29", FormulaRule(formula=['LEFT($G29,3)="In "'], font=Font(bold=True, color="B0412A")))
ws["G32"] = "Berechnung: Zinsen monatlich auf die Restschuld (Sollzins ÷ 12), auf den Cent gerundet. Ohne Gebühren und Effektivzins. Angaben ohne Gewähr."
ws["G32"].font = MUTF; ws.merge_cells("G32:I34"); ws["G32"].alignment = Alignment(wrap_text=True, vertical="top")

# ---------------- Tilgungsplan ----------------
pl.sheet_view.showGridLines = False
pl["A1"] = "Tilgungsplan (monatlich)"; pl["A1"].font = H1
pl["A2"] = "Wird automatisch aus dem Blatt „Rechner“ berechnet. Bitte hier nichts eintragen."; pl["A2"].font = MUTF
pl["C3"] = "mit Sondertilgungen"; pl["J3"] = "zum Vergleich: ohne Sondertilgungen"
for c in ("C3", "J3"): pl[c].font = H2
heads = ["Nr.", "Monat", "Restschuld Anfang", "Zinsen", "Rate", "Tilgung", "Sondertilgung", "Restschuld Ende", "",
         "Restschuld Anfang", "Zinsen", "Rate", "Tilgung", "Restschuld Ende"]
for i, h in enumerate(heads):
    if not h: continue
    c = pl.cell(4, 1 + i, h); c.font = WH; c.fill = F_HEAD; c.alignment = Alignment(horizontal="center", wrap_text=True)
pl.row_dimensions[4].height = 30
for col, w in zip("ABCDEFGHIJKLMN", [6, 11, 17, 13, 13, 13, 15, 17, 2, 17, 13, 13, 13, 17]):
    pl.column_dimensions[col].width = w
S = f"{R}$B${ST0}:$B${ST1}"; E_ = f"{R}$C${ST0}:$C${ST1}"; M_ = f"{R}$D${ST0}:$D${ST1}"; A_ = f"{R}$E${ST0}:$E${ST1}"
for r in range(P0, P1 + 1):
    pl.cell(r, 1, 1 if r == P0 else f"=A{r-1}+1")
    pl.cell(r, 2, f"=EDATE({R}$C$8,A{r}-1)").number_format = MON
    pl.cell(r, 3, f"={R}$C$5" if r == P0 else f"=H{r-1}")
    pl.cell(r, 4, f"=IF(C{r}>0,ROUND(C{r}*{R}$C$6/12,2),0)")
    pl.cell(r, 5, f"=IF(C{r}>0,ROUND(MIN({R}$C$7,C{r}+D{r}),2),0)")
    pl.cell(r, 6, f"=E{r}-D{r}")
    pl.cell(r, 7, (f"=IF(C{r}>0,MIN(SUMPRODUCT(({S}>0)*(YEAR(B{r})>={S})*(YEAR(B{r})<={S}+({E_}>={S})*({E_}-{S}))"
                   f"*(MONTH(B{r})={M_})*{A_}),C{r}-F{r}),0)"))
    pl.cell(r, 8, f"=ROUND(C{r}-F{r}-G{r},2)")
    pl.cell(r, 10, f"={R}$C$5" if r == P0 else f"=N{r-1}")
    pl.cell(r, 11, f"=IF(J{r}>0,ROUND(J{r}*{R}$C$6/12,2),0)")
    pl.cell(r, 12, f"=IF(J{r}>0,ROUND(MIN({R}$C$7,J{r}+K{r}),2),0)")
    pl.cell(r, 13, f"=L{r}-K{r}")
    pl.cell(r, 14, f"=ROUND(J{r}-M{r},2)")
    for c in (3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14):
        pl.cell(r, c).number_format = EUR
pl.freeze_panes = "C5"
rng = f"A{P0}:N{P1}"
pl.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(YEAR($B{P0})=YEAR({R}$C$11),MONTH($B{P0})=MONTH({R}$C$11))'],
                              fill=PatternFill("solid", fgColor="CDE5E1"), font=Font(bold=True)))
pl.conditional_formatting.add(rng, FormulaRule(formula=[f'AND({R}$C$9>0,$A{P0}={R}$C$9*12)'],
                              border=Border(bottom=Side(style="medium", color="A5712A"))))
pl.conditional_formatting.add(f"A{P0}:H{P1}", FormulaRule(formula=[f'$E{P0}=0'], font=Font(color="B8C2BF")))
pl.conditional_formatting.add(f"J{P0}:N{P1}", FormulaRule(formula=[f'$L{P0}=0'], font=Font(color="B8C2BF")))
pl.conditional_formatting.add(f"G{P0}:G{P1}", FormulaRule(formula=[f'$G{P0}>0'], font=Font(bold=True, color=ACC)))

# ---------------- Jahresübersicht ----------------
yr.sheet_view.showGridLines = False
yr["A1"] = "Jahresübersicht"; yr["A1"].font = H1
yr["A2"] = "Summen je Kalenderjahr. Markiert: aktuelles Jahr und Jahre über dem Sondertilgungslimit."; yr["A2"].font = MUTF
yh = ["Jahr", "Raten", "Zinsen", "Tilgung", "Sondertilgung", "Restschuld Jahresende", "Restschuld ohne Sondertilgung", "Limit"]
for i, h in enumerate(yh):
    c = yr.cell(4, 1 + i, h); c.font = WH; c.fill = F_HEAD; c.alignment = Alignment(horizontal="center", wrap_text=True)
yr.row_dimensions[4].height = 30
for col, w in zip("ABCDEFGH", [8, 14, 14, 14, 15, 18, 18, 12]):
    yr.column_dimensions[col].width = w
for i in range(YRS):
    r = 5 + i
    yr.cell(r, 1, f"=YEAR({R}$C$8)+{i}")
    lo, hi = f'">="&DATE(A{r},1,1)', f'"<="&DATE(A{r},12,31)'
    for c, col in ((2, "E"), (3, "D"), (4, "F"), (5, "G")):
        yr.cell(r, c, f"=SUMIFS({P(col)},{P('B')},{lo},{P('B')},{hi})").number_format = EUR
    yr.cell(r, 6, f"=INDEX({P('H')},MATCH(DATE(A{r},12,31),{P('B')},1))").number_format = EUR
    yr.cell(r, 7, f"=INDEX({P('N')},MATCH(DATE(A{r},12,31),{P('B')},1))").number_format = EUR
    yr.cell(r, 8, f'=IF(AND({R}$C$10>0,E{r}>ROUND({R}$C$5*{R}$C$10,2)+0.004),"über Limit","")')
    yr.cell(r, 8).alignment = Alignment(horizontal="center")
yr.freeze_panes = "B5"
yrng = f"A5:H{4+YRS}"
yr.conditional_formatting.add(yrng, FormulaRule(formula=[f'$A5=YEAR({R}$C$11)'], fill=PatternFill("solid", fgColor="CDE5E1"), font=Font(bold=True)))
yr.conditional_formatting.add(f"E5:H{4+YRS}", FormulaRule(formula=['$H5="über Limit"'], font=Font(bold=True, color="B0412A")))
yr.conditional_formatting.add(yrng, FormulaRule(formula=['AND($B5=0,$F5=0)'], font=Font(color="B8C2BF")))

ch = LineChart()
ch.title = "Restschuld am Jahresende"; ch.height = 9; ch.width = 18
ch.y_axis.title = "€"; ch.y_axis.numFmt = '#,##0'; ch.y_axis.majorGridlines = None
ch.add_data(Reference(yr, min_col=6, max_col=7, min_row=4, max_row=4 + 35), titles_from_data=True)
ch.set_categories(Reference(yr, min_col=1, min_row=5, max_row=4 + 35))
ch.series[0].graphicalProperties.line.solidFill = ACC; ch.series[0].graphicalProperties.line.width = 28000
ch.series[1].graphicalProperties.line.solidFill = "A5712A"; ch.series[1].graphicalProperties.line.dashStyle = "dash"
ch.series[0].smooth = False; ch.series[1].smooth = False
ch.legend.position = "b"
ws.add_chart(ch, "B39")
import copy
yr.add_chart(copy.deepcopy(ch), "J4")

ws.freeze_panes = None
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)
print("ok", OUT)

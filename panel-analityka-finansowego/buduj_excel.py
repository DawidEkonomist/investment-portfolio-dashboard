"""
Budowa interaktywnego skoroszytu Excel — Panel Analityka Finansowego.
Wybór firmy z listy -> automatyczne przeliczenie KPI, statusu, rachunku,
wykresu 18 miesięcy i tabeli rekomendacji.
"""
import csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import LineChart, BarChart, DoughnutChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
DANE = BASE / "dane"

# ---- Paleta kolorów (odświeżona — Dzień 5: głębszy granat, czystszy teal, lżejsze linie) ----
NAVY      = "17324E"
NAVY_D    = "0E2236"
SLATE     = "3A4A5E"
TEAL      = "127E7B"
GREEN     = "21855A"; GREEN_BG  = "E9F6EF"
RED       = "C0392B"; RED_BG    = "FBEDEC"
AMBER     = "B7791F"; AMBER_BG  = "FFF8E1"
BLUE      = "1565C0"; BLUE_BG   = "E3F2FD"
GRAY_BG   = "F5F7FA"
GRAY_LINE = "E2E8F0"
WHITE     = "FFFFFF"
INK       = "1C2A3A"

FONT = "Calibri"
thin = Side(style="thin", color=GRAY_LINE)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

CUR = '#,##0" zł";[Red](#,##0)" zł"'
CUR0 = '#,##0" zł"'
PCT = '0.0%'

def load(name):
    with open(DANE / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))

klienci = load("klienci.csv")
finanse = load("finanse.csv")
inwest  = load("inwestycje.csv")
decyzje = load("decyzje.csv")
rekom   = load("rekomendacje.csv")

def load_wynik(name):
    with open(DANE / "wyniki" / name, encoding="utf-8") as f:
        rows = list(csv.reader(f))
    return rows[0], rows[1:]   # nagłówek, dane

OKRESY = [f"{2024 + (m // 12)}-{(m % 12) + 1:02d}" for m in range(18)]

# --- Slotowanie decyzji i inwestycji: klucze ID|D1.., ID|I1.. do lookupu na Analizie ---
decyzje_slot = []   # per firma, chronologicznie (D1 = najstarsza)
for k in klienci:
    kid = k["ID"]
    grp = sorted([d for d in decyzje if d["ID"] == kid], key=lambda x: x["Data"])
    for i, d in enumerate(grp, start=1):
        d2 = dict(d); d2["Slot"] = f"D{i}"; d2["Klucz"] = f"{kid}|D{i}"
        decyzje_slot.append(d2)

inwest_slot = []    # per firma, malejąco wg kwoty (I1 = największa)
for k in klienci:
    kid = k["ID"]
    grp = sorted([x for x in inwest if x["ID"] == kid], key=lambda x: -float(x["Kwota"]))
    for i, x in enumerate(grp, start=1):
        x2 = dict(x); x2["Slot"] = f"I{i}"; x2["Klucz"] = f"{kid}|I{i}"
        inwest_slot.append(x2)

MAX_DEC = max(len([d for d in decyzje if d["ID"] == k["ID"]]) for k in klienci)
MAX_INV = max(len([x for x in inwest if x["ID"] == k["ID"]]) for k in klienci)

wb = Workbook()

# ===========================================================================
# Helpery stylu
# ===========================================================================
def cell(ws, coord, value=None, *, bold=False, size=11, color=INK, fill=None,
         align="left", valign="center", wrap=False, border=False, num=None, italic=False):
    c = ws[coord]
    if value is not None:
        c.value = value
    c.font = Font(name=FONT, bold=bold, size=size, color=color, italic=italic)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if border:
        c.border = BORDER
    if num:
        c.number_format = num
    return c

def box(ws, rng, *, fill=None, border=False):
    """Wypełnia/obramowuje wszystkie komórki zakresu (dla scalonych)."""
    for row in ws[rng]:
        for c in row:
            if fill:
                c.fill = PatternFill("solid", fgColor=fill)
            if border:
                c.border = BORDER

# ===========================================================================
# ARKUSZE Z DANYMI
# ===========================================================================
def naglowek_tabeli(ws, headers, row=1):
    for j, h in enumerate(headers, start=1):
        cell(ws, f"{get_column_letter(j)}{row}", h, bold=True, color=WHITE,
             fill=NAVY, align="center", border=True)
    ws.row_dimensions[row].height = 22

# --- Klienci ---
wsK = wb.active
wsK.title = "Klienci"
naglowek_tabeli(wsK, ["ID", "Nazwa", "Branża", "Region", "Rok założenia", "Pracownicy", "Model", "Kondycja"])
for i, k in enumerate(klienci, start=2):
    cell(wsK, f"A{i}", k["ID"], border=True)
    cell(wsK, f"B{i}", k["Nazwa"], border=True)
    cell(wsK, f"C{i}", k["Branza"], border=True)
    cell(wsK, f"D{i}", k["Region"], border=True)
    cell(wsK, f"E{i}", int(k["RokZalozenia"]), align="center", border=True)
    cell(wsK, f"F{i}", int(k["Pracownicy"]), align="center", border=True)
    cell(wsK, f"G{i}", k["Model"], align="center", border=True)
    cell(wsK, f"H{i}", k["Kondycja"], align="center", border=True)
for col, w in zip("ABCDEFGH", [8, 26, 20, 18, 13, 12, 9, 12]):
    wsK.column_dimensions[col].width = w
wsK.freeze_panes = "A2"

# --- Finanse (z kolumnami formuł) ---
wsF = wb.create_sheet("Finanse")
naglowek_tabeli(wsF, ["ID", "Klucz", "Rok", "Miesiąc", "Okres", "Przychody",
                      "Koszty stałe", "Koszty zmienne", "Wynagrodzenia", "Marketing",
                      "Inwestycje", "Koszty razem", "Zysk/Strata", "Marża"])
for i, r in enumerate(finanse, start=2):
    cell(wsF, f"A{i}", r["ID"], border=True)
    cell(wsF, f"B{i}", r["Klucz"], border=True)
    cell(wsF, f"C{i}", int(r["Rok"]), align="center", border=True)
    cell(wsF, f"D{i}", int(r["Miesiac"]), align="center", border=True)
    cell(wsF, f"E{i}", r["Okres"], align="center", border=True)
    cell(wsF, f"F{i}", int(r["Przychody"]), num=CUR0, border=True)
    cell(wsF, f"G{i}", int(r["KosztyStale"]), num=CUR0, border=True)
    cell(wsF, f"H{i}", int(r["KosztyZmienne"]), num=CUR0, border=True)
    cell(wsF, f"I{i}", int(r["Wynagrodzenia"]), num=CUR0, border=True)
    cell(wsF, f"J{i}", int(r["Marketing"]), num=CUR0, border=True)
    cell(wsF, f"K{i}", int(r["Inwestycje"]), num=CUR0, border=True)
    cell(wsF, f"L{i}", f"=G{i}+H{i}+I{i}+J{i}", num=CUR0, border=True)
    cell(wsF, f"M{i}", f"=F{i}-L{i}", num=CUR, border=True)
    cell(wsF, f"N{i}", f"=IF(F{i}=0,0,M{i}/F{i})", num=PCT, border=True)
for col, w in zip("ABCDEFGHIJKLMN", [8, 16, 7, 8, 9, 13, 13, 14, 14, 12, 12, 13, 13, 9]):
    wsF.column_dimensions[col].width = w
wsF.freeze_panes = "A2"

# --- Rekomendacje ---
wsR = wb.create_sheet("Rekomendacje")
naglowek_tabeli(wsR, ["ID", "Slot", "Klucz", "Obszar", "Diagnoza", "Akcja",
                      "Rekomendacja", "Priorytet", "Potencjalny wpływ"])
for i, r in enumerate(rekom, start=2):
    cell(wsR, f"A{i}", r["ID"], border=True)
    cell(wsR, f"B{i}", r["Slot"], align="center", border=True)
    cell(wsR, f"C{i}", r["Klucz"], border=True)
    cell(wsR, f"D{i}", r["Obszar"], border=True)
    cell(wsR, f"E{i}", r["Diagnoza"], wrap=True, border=True)
    cell(wsR, f"F{i}", r["Akcja"], align="center", bold=True, border=True)
    cell(wsR, f"G{i}", r["Rekomendacja"], wrap=True, border=True)
    cell(wsR, f"H{i}", r["Priorytet"], align="center", border=True)
    cell(wsR, f"I{i}", r["Wplyw"], border=True)
for col, w in zip("ABCDEFGHI", [8, 6, 14, 18, 40, 10, 45, 10, 24]):
    wsR.column_dimensions[col].width = w
wsR.freeze_panes = "A2"

# --- Inwestycje (uporządkowane malejąco + klucz slota do lookupu) ---
wsI = wb.create_sheet("Inwestycje")
naglowek_tabeli(wsI, ["ID", "Kategoria", "Kwota", "Oczekiwany ROI (%)", "Klucz"])
for i, r in enumerate(inwest_slot, start=2):
    cell(wsI, f"A{i}", r["ID"], border=True)
    cell(wsI, f"B{i}", r["Kategoria"], border=True)
    cell(wsI, f"C{i}", int(r["Kwota"]), num=CUR0, border=True)
    cell(wsI, f"D{i}", float(r["OczekiwanyROI"]), num='0.0"%"', align="center", border=True)
    cell(wsI, f"E{i}", r["Klucz"], border=True)
for col, w in zip("ABCDE", [8, 26, 16, 18, 14]):
    wsI.column_dimensions[col].width = w
wsI.freeze_panes = "A2"

# --- Decyzje (uporządkowane chronologicznie + klucz slota do lookupu) ---
wsD = wb.create_sheet("Decyzje")
naglowek_tabeli(wsD, ["ID", "Data", "Decyzja", "Wpływ", "Efekt miesięczny", "Klucz"])
for i, r in enumerate(decyzje_slot, start=2):
    cell(wsD, f"A{i}", r["ID"], border=True)
    cell(wsD, f"B{i}", r["Data"], align="center", border=True)
    cell(wsD, f"C{i}", r["Decyzja"], border=True)
    cell(wsD, f"D{i}", r["Wplyw"], align="center", border=True)
    cell(wsD, f"E{i}", int(r["EfektMiesieczny"]), num=CUR, border=True)
    cell(wsD, f"F{i}", r["Klucz"], border=True)
for col, w in zip("ABCDEF", [8, 12, 42, 12, 16, 14]):
    wsD.column_dimensions[col].width = w
wsD.freeze_panes = "A2"

# ===========================================================================
# ARKUSZ POMOCNICZY (silnik interaktywności + dane do wykresu)
# ===========================================================================
wsP = wb.create_sheet("Pomocnicze")
cell(wsP, "A1", "Wybrana firma:")
cell(wsP, "B1", "=Panel!C5")
cell(wsP, "A2", "ID firmy:")
cell(wsP, "B2", '=IFERROR(INDEX(Klienci!$A:$A,MATCH($B$1,Klienci!$B:$B,0)),"")')
# tabela 18 miesięcy dla wybranej firmy
cell(wsP, "A4", "Okres", bold=True)
cell(wsP, "B4", "Przychody", bold=True)
cell(wsP, "C4", "Koszty", bold=True)
cell(wsP, "D4", "Zysk/Strata", bold=True)
for idx, ok in enumerate(OKRESY):
    r = 5 + idx
    cell(wsP, f"A{r}", ok)
    key = f'$B$2&"|"&A{r}'
    cell(wsP, f"B{r}", f'=IFERROR(INDEX(Finanse!$F:$F,MATCH({key},Finanse!$B:$B,0)),0)', num=CUR0)
    cell(wsP, f"C{r}", f'=IFERROR(INDEX(Finanse!$L:$L,MATCH({key},Finanse!$B:$B,0)),0)', num=CUR0)
    cell(wsP, f"D{r}", f'=IFERROR(INDEX(Finanse!$M:$M,MATCH({key},Finanse!$B:$B,0)),0)', num=CUR0)
for col, w in zip("ABCD", [10, 14, 14, 14]):
    wsP.column_dimensions[col].width = w

# dane pod wykres pierścieniowy struktury kosztów (dla wybranej firmy, dynamiczne)
cell(wsP, "F1", "Koszty stałe")
cell(wsP, "G1", '=AVERAGEIFS(Finanse!$G:$G,Finanse!$A:$A,$B$2)', num=CUR0)
cell(wsP, "F2", "Koszty zmienne")
cell(wsP, "G2", '=AVERAGEIFS(Finanse!$H:$H,Finanse!$A:$A,$B$2)', num=CUR0)
cell(wsP, "F3", "Wynagrodzenia")
cell(wsP, "G3", '=AVERAGEIFS(Finanse!$I:$I,Finanse!$A:$A,$B$2)', num=CUR0)
cell(wsP, "F4", "Marketing")
cell(wsP, "G4", '=AVERAGEIFS(Finanse!$J:$J,Finanse!$A:$A,$B$2)', num=CUR0)

# ===========================================================================
# PANEL — DASHBOARD
# ===========================================================================
ws = wb.create_sheet("Panel")
wb.move_sheet("Panel", -(len(wb.sheetnames) - 1))  # Panel na początek
ws.sheet_view.showGridLines = False

# Szerokości kolumn
ws.column_dimensions["A"].width = 2.5
for col in "BCDEFGHI":
    ws.column_dimensions[col].width = 16.5
ws.column_dimensions["B"].width = 22

ID = "Pomocnicze!$B$2"   # odwołanie do wybranego ID
NAME = "$C$5"

def avgif(col):
    return f'=IFERROR(AVERAGEIFS(Finanse!${col}:${col},Finanse!$A:$A,{ID}),0)'

def profile(col):
    return f'=IFERROR(INDEX(Klienci!${col}:${col},MATCH({NAME},Klienci!$B:$B,0)),"")'

# --- Tytuł ---
ws.merge_cells("B2:I2")
cell(ws, "B2", "PANEL ANALITYKA FINANSOWEGO", bold=True, size=22, color=WHITE, align="left")
box(ws, "B2:I2", fill=NAVY)
ws.row_dimensions[2].height = 40
ws.merge_cells("B3:I3")
cell(ws, "B3", "Interaktywny przegląd kondycji finansowej — wybierz firmę z listy, a panel przeliczy się sam",
     size=10, color=WHITE, italic=True)
box(ws, "B3:I3", fill=NAVY_D)
ws.row_dimensions[3].height = 20

# --- Selektor firmy ---
ws.row_dimensions[5].height = 30
cell(ws, "B5", "WYBIERZ FIRMĘ", bold=True, size=11, color=WHITE, fill=TEAL, align="center", border=True)
ws.merge_cells("C5:E5")
cell(ws, "C5", klienci[0]["Nazwa"], bold=True, size=13, color=NAVY, fill="FFFFFF", align="left", border=True)
box(ws, "C5:E5", fill="FFFFFF", border=True)
# walidacja danych (rozwijana lista nazw firm)
dv = DataValidation(type="list", formula1=f"=Klienci!$B$2:$B${len(klienci)+1}", allow_blank=False)
dv.prompt = "Wybierz firmę z listy"
dv.promptTitle = "Firma"
ws.add_data_validation(dv)
dv.add(ws["C5"])

# --- Przyciski nawigacji ---
ws.merge_cells("F5:G5")
cell(ws, "F5", '=HYPERLINK("#\'Analiza firmy\'!A1","▶  Analiza firmy")',
     bold=True, size=10, color=WHITE, fill=TEAL, align="center", border=True)
box(ws, "F5:G5", fill=TEAL, border=True)
ws.merge_cells("H5:I5")
cell(ws, "H5", '=HYPERLINK("#Rankingi!A1","▦  Rankingi SQL")',
     bold=True, size=10, color=WHITE, fill=SLATE, align="center", border=True)
box(ws, "H5:I5", fill=SLATE, border=True)

# --- Profil firmy (wiersz 6) ---
ws.row_dimensions[6].height = 22
prof_items = [("B6", "Branża:", "C6", "C"), ("D6", "Region:", "E6", "D"),
              ("F6", "Pracownicy:", "G6", "F"), ("H6", "Kondycja:", "I6", "H")]
for lab_c, lab, val_c, src in prof_items:
    cell(ws, lab_c, lab, bold=True, size=10, color=SLATE, align="right")
    cell(ws, val_c, profile(src), size=10, color=INK, align="left")
ws["G6"].number_format = "0"

# ===========================================================================
# KARTY KPI (wiersze 9-10)
# ===========================================================================
cell(ws, "B8", "KLUCZOWE WSKAŹNIKI  ·  średnia miesięczna", bold=True, size=12, color=NAVY)
ws.row_dimensions[9].height = 18
ws.row_dimensions[10].height = 34

kpi = [
    ("B", "C", "Średni przychód / mc", avgif("F"), CUR0, SLATE),
    ("D", "E", "Średnie koszty / mc",  avgif("L"), CUR0, SLATE),
    ("F", "G", "Średni zysk / mc",     avgif("M"), CUR,  NAVY),
    ("H", "I", "Marża netto",          f'=IFERROR(AVERAGEIFS(Finanse!$M:$M,Finanse!$A:$A,{ID})/AVERAGEIFS(Finanse!$F:$F,Finanse!$A:$A,{ID}),0)', PCT, NAVY),
]
for c1, c2, label, formula, numfmt, valcolor in kpi:
    ws.merge_cells(f"{c1}9:{c2}9")
    cell(ws, f"{c1}9", label, bold=True, size=9, color=WHITE, fill=SLATE, align="center")
    box(ws, f"{c1}9:{c2}9", fill=SLATE)
    ws.merge_cells(f"{c1}10:{c2}10")
    cell(ws, f"{c1}10", formula, bold=True, size=15, color=valcolor, fill=GRAY_BG, align="center", num=numfmt, border=True)
    box(ws, f"{c1}10:{c2}10", fill=GRAY_BG, border=True)

# Zysk i marża: kolor zależny od znaku (formatowanie warunkowe)
red_font  = Font(name=FONT, bold=True, size=15, color=RED)
green_font= Font(name=FONT, bold=True, size=15, color=GREEN)
for rng in ["F10:G10", "H10:I10"]:
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{rng.split(':')[0]}<0"],
                                  font=red_font, fill=PatternFill("solid", fgColor=RED_BG)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{rng.split(':')[0]}>=0"],
                                  font=green_font, fill=PatternFill("solid", fgColor=GREEN_BG)))

# --- Baner STATUS (wiersz 12) ---
ws.row_dimensions[12].height = 30
ws.merge_cells("B12:I12")
cell(ws, "B12", '=IF(F10<0,"▼  STRATA — firma traci pieniądze, wymaga działań naprawczych","▲  ZYSK — firma rentowna")',
     bold=True, size=13, align="center", color=WHITE)
box(ws, "B12:I12", border=True)
ws.conditional_formatting.add("B12:I12", FormulaRule(formula=["$F$10<0"],
                              fill=PatternFill("solid", fgColor=RED)))
ws.conditional_formatting.add("B12:I12", FormulaRule(formula=["$F$10>=0"],
                              fill=PatternFill("solid", fgColor=GREEN)))

# ===========================================================================
# RACHUNEK — średni miesiąc (lewo) + WYKRES (prawo)
# ===========================================================================
cell(ws, "B14", "RACHUNEK — średni miesiąc", bold=True, size=12, color=NAVY)
cell(ws, "F14", "PRZYCHODY vs KOSZTY  ·  18 miesięcy", bold=True, size=12, color=NAVY)

# nagłówek tabeli P&L
ws.row_dimensions[15].height = 20
cell(ws, "B15", "Pozycja", bold=True, color=WHITE, fill=SLATE, border=True)
cell(ws, "C15", "Kwota / mc", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
ws.merge_cells("D15:E15")
cell(ws, "D15", "% przychodu", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(ws, "D15:E15", fill=SLATE, border=True)

pl_rows = [
    ("Przychody", avgif("F"), False),
    ("Koszty stałe", avgif("G"), False),
    ("Koszty zmienne", avgif("H"), False),
    ("Wynagrodzenia", avgif("I"), False),
    ("Marketing", avgif("J"), False),
    ("Zysk / Strata", avgif("M"), True),
]
for k, (label, formula, is_profit) in enumerate(pl_rows):
    r = 16 + k
    ws.row_dimensions[r].height = 19
    fill = "EEF2F7" if k % 2 == 0 else WHITE
    if is_profit:
        fill = GRAY_BG
    cell(ws, f"B{r}", label, bold=is_profit, color=INK, fill=fill, border=True)
    cell(ws, f"C{r}", formula, bold=is_profit, num=CUR, fill=fill, align="right", border=True)
    ws.merge_cells(f"D{r}:E{r}")
    cell(ws, f"D{r}", f"=IFERROR(C{r}/$C$16,0)", num=PCT, fill=fill, align="center", border=True, bold=is_profit)
    box(ws, f"D{r}:E{r}", fill=fill, border=True)
# kolor zysku w rachunku
ws.conditional_formatting.add("C21", FormulaRule(formula=["C21<0"], font=Font(name=FONT, bold=True, color=RED)))
ws.conditional_formatting.add("C21", FormulaRule(formula=["C21>=0"], font=Font(name=FONT, bold=True, color=GREEN)))

# --- Wykres liniowy (Przychody vs Koszty) ---
chart = LineChart()
chart.title = None
chart.style = 2
chart.height = 7.2
chart.width = 13.5
data = Reference(wsP, min_col=2, max_col=3, min_row=4, max_row=22)  # Przychody, Koszty + nagłówki
cats = Reference(wsP, min_col=1, min_row=5, max_row=22)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.x_axis.delete = False
chart.y_axis.delete = False
chart.y_axis.numFmt = '#,##0'
chart.x_axis.txPr = None
s0 = chart.series[0]; s0.graphicalProperties.line.solidFill = TEAL; s0.graphicalProperties.line.width = 28000
s1 = chart.series[1]; s1.graphicalProperties.line.solidFill = RED; s1.graphicalProperties.line.width = 28000
chart.x_axis.majorTickMark = "out"
ws.add_chart(chart, "F15")

# ===========================================================================
# REKOMENDACJE ANALITYKA (wiersze 25+)
# ===========================================================================
cell(ws, "B24", "REKOMENDACJE ANALITYKA  ·  co dodać, co odjąć, co zmienić", bold=True, size=12, color=NAVY)
ws.row_dimensions[25].height = 22
hdrs = [("B25", "Obszar"), ("C25", "Akcja"), ("D25", "Diagnoza"), ("F25", "Rekomendacja"),
        ("H25", "Priorytet"), ("I25", "Potencjalny wpływ")]
ws.merge_cells("D25:E25"); ws.merge_cells("F25:G25")
for coord, txt in hdrs:
    cell(ws, coord, txt, bold=True, color=WHITE, fill=NAVY, align="center", border=True)
box(ws, "D25:E25", fill=NAVY, border=True)
box(ws, "F25:G25", fill=NAVY, border=True)

def reckey(slot):
    return f'{ID}&"|R{slot}"'

for slot in range(1, 7):
    r = 25 + slot
    ws.row_dimensions[r].height = 46
    ws.merge_cells(f"D{r}:E{r}"); ws.merge_cells(f"F{r}:G{r}")
    fill = WHITE if slot % 2 else "F7F9FC"
    cell(ws, f"B{r}", f'=IFERROR(INDEX(Rekomendacje!$D:$D,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         bold=True, size=10, fill=fill, wrap=True, border=True, valign="top")
    cell(ws, f"C{r}", f'=IFERROR(INDEX(Rekomendacje!$F:$F,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         bold=True, size=10, fill=fill, align="center", border=True)
    cell(ws, f"D{r}", f'=IFERROR(INDEX(Rekomendacje!$E:$E,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         size=9, fill=fill, wrap=True, border=True, valign="top")
    box(ws, f"D{r}:E{r}", fill=fill, border=True)
    cell(ws, f"F{r}", f'=IFERROR(INDEX(Rekomendacje!$G:$G,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         size=9, fill=fill, wrap=True, border=True, valign="top")
    box(ws, f"F{r}:G{r}", fill=fill, border=True)
    cell(ws, f"H{r}", f'=IFERROR(INDEX(Rekomendacje!$H:$H,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         size=9, fill=fill, align="center", border=True)
    cell(ws, f"I{r}", f'=IFERROR(INDEX(Rekomendacje!$I:$I,MATCH({reckey(slot)},Rekomendacje!$C:$C,0)),"")',
         size=9, fill=fill, wrap=True, border=True, valign="top")

# Kolory akcji (formatowanie warunkowe na kolumnie C)
rng_akcja = "C26:C31"
akcje_kolory = [("DODAĆ", GREEN, GREEN_BG), ("ODJĄĆ", RED, RED_BG),
                ("ZMIENIĆ", AMBER, AMBER_BG), ("UTRZYMAĆ", BLUE, BLUE_BG)]
for txt, fg, bg in akcje_kolory:
    ws.conditional_formatting.add(rng_akcja, FormulaRule(
        formula=[f'ISNUMBER(SEARCH("{txt}",C26))'],
        font=Font(name=FONT, bold=True, size=10, color=fg),
        fill=PatternFill("solid", fgColor=bg)))

# Priorytet — kolor tekstu
rng_pri = "H26:H31"
for txt, fg in [("Wysoki", RED), ("Średni", AMBER), ("Niski", SLATE)]:
    ws.conditional_formatting.add(rng_pri, FormulaRule(
        formula=[f'ISNUMBER(SEARCH("{txt}",H26))'],
        font=Font(name=FONT, bold=True, size=9, color=fg)))

# Stopka
ws.merge_cells("B33:I33")
cell(ws, "B33", "Projekt Analityk Finansowy · Dzień 4 — wykresy: struktura kosztów, zysk miesięczny, rankingi branż i firm · dane losowe (50 firm × 18 miesięcy)",
     size=8, color=SLATE, italic=True, align="center")

ws.sheet_view.zoomScale = 100
wsP.sheet_state = "hidden"  # arkusz silnika ukryty

# ===========================================================================
# ARKUSZ "ANALIZA FIRMY" — pełny obraz wybranej firmy (Dzień 2)
#   napędzany tym samym wyborem co Panel (Pomocnicze!$B$2 = ID, $B$1 = nazwa)
# ===========================================================================
wsA = wb.create_sheet("Analiza firmy")
wsA.sheet_view.showGridLines = False
wsA.sheet_view.zoomScale = 100
wsA.column_dimensions["A"].width = 2.5
for col, w in zip("BCDEFGHIJ", [11, 14, 13, 13, 14, 12, 13, 13, 9]):
    wsA.column_dimensions[col].width = w

AID = "Pomocnicze!$B$2"
ANAME = "Pomocnicze!$B$1"

def kl(col):  # lookup pola z Klienci po nazwie wybranej firmy
    return f'IFERROR(INDEX(Klienci!${col}:${col},MATCH({ANAME},Klienci!$B:$B,0)),"")'

# --- Tytuł + nazwa firmy + powrót ---
wsA.merge_cells("B2:J2")
cell(wsA, "B2", "ANALIZA FIRMY — PEŁNY OBRAZ", bold=True, size=20, color=WHITE, align="left")
box(wsA, "B2:J2", fill=NAVY)
wsA.row_dimensions[2].height = 36
wsA.merge_cells("B3:F3")
cell(wsA, "B3", "=" + ANAME, bold=True, size=14, color=WHITE, align="left")
box(wsA, "B3:F3", fill=NAVY_D)
wsA.merge_cells("G3:J3")
cell(wsA, "G3", '=HYPERLINK("#Panel!C5","«  wróć do Panelu / zmień firmę")',
     size=10, color=WHITE, fill=NAVY_D, align="right", italic=True)
box(wsA, "G3:J3", fill=NAVY_D)
wsA.row_dimensions[3].height = 22
# profil
wsA.merge_cells("B4:J4")
cell(wsA, "B4",
     f'="Branża: "&{kl("C")}&"     ·     Region: "&{kl("D")}&"     ·     Pracownicy: "&{kl("F")}&"     ·     Model: "&{kl("G")}&"     ·     Kondycja: "&{kl("H")}',
     size=10, color=SLATE, align="left")
wsA.row_dimensions[4].height = 20

# --- Pasek wskaźników (insighty) — 6 kart w siatce 3x2 (rzędy 6-9) ---
ZR = "C13:C30"   # przychody
ZZ = "I13:I30"   # zysk
ZO = "B13:B30"   # okresy

def card(lab_rng, lab, val_rng, val, numfmt, valcolor=NAVY):
    l0 = lab_rng.split(":")[0]; v0 = val_rng.split(":")[0]
    wsA.merge_cells(lab_rng)
    cell(wsA, l0, lab, bold=True, size=9, color=WHITE, fill=SLATE, align="center", wrap=True)
    box(wsA, lab_rng, fill=SLATE)
    wsA.merge_cells(val_rng)
    cell(wsA, v0, val, bold=True, size=14, color=valcolor, fill=GRAY_BG, align="center", num=numfmt, border=True)
    box(wsA, val_rng, fill=GRAY_BG, border=True)

wsA.row_dimensions[6].height = 26
wsA.row_dimensions[7].height = 26
wsA.row_dimensions[8].height = 26
wsA.row_dimensions[9].height = 26
card("B6:D6", "Miesięcy na minusie (z 18)", "B7:D7", f'=COUNTIF({ZZ},"<0")', "0", RED)
card("E6:G6", f'="Najlepszy miesiąc · "&INDEX({ZO},MATCH(MAX({ZZ}),{ZZ},0))', "E7:G7", f'=MAX({ZZ})', CUR, GREEN)
card("H6:J6", f'="Najsłabszy miesiąc · "&INDEX({ZO},MATCH(MIN({ZZ}),{ZZ},0))', "H7:J7", f'=MIN({ZZ})', CUR, RED)
card("B8:D8", "Zmienność przychodów (m/m)", "B9:D9", f'=IFERROR(STDEV({ZR})/AVERAGE({ZR}),0)', PCT, NAVY)
card("E8:G8", f'="Suma inwestycji · śr. ROI "&TEXT(IFERROR(AVERAGEIF(Inwestycje!$A:$A,{AID},Inwestycje!$D:$D),0),"0.0")&"%"',
     "E9:G9", f'=SUMIF(Inwestycje!$A:$A,{AID},Inwestycje!$C:$C)', CUR0, TEAL)
card("H8:J8", "Łączny efekt decyzji / mc", "H9:J9", f'=SUMIF(Decyzje!$A:$A,{AID},Decyzje!$E:$E)', CUR, NAVY)

# kolory zależne od znaku
for cc in ["E7", "H7", "H9"]:
    wsA.conditional_formatting.add(cc, FormulaRule(formula=[f"{cc}<0"], font=Font(name=FONT, bold=True, size=14, color=RED)))
    wsA.conditional_formatting.add(cc, FormulaRule(formula=[f"{cc}>=0"], font=Font(name=FONT, bold=True, size=14, color=GREEN)))
wsA.conditional_formatting.add("B7", FormulaRule(formula=["B7>0"], font=Font(name=FONT, bold=True, size=14, color=RED)))
wsA.conditional_formatting.add("B7", FormulaRule(formula=["B7=0"], font=Font(name=FONT, bold=True, size=14, color=GREEN)))

# ===========================================================================
# RACHUNEK WYNIKÓW — miesiąc po miesiącu
# ===========================================================================
cell(wsA, "B11", "RACHUNEK WYNIKÓW — miesiąc po miesiącu (18 m-cy)", bold=True, size=12, color=NAVY)
mb_head = ["Okres", "Przychody", "Koszty stałe", "Koszty zmienne", "Wynagrodzenia",
           "Marketing", "Koszty razem", "Zysk / Strata", "Marża"]
wsA.row_dimensions[12].height = 28
for j, h in enumerate(mb_head):
    c = get_column_letter(2 + j)
    cell(wsA, f"{c}12", h, bold=True, color=WHITE, fill=SLATE, align="center", border=True, wrap=True)

for idx, ok in enumerate(OKRESY):
    r = 13 + idx
    wsA.row_dimensions[r].height = 16
    fill = "EEF2F7" if idx % 2 == 0 else WHITE
    key = f'{AID}&"|"&B{r}'
    def mfx(fcol):  # INDEX/MATCH na Finanse dla bieżącego klucza
        return f'=IFERROR(INDEX(Finanse!${fcol}:${fcol},MATCH({key},Finanse!$B:$B,0)),0)'
    cell(wsA, f"B{r}", ok, align="center", fill=fill, border=True, size=10)
    cell(wsA, f"C{r}", mfx("F"), num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"D{r}", mfx("G"), num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"E{r}", mfx("H"), num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"F{r}", mfx("I"), num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"G{r}", mfx("J"), num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"H{r}", f"=D{r}+E{r}+F{r}+G{r}", num=CUR0, fill=fill, border=True, align="right", size=10)
    cell(wsA, f"I{r}", f"=C{r}-H{r}", num=CUR, fill=fill, border=True, align="right", size=10, bold=True)
    cell(wsA, f"J{r}", f"=IF(C{r}=0,0,I{r}/C{r})", num=PCT, fill=fill, border=True, align="center", size=10)

# wiersz podsumowania (średnia / mc)
rs = 31
wsA.row_dimensions[rs].height = 19
cell(wsA, f"B{rs}", "Średnia / mc", bold=True, color=WHITE, fill=NAVY, align="center", border=True)
for col in "CDEFGH":
    cell(wsA, f"{col}{rs}", f"=AVERAGE({col}13:{col}30)", num=CUR0, bold=True, fill=GRAY_BG, border=True, align="right")
cell(wsA, f"I{rs}", "=AVERAGE(I13:I30)", num=CUR, bold=True, fill=GRAY_BG, border=True, align="right")
cell(wsA, f"J{rs}", "=IFERROR(AVERAGE(I13:I30)/AVERAGE(C13:C30),0)", num=PCT, bold=True, fill=GRAY_BG, border=True, align="center")

# kolor zysku i marży zależny od znaku
wsA.conditional_formatting.add("I13:I31", FormulaRule(formula=["I13<0"], font=Font(name=FONT, bold=True, color=RED)))
wsA.conditional_formatting.add("I13:I31", FormulaRule(formula=["I13>=0"], font=Font(name=FONT, bold=True, color=GREEN)))
wsA.conditional_formatting.add("J13:J31", FormulaRule(formula=["J13<0"], font=Font(name=FONT, color=RED)))

# ===========================================================================
# DZIENNIK DECYZJI BIZNESOWYCH
# ===========================================================================
cell(wsA, "B33", "DZIENNIK DECYZJI BIZNESOWYCH  ·  co firma zrobiła i jaki to miało skutek", bold=True, size=12, color=NAVY)
wsA.row_dimensions[34].height = 20
cell(wsA, "B34", "Data", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
wsA.merge_cells("C34:G34"); cell(wsA, "C34", "Decyzja", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(wsA, "C34:G34", fill=SLATE, border=True)
cell(wsA, "H34", "Wpływ", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
wsA.merge_cells("I34:J34"); cell(wsA, "I34", "Efekt miesięczny", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(wsA, "I34:J34", fill=SLATE, border=True)

for s in range(1, MAX_DEC + 1):
    r = 34 + s
    wsA.row_dimensions[r].height = 18
    fill = WHITE if s % 2 else "F7F9FC"
    key = f'{AID}&"|D{s}"'
    cell(wsA, f"B{r}", f'=IFERROR(INDEX(Decyzje!$B:$B,MATCH({key},Decyzje!$F:$F,0)),"")', align="center", fill=fill, border=True, size=10)
    wsA.merge_cells(f"C{r}:G{r}")
    cell(wsA, f"C{r}", f'=IFERROR(INDEX(Decyzje!$C:$C,MATCH({key},Decyzje!$F:$F,0)),"")', fill=fill, border=True, size=10)
    box(wsA, f"C{r}:G{r}", fill=fill, border=True)
    cell(wsA, f"H{r}", f'=IFERROR(INDEX(Decyzje!$D:$D,MATCH({key},Decyzje!$F:$F,0)),"")', align="center", fill=fill, border=True, size=10)
    wsA.merge_cells(f"I{r}:J{r}")
    cell(wsA, f"I{r}", f'=IFERROR(INDEX(Decyzje!$E:$E,MATCH({key},Decyzje!$F:$F,0)),"")', num=CUR, align="right", fill=fill, border=True, size=10)
    box(wsA, f"I{r}:J{r}", fill=fill, border=True)

dr0, dr1 = 35, 34 + MAX_DEC
wsA.conditional_formatting.add(f"I{dr0}:I{dr1}", FormulaRule(formula=[f"AND(ISNUMBER(I{dr0}),I{dr0}<0)"], font=Font(name=FONT, bold=True, color=RED)))
wsA.conditional_formatting.add(f"I{dr0}:I{dr1}", FormulaRule(formula=[f"AND(ISNUMBER(I{dr0}),I{dr0}>0)"], font=Font(name=FONT, bold=True, color=GREEN)))
wsA.conditional_formatting.add(f"H{dr0}:H{dr1}", FormulaRule(formula=[f'ISNUMBER(SEARCH("pozytywny",H{dr0}))'], font=Font(name=FONT, bold=True, color=GREEN)))
wsA.conditional_formatting.add(f"H{dr0}:H{dr1}", FormulaRule(formula=[f'ISNUMBER(SEARCH("negatywny",H{dr0}))'], font=Font(name=FONT, bold=True, color=RED)))
wsA.conditional_formatting.add(f"H{dr0}:H{dr1}", FormulaRule(formula=[f'ISNUMBER(SEARCH("neutralny",H{dr0}))'], font=Font(name=FONT, color=SLATE)))

# ===========================================================================
# PORTFEL INWESTYCJI
# ===========================================================================
inv_hdr_row = 34 + MAX_DEC + 2
cell(wsA, f"B{inv_hdr_row-1}", "PORTFEL INWESTYCJI  ·  w co firma inwestuje i jaki zwrot zakłada", bold=True, size=12, color=NAVY)
wsA.row_dimensions[inv_hdr_row].height = 20
wsA.merge_cells(f"B{inv_hdr_row}:F{inv_hdr_row}"); cell(wsA, f"B{inv_hdr_row}", "Kategoria", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(wsA, f"B{inv_hdr_row}:F{inv_hdr_row}", fill=SLATE, border=True)
wsA.merge_cells(f"G{inv_hdr_row}:H{inv_hdr_row}"); cell(wsA, f"G{inv_hdr_row}", "Kwota", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(wsA, f"G{inv_hdr_row}:H{inv_hdr_row}", fill=SLATE, border=True)
wsA.merge_cells(f"I{inv_hdr_row}:J{inv_hdr_row}"); cell(wsA, f"I{inv_hdr_row}", "Oczekiwany ROI", bold=True, color=WHITE, fill=SLATE, align="center", border=True)
box(wsA, f"I{inv_hdr_row}:J{inv_hdr_row}", fill=SLATE, border=True)

for s in range(1, MAX_INV + 1):
    r = inv_hdr_row + s
    wsA.row_dimensions[r].height = 18
    fill = WHITE if s % 2 else "F7F9FC"
    key = f'{AID}&"|I{s}"'
    wsA.merge_cells(f"B{r}:F{r}")
    cell(wsA, f"B{r}", f'=IFERROR(INDEX(Inwestycje!$B:$B,MATCH({key},Inwestycje!$E:$E,0)),"")', fill=fill, border=True, size=10)
    box(wsA, f"B{r}:F{r}", fill=fill, border=True)
    wsA.merge_cells(f"G{r}:H{r}")
    cell(wsA, f"G{r}", f'=IFERROR(INDEX(Inwestycje!$C:$C,MATCH({key},Inwestycje!$E:$E,0)),"")', num=CUR0, align="right", fill=fill, border=True, size=10)
    box(wsA, f"G{r}:H{r}", fill=fill, border=True)
    wsA.merge_cells(f"I{r}:J{r}")
    cell(wsA, f"I{r}", f'=IFERROR(INDEX(Inwestycje!$D:$D,MATCH({key},Inwestycje!$E:$E,0)),"")', num='0.0"%"', align="center", fill=fill, border=True, size=10)
    box(wsA, f"I{r}:J{r}", fill=fill, border=True)

# stopka
foot = inv_hdr_row + MAX_INV + 2
wsA.merge_cells(f"B{foot}:J{foot}")
cell(wsA, f"B{foot}", "Analiza przelicza się automatycznie dla firmy wybranej na Panelu · Projekt Analityk Finansowy · Dzień 2",
     size=8, color=SLATE, italic=True, align="center")

# Analiza firmy tuż po Panelu
_idx = wb.sheetnames.index("Analiza firmy")
wb.move_sheet("Analiza firmy", 1 - _idx)

# ===========================================================================
# ARKUSZ "RANKINGI" — migawka wyników zapytań SQL (Dzień 3)
# ===========================================================================
wsR = wb.create_sheet("Rankingi")
wsR.sheet_view.showGridLines = False
wsR.sheet_view.zoomScale = 100
wsR.column_dimensions["A"].width = 2.5
for col, w in zip("BCDEFG", [6, 30, 20, 16, 14, 11]):
    wsR.column_dimensions[col].width = w

# tytuł + nawigacja
wsR.merge_cells("B2:G2")
cell(wsR, "B2", "RANKINGI I ANALIZY  ·  SQL", bold=True, size=20, color=WHITE, align="left")
box(wsR, "B2:G2", fill=NAVY)
wsR.row_dimensions[2].height = 36
wsR.merge_cells("B3:E3")
cell(wsR, "B3", "Wyniki zapytań z bazy analityk.db — migawka.  Zapytania w pliku zapytania.sql",
     size=10, color=WHITE, fill=NAVY_D, italic=True)
box(wsR, "B3:E3", fill=NAVY_D)
wsR.merge_cells("F3:G3")
cell(wsR, "F3", '=HYPERLINK("#Panel!C5","«  Panel")', size=10, color=WHITE, fill=NAVY_D, align="right", italic=True)
box(wsR, "F3:G3", fill=NAVY_D)
wsR.row_dimensions[3].height = 20

def render_table(rr, title, headers, rows_data, red_cols=()):
    cell(wsR, f"B{rr}", title, bold=True, size=12, color=NAVY); rr += 1
    wsR.row_dimensions[rr].height = 26
    for col, h in zip("BCDEFG", headers):
        cell(wsR, f"{col}{rr}", h, bold=True, color=WHITE, fill=NAVY,
             align=("left" if col == "C" else "center"), border=True, wrap=True)
    data_start = rr + 1
    for i, row in enumerate(rows_data):
        rr += 1
        wsR.row_dimensions[rr].height = 17
        fill = "EEF2F7" if i % 2 == 0 else WHITE
        for col, (val, kind) in zip("BCDEFG", row):
            if col == "C" or kind == "txt":
                al = "left"
            elif kind in ("int", "pct"):
                al = "center"
            else:
                al = "right"
            num = {"cur": CUR, "cur0": CUR0, "pct": '0.0"%"'}.get(kind)
            cell(wsR, f"{col}{rr}", val, fill=fill, border=True, size=10, align=al, num=num)
    data_end = rr
    for col in red_cols:
        wsR.conditional_formatting.add(f"{col}{data_start}:{col}{data_end}",
            FormulaRule(formula=[f"{col}{data_start}<0"], font=Font(name=FONT, bold=True, color=RED)))
        wsR.conditional_formatting.add(f"{col}{data_start}:{col}{data_end}",
            FormulaRule(formula=[f"{col}{data_start}>=0"], font=Font(name=FONT, color=GREEN)))
    return rr + 2  # pusty wiersz po sekcji

# --- przygotowanie danych z wyników SQL ---
_, rowsM = load_wynik("ranking_marza.csv")    # pozycja,Nazwa,Branza,Kondycja,przychod_mc,zysk_mc,marza_proc
def ranking_rows(rs):
    return [[(int(r[0]), "int"), (r[1], "txt"), (r[2], "txt"),
             (int(float(r[4])), "cur0"), (int(float(r[5])), "cur"), (float(r[6]), "pct")] for r in rs]

_, rowsK = load_wynik("kohorty_branze.csv")    # Branza,liczba_firm,sr_przychod_mc,sr_marza_proc,firm_na_minusie
koh = [[("", "txt"), (r[0], "txt"), (int(r[1]), "int"),
        (int(float(r[2])), "cur0"), (float(r[3]), "pct"), (int(r[4]), "int")] for r in rowsK]

_, rowsW = load_wynik("wzrost.csv")            # Nazwa,Branza,start_6mc,ostatnie_6mc,wzrost_proc
def wz_rows(rs):
    return [[("", "txt"), (r[0], "txt"), (r[1], "txt"),
             (int(float(r[2])), "cur0"), (int(float(r[3])), "cur0"), (float(r[4]), "pct")] for r in rs]

rr = 5
rr = render_table(rr, "TOP 10 — NAJWYŻSZA MARŻA NETTO",
                  ["#", "Firma", "Branża", "Przychód / mc", "Zysk / mc", "Marża"],
                  ranking_rows(rowsM[:10]), red_cols=["F", "G"])
rr = render_table(rr, "DÓŁ 10 — POD NAJWIĘKSZĄ PRESJĄ",
                  ["#", "Firma", "Branża", "Przychód / mc", "Zysk / mc", "Marża"],
                  ranking_rows(rowsM[-10:]), red_cols=["F", "G"])
rr = render_table(rr, "KOHORTY BRANŻOWE — ŚREDNIE WG BRANŻY",
                  ["", "Branża", "Firm", "Śr. przychód / mc", "Śr. marża", "Na minusie"],
                  koh, red_cols=["F"])
rr = render_table(rr, "LIDERZY WZROSTU — TOP 5",
                  ["", "Firma", "Branża", "Start 6 mc", "Ostatnie 6 mc", "Wzrost"],
                  wz_rows(rowsW[:5]), red_cols=["G"])
rr = render_table(rr, "POD PRESJĄ SPADKU — DÓŁ 5",
                  ["", "Firma", "Branża", "Start 6 mc", "Ostatnie 6 mc", "Wzrost"],
                  wz_rows(rowsW[-5:]), red_cols=["G"])

wsR.merge_cells(f"B{rr}:G{rr}")
cell(wsR, f"B{rr}", "Dane policzone zapytaniami SQL na bazie analityk.db · Projekt Analityk Finansowy · Dzień 3",
     size=8, color=SLATE, italic=True, align="center")

_iR = wb.sheetnames.index("Rankingi")
wb.move_sheet("Rankingi", 2 - _iR)

# ===========================================================================
# WYKRESY (Dzień 4)
# ===========================================================================
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.label import DataLabelList

PALETA_KOSZTY = [NAVY, TEAL, SLATE, "B5C0CC"]  # navy, teal, slate, jasny

# 1) Analiza firmy — pierścieniowy: struktura kosztów wybranej firmy (DYNAMICZNY)
donut = DoughnutChart()
donut.title = "Struktura kosztów (śr. miesięcznie)"
donut.height = 7.6
donut.width = 9.8
donut.add_data(Reference(wsP, min_col=7, min_row=1, max_row=4), titles_from_data=False)  # G1:G4
donut.set_categories(Reference(wsP, min_col=6, min_row=1, max_row=4))                     # F1:F4
donut.holeSize = 52
for i, kolor in enumerate(PALETA_KOSZTY):
    dp = DataPoint(idx=i)
    dp.graphicalProperties = GraphicalProperties(solidFill=kolor)
    donut.series[0].data_points.append(dp)
donut.dataLabels = DataLabelList()
donut.dataLabels.showPercent = True
donut.dataLabels.showVal = False
donut.dataLabels.showCatName = False
donut.dataLabels.showSerName = False
donut.dataLabels.showLegendKey = False
donut.legend.position = "b"
wsA.add_chart(donut, "L11")

# 2) Analiza firmy — słupki: zysk/strata miesiąc po miesiącu
barZ = BarChart()
barZ.type = "col"
barZ.title = "Zysk / strata miesiąc po miesiącu"
barZ.height = 7.6
barZ.width = 18
barZ.legend = None
barZ.add_data(Reference(wsA, min_col=9, min_row=12, max_row=30), titles_from_data=True)  # I12:I30
barZ.set_categories(Reference(wsA, min_col=2, min_row=13, max_row=30))                    # B13:B30
barZ.y_axis.numFmt = '#,##0'
barZ.series[0].graphicalProperties = GraphicalProperties(solidFill=TEAL)
wsA.add_chart(barZ, "L27")

# 3) Rankingi — słupki poziome: średnia marża wg branży
barB = BarChart()
barB.type = "bar"
barB.title = "Średnia marża wg branży (%)"
barB.height = 8.6
barB.width = 12
barB.legend = None
barB.add_data(Reference(wsR, min_col=6, min_row=32, max_row=42), titles_from_data=True)  # F32:F42
barB.set_categories(Reference(wsR, min_col=3, min_row=33, max_row=42))                    # C33:C42
barB.series[0].graphicalProperties = GraphicalProperties(solidFill=NAVY)
wsR.add_chart(barB, "I31")

# 4) Rankingi — słupki poziome: TOP 10 firm wg marży netto
barT = BarChart()
barT.type = "bar"
barT.title = "TOP 10 firm — marża netto (%)"
barT.height = 8.6
barT.width = 12
barT.legend = None
barT.add_data(Reference(wsR, min_col=7, min_row=6, max_row=16), titles_from_data=True)   # G6:G16
barT.set_categories(Reference(wsR, min_col=3, min_row=7, max_row=16))                     # C7:C16
barT.series[0].graphicalProperties = GraphicalProperties(solidFill=TEAL)
wsR.add_chart(barT, "I5")

out = BASE / "Analityk_Finansowy.xlsx"
wb.save(out)
print("Zapisano:", out)

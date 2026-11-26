"""Build the Excel sales-reporting workbook from the Superstore source file.

Pipeline:
  1. openpyxl  -> data sheets (values + calculated columns as Excel formulas)
  2. LibreOffice (add_pivot.py) -> real pivot table on a `TCD` sheet
  3. openpyxl  -> formatting, Excel table, named ranges, analysis sheet,
                  interactive dashboard (drop-downs, KPIs, charts), home page
  4. recalc    -> LibreOffice computes every formula once so the file opens
                  with values everywhere (Excel recalculates on open anyway).

Every number in the analysis and dashboard sheets is an Excel formula
(SUMIFS, COUNTIFS, AVERAGEIFS, INDEX/MATCH, LARGE/SMALL, RANK, IFERROR...),
so the workbook stays live if the data changes.

Usage: python scripts/build_workbook.py
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "data" / "raw" / "superstore_source.xlsx"
OUTPUT = ROOT / "Superstore_Reporting.xlsx"

# --------------------------------------------------------------------------- style
FONT = "Arial"
NAVY, BLUE, GREY, LIGHT = "1F2933", "2563EB", "7B8794", "F3F4F6"
F_BASE = Font(name=FONT, size=10, color=NAVY)
F_BOLD = Font(name=FONT, size=10, bold=True, color=NAVY)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=18, bold=True, color=NAVY)
F_SUB = Font(name=FONT, size=10, italic=True, color=GREY)
F_SECTION = Font(name=FONT, size=12, bold=True, color=BLUE)
F_INPUT = Font(name=FONT, size=10, bold=True, color="0000FF")   # blue = hard-coded input
F_KPI = Font(name=FONT, size=16, bold=True, color=NAVY)
F_HELPER = Font(name=FONT, size=8, color="9AA5B1")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")              # yellow = cell to fill in
FILL_CARD = PatternFill("solid", fgColor=LIGHT)
FILL_TOTAL = PatternFill("solid", fgColor="E4E7EB")
THIN = Side(style="thin", color="CBD2D9")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = '#,##0 "$";-#,##0 "$";"-"'
FMT_PCT = '0.0%;-0.0%;"-"'
FMT_INT = '#,##0;-#,##0;"-"'
FMT_DATE = "dd/mm/yyyy"
FMT_DAYS = '0.0" j";-0.0" j";"-"'

GREEN_FONT = Font(name=FONT, size=10, bold=True, color="16A34A")
RED_FONT = Font(name=FONT, size=10, bold=True, color="DC2626")

COLUMNS = [  # source column -> French header
    ("Row ID", "N° ligne"), ("Order ID", "N° commande"), ("Order Date", "Date commande"),
    ("Ship Date", "Date expédition"), ("Ship Mode", "Mode expédition"), ("Customer ID", "ID client"),
    ("Customer Name", "Client"), ("Segment", "Segment"), ("Country", "Pays"), ("City", "Ville"),
    ("State", "État"), ("Postal Code", "Code postal"), ("Region", "Région"), ("Product ID", "ID produit"),
    ("Category", "Catégorie"), ("Sub-Category", "Sous-catégorie"), ("Product Name", "Produit"),
    ("Sales", "CA"), ("Quantity", "Quantité"), ("Discount", "Remise"), ("Profit", "Profit"),
]
# Calculated columns (V..AD), written as Excel formulas. {r} = row, {p} = previous row.
CALCULATED = [
    ("Année", "=YEAR(C{r})", "0"),
    ("Mois", "=MONTH(C{r})", "0"),
    ("Délai expédition (j)", "=D{r}-C{r}", "0"),
    ("Marge", "=IF(R{r}=0,0,U{r}/R{r})", FMT_PCT),
    ("Tranche remise", '=IF(T{r}=0,"0 %",IF(T{r}<=0.2,"1-20 %",IF(T{r}<=0.4,"21-40 %","41 % et +")))', None),
    ("Retournée", '=IF(COUNTIF(Retours!$B$2:$B$300,B{r})>0,"Oui","Non")', None),
    ("Responsable", "=INDEX(Responsables!$A$2:$A$5,MATCH(M{r},Responsables!$B$2:$B$5,0))", None),
    # Data is sorted by order then category: these flags count distinct orders.
    ("Nouvelle commande", "=IF(B{r}<>B{p},1,0)", "0"),
    ("Nouvelle commande × catégorie", "=IF(OR(B{r}<>B{p},O{r}<>O{p}),1,0)", "0"),
]
REGIONS = ["Central", "East", "South", "West"]
CATEGORIES = ["Furniture", "Office Supplies", "Technology"]
YEARS = [2014, 2015, 2016, 2017]
TRANCHES = ["0 %", "1-20 %", "21-40 %", "41 % et +"]
MONTHS_FR = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]


def style_header(ws, row, col_from, col_to):
    for c in range(col_from, col_to + 1):
        cell = ws.cell(row, c)
        cell.font, cell.fill, cell.alignment, cell.border = F_HEAD, FILL_HEAD, CENTER, BOX


def put(ws, ref, value, font=F_BASE, fmt=None, fill=None, align=None, border=True):
    cell = ws[ref]
    cell.value = value
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = BOX
    return cell


# --------------------------------------------------------------------------- step 1
def build_data_workbook(path: Path) -> int:
    orders = pd.read_excel(SOURCE, sheet_name="Orders")
    returns = pd.read_excel(SOURCE, sheet_name="Returns")
    people = pd.read_excel(SOURCE, sheet_name="People")
    orders = orders.sort_values(["Order ID", "Category", "Row ID"]).reset_index(drop=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Données"
    ws.append([fr for _, fr in COLUMNS] + [name for name, _, _ in CALCULATED])
    for i, rec in enumerate(orders[[src for src, _ in COLUMNS]].itertuples(index=False), start=2):
        row = list(rec)
        row[2], row[3] = row[2].to_pydatetime(), row[3].to_pydatetime()
        row += [f.format(r=i, p=i - 1) for _, f, _ in CALCULATED]
        ws.append(row)

    rt = wb.create_sheet("Retours")
    rt.append(["Retournée", "N° commande"])
    for rec in returns.itertuples(index=False):
        rt.append(["Oui" if rec.Returned == "Yes" else rec.Returned, rec._1])
    pp = wb.create_sheet("Responsables")
    pp.append(["Responsable", "Région"])
    for rec in people.itertuples(index=False):
        pp.append(list(rec))
    wb.save(path)
    return len(orders)


# --------------------------------------------------------------------------- step 3
def format_data_sheets(wb, n: int):
    last = n + 1
    ws = wb["Données"]
    ncol = len(COLUMNS) + len(CALCULATED)
    widths = [8, 16, 12, 12, 14, 10, 20, 12, 12, 16, 14, 10, 9, 16, 15, 14, 40, 11, 9, 8, 11,
              7, 6, 10, 8, 11, 10, 16, 10, 12]
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    for row in ws.iter_rows(min_row=2, max_row=last):
        for cell in row:
            cell.font = F_BASE
        row[2].number_format = row[3].number_format = FMT_DATE
        row[17].number_format = row[20].number_format = '#,##0.00 "$"'
        row[19].number_format = "0%"
        for k, (_, _, fmt) in enumerate(CALCULATED):
            if fmt:
                row[len(COLUMNS) + k].number_format = fmt
    for c in range(1, ncol + 1):
        cell = ws.cell(1, c)
        cell.font, cell.alignment = F_HEAD, CENTER
        # calculated columns get a distinct header colour
        cell.fill = PatternFill("solid", fgColor=BLUE) if c > len(COLUMNS) else FILL_HEAD
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "C2"
    table = Table(displayName="tblVentes", ref=f"A1:{get_column_letter(ncol)}{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(table)
    ws.print_area = "A1:AD40"   # avoid printing 10 000 rows by accident

    for name, width in (("Retours", (11, 18)), ("Responsables", (20, 12))):
        s = wb[name]
        for c, w in enumerate(width, start=1):
            s.column_dimensions[get_column_letter(c)].width = w
        style_header(s, 1, 1, 2)
        for row in s.iter_rows(min_row=2):
            for cell in row:
                cell.font = F_BASE
        s.freeze_panes = "A2"
        s.print_area = f"A1:B{min(s.max_row, 40)}"

    # Named ranges: formulas read like sentences, e.g. =SUMIFS(d_CA, d_Annee, 2017)
    named = {"d_Commande": "B", "d_Segment": "H", "d_Region": "M", "d_Categorie": "O", "d_SousCat": "P",
             "d_CA": "R", "d_Remise": "T", "d_Profit": "U", "d_Annee": "V", "d_Mois": "W", "d_Delai": "X",
             "d_Tranche": "Z", "d_Retour": "AA", "d_NewOrder": "AC", "d_NewOrderCat": "AD"}
    for name, col in named.items():
        wb.defined_names[name] = DefinedName(name, attr_text=f"'Données'!${col}$2:${col}${last}")


def build_assumptions(wb):
    ws = wb.create_sheet("Hypothèses")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 48
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 70
    put(ws, "B2", "Hypothèses", F_TITLE, border=False)
    put(ws, "B3", "Cellules jaunes = valeurs à saisir. Toutes les analyses se mettent à jour automatiquement.",
        F_SUB, border=False)
    put(ws, "B5", "Objectif de croissance du CA 2017 vs 2016", F_SECTION, border=False)
    for c, h in zip("BCD", ["Région", "Objectif", "Commentaire"]):
        put(ws, f"{c}6", h)
    style_header(ws, 6, 2, 4)
    targets = {"Central": 0.10, "East": 0.15, "South": 0.10, "West": 0.15}
    for i, region in enumerate(REGIONS, start=7):
        put(ws, f"B{i}", region)
        put(ws, f"C{i}", targets[region], F_INPUT, FMT_PCT, FILL_INPUT)
        put(ws, f"D{i}", "Hypothèse de démonstration : à remplacer par l'objectif budgétaire réel", F_SUB)
    put(ws, "B13", "Seuil de remise à surveiller", F_SECTION, border=False)
    put(ws, "B14", "Remise au-delà de laquelle une ligne est jugée risquée")
    put(ws, "C14", 0.2, F_INPUT, "0%", FILL_INPUT)
    put(ws, "D14", "Hypothèse : au-delà de 20 %, la marge moyenne devient négative (voir Analyse, section 4)", F_SUB)
    wb.defined_names["h_SeuilRemise"] = DefinedName("h_SeuilRemise", attr_text="'Hypothèses'!$C$14")


def build_analysis(wb):
    ws = wb.create_sheet("Analyse")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 26
    for c in "CDEFGHI":
        ws.column_dimensions[c].width = 15
    put(ws, "B2", "Analyse des ventes 2014-2017", F_TITLE, border=False)
    put(ws, "B3", "Tous les chiffres sont des formules (SOMME.SI.ENS, NB.SI.ENS, INDEX/EQUIV, RANG…) "
                  "sur la table tblVentes.", F_SUB, border=False)

    # 1. Sales by region x year
    put(ws, "B5", "1. Chiffre d'affaires par région et par année", F_SECTION, border=False)
    headers = ["Région"] + [str(y) for y in YEARS] + ["Croissance 2017", "TCAM 2014-2017"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}6", h)
    style_header(ws, 6, 2, 2 + len(headers) - 1)
    for i, region in enumerate(REGIONS, start=7):
        put(ws, f"B{i}", region)
        for k, y in enumerate(YEARS):
            put(ws, f"{get_column_letter(3 + k)}{i}", f'=SUMIFS(d_CA,d_Region,$B{i},d_Annee,{y})', fmt=FMT_USD)
        put(ws, f"G{i}", f"=IF(E{i}=0,0,F{i}/E{i}-1)", fmt=FMT_PCT)
        put(ws, f"H{i}", f"=IF(C{i}<=0,0,(F{i}/C{i})^(1/3)-1)", fmt=FMT_PCT)
    put(ws, "B11", "Total", F_BOLD, fill=FILL_TOTAL)
    for c in "CDEF":
        put(ws, f"{c}11", f"=SUM({c}7:{c}10)", F_BOLD, FMT_USD, FILL_TOTAL)
    put(ws, "G11", "=IF(E11=0,0,F11/E11-1)", F_BOLD, FMT_PCT, FILL_TOTAL)
    put(ws, "H11", "=IF(C11<=0,0,(F11/C11)^(1/3)-1)", F_BOLD, FMT_PCT, FILL_TOTAL)

    # 2. Profit and margin by region x year
    put(ws, "B13", "2. Profit et marge par région", F_SECTION, border=False)
    headers = ["Région"] + [str(y) for y in YEARS] + ["Marge 2017", "Marge 2014-2017"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}14", h)
    style_header(ws, 14, 2, 8)
    for i, region in enumerate(REGIONS, start=15):
        put(ws, f"B{i}", region)
        for k, y in enumerate(YEARS):
            put(ws, f"{get_column_letter(3 + k)}{i}", f'=SUMIFS(d_Profit,d_Region,$B{i},d_Annee,{y})', fmt=FMT_USD)
        put(ws, f"G{i}", f"=IF(F{i - 8}=0,0,F{i}/F{i - 8})", fmt=FMT_PCT)
        put(ws, f"H{i}", f"=IF(SUM(C{i - 8}:F{i - 8})=0,0,SUM(C{i}:F{i})/SUM(C{i - 8}:F{i - 8}))", fmt=FMT_PCT)
    put(ws, "B19", "Total", F_BOLD, fill=FILL_TOTAL)
    for c in "CDEF":
        put(ws, f"{c}19", f"=SUM({c}15:{c}18)", F_BOLD, FMT_USD, FILL_TOTAL)
    put(ws, "G19", "=IF(F11=0,0,F19/F11)", F_BOLD, FMT_PCT, FILL_TOTAL)
    put(ws, "H19", "=IF(SUM(C11:F11)=0,0,SUM(C19:F19)/SUM(C11:F11))", F_BOLD, FMT_PCT, FILL_TOTAL)
    ws.conditional_formatting.add("G15:H18", ColorScaleRule(start_type="min", start_color="F8696B",
                                                            mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                            end_type="max", end_color="63BE7B"))

    # 3. Target vs actual 2017
    put(ws, "B21", "3. Objectifs 2017 : réalisé vs objectif", F_SECTION, border=False)
    headers = ["Région", "CA 2016", "Objectif croissance", "Objectif 2017", "Réalisé 2017", "Écart", "% d'atteinte"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}22", h)
    style_header(ws, 22, 2, 8)
    for i, region in enumerate(REGIONS, start=23):
        src = i - 16  # matching row in section 1
        put(ws, f"B{i}", region)
        put(ws, f"C{i}", f"=E{src}", fmt=FMT_USD)
        put(ws, f"D{i}", f"=INDEX('Hypothèses'!$C$7:$C$10,MATCH(B{i},'Hypothèses'!$B$7:$B$10,0))",
            Font(name=FONT, size=10, color="008000"), FMT_PCT)   # green = link to another sheet
        put(ws, f"E{i}", f"=C{i}*(1+D{i})", fmt=FMT_USD)
        put(ws, f"F{i}", f"=F{src}", fmt=FMT_USD)
        put(ws, f"G{i}", f"=F{i}-E{i}", fmt=FMT_USD)
        put(ws, f"H{i}", f"=IF(E{i}=0,0,F{i}/E{i})", fmt=FMT_PCT)
    put(ws, "B27", "Total", F_BOLD, fill=FILL_TOTAL)
    for c in "CEFG":
        put(ws, f"{c}27", f"=SUM({c}23:{c}26)", F_BOLD, FMT_USD, FILL_TOTAL)
    put(ws, "D27", "=IF(C27=0,0,E27/C27-1)", F_BOLD, FMT_PCT, FILL_TOTAL)
    put(ws, "H27", "=IF(E27=0,0,F27/E27)", F_BOLD, FMT_PCT, FILL_TOTAL)
    ws.conditional_formatting.add("H23:H27", CellIsRule(operator="greaterThanOrEqual", formula=["1"], font=GREEN_FONT))
    ws.conditional_formatting.add("H23:H27", CellIsRule(operator="lessThan", formula=["1"], font=RED_FONT))
    ws.conditional_formatting.add("G23:G27", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))

    # 4. Discount impact
    put(ws, "B29", "4. Impact de la remise sur la rentabilité", F_SECTION, border=False)
    headers = ["Tranche de remise", "Lignes", "CA", "Profit", "Marge", "Part du CA"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}30", h)
    style_header(ws, 30, 2, 7)
    for i, t in enumerate(TRANCHES, start=31):
        put(ws, f"B{i}", t)
        put(ws, f"C{i}", f'=COUNTIFS(d_Tranche,B{i})', fmt=FMT_INT)
        put(ws, f"D{i}", f'=SUMIFS(d_CA,d_Tranche,B{i})', fmt=FMT_USD)
        put(ws, f"E{i}", f'=SUMIFS(d_Profit,d_Tranche,B{i})', fmt=FMT_USD)
        put(ws, f"F{i}", f"=IF(D{i}=0,0,E{i}/D{i})", fmt=FMT_PCT)
        put(ws, f"G{i}", f"=IF($D$35=0,0,D{i}/$D$35)", fmt=FMT_PCT)
    put(ws, "B35", "Total", F_BOLD, fill=FILL_TOTAL)
    for c, f in (("C", FMT_INT), ("D", FMT_USD), ("E", FMT_USD)):
        put(ws, f"{c}35", f"=SUM({c}31:{c}34)", F_BOLD, f, FILL_TOTAL)
    put(ws, "F35", "=IF(D35=0,0,E35/D35)", F_BOLD, FMT_PCT, FILL_TOTAL)
    put(ws, "G35", "=SUM(G31:G34)", F_BOLD, FMT_PCT, FILL_TOTAL)
    ws.conditional_formatting.add("E31:F34", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
    put(ws, "B36", "Remise > seuil (Hypothèses)", F_BOLD, border=False)
    put(ws, "C36", '=COUNTIFS(d_Remise,">"&h_SeuilRemise)', F_BOLD, FMT_INT, border=False)
    put(ws, "D36", '=SUMIFS(d_CA,d_Remise,">"&h_SeuilRemise)', F_BOLD, FMT_USD, border=False)
    put(ws, "E36", '=SUMIFS(d_Profit,d_Remise,">"&h_SeuilRemise)', F_BOLD, FMT_USD, border=False)
    put(ws, "F36", "=IF(D36=0,0,E36/D36)", F_BOLD, FMT_PCT, border=False)
    ws.conditional_formatting.add("E36:F36", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))

    # 5. Sub-categories
    put(ws, "B38", "5. Rentabilité par sous-catégorie (2014-2017)", F_SECTION, border=False)
    headers = ["Sous-catégorie", "Catégorie", "CA", "Profit", "Marge", "Rang profit"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}39", h)
    style_header(ws, 39, 2, 7)
    subcats = sorted(pd.read_excel(SOURCE, sheet_name="Orders")["Sub-Category"].unique())
    first, last = 40, 40 + len(subcats) - 1
    for i, sc in enumerate(subcats, start=first):
        put(ws, f"B{i}", sc)
        put(ws, f"C{i}", f"=INDEX(d_Categorie,MATCH(B{i},d_SousCat,0))")
        put(ws, f"D{i}", f"=SUMIFS(d_CA,d_SousCat,B{i})", fmt=FMT_USD)
        put(ws, f"E{i}", f"=SUMIFS(d_Profit,d_SousCat,B{i})", fmt=FMT_USD)
        put(ws, f"F{i}", f"=IF(D{i}=0,0,E{i}/D{i})", fmt=FMT_PCT)
        put(ws, f"G{i}", f"=RANK(E{i},$E${first}:$E${last},0)", fmt="0", align=Alignment(horizontal="center"))
    ws.conditional_formatting.add(f"E{first}:F{last}", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
    ws.conditional_formatting.add(f"F{first}:F{last}", ColorScaleRule(start_type="min", start_color="F8696B",
                                                                      mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                                      end_type="max", end_color="63BE7B"))

    # 6. Returns by region
    r0 = last + 3
    put(ws, f"B{r0}", "6. Taux de retour par région", F_SECTION, border=False)
    headers = ["Région", "Commandes", "Commandes retournées", "Taux de retour", "Responsable"]
    for k, h in enumerate(headers):
        put(ws, f"{get_column_letter(2 + k)}{r0 + 1}", h)
    style_header(ws, r0 + 1, 2, 6)
    for i, region in enumerate(REGIONS, start=r0 + 2):
        put(ws, f"B{i}", region)
        put(ws, f"C{i}", f"=SUMIFS(d_NewOrder,d_Region,B{i})", fmt=FMT_INT)
        put(ws, f"D{i}", f'=SUMIFS(d_NewOrder,d_Region,B{i},d_Retour,"Oui")', fmt=FMT_INT)
        put(ws, f"E{i}", f"=IF(C{i}=0,0,D{i}/C{i})", fmt=FMT_PCT)
        put(ws, f"F{i}", f"=INDEX(Responsables!$A$2:$A$5,MATCH(B{i},Responsables!$B$2:$B$5,0))")
    t = r0 + 6
    put(ws, f"B{t}", "Total", F_BOLD, fill=FILL_TOTAL)
    put(ws, f"C{t}", f"=SUM(C{r0 + 2}:C{t - 1})", F_BOLD, FMT_INT, FILL_TOTAL)
    put(ws, f"D{t}", f"=SUM(D{r0 + 2}:D{t - 1})", F_BOLD, FMT_INT, FILL_TOTAL)
    put(ws, f"E{t}", f"=IF(C{t}=0,0,D{t}/C{t})", F_BOLD, FMT_PCT, FILL_TOTAL)
    put(ws, f"F{t}", "", F_BOLD, fill=FILL_TOTAL)
    ws.freeze_panes = "A4"
    return subcats


def build_dashboard(wb, subcats):
    ws = wb.create_sheet("Tableau de bord")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for c, w in zip("BCDEFGHI", [17, 15, 15, 15, 15, 15, 15, 15]):
        ws.column_dimensions[c].width = w
    put(ws, "B1", "Tableau de bord des ventes", F_TITLE, border=False)
    put(ws, "B2", "Choisissez l'année, la région et la catégorie dans les cellules jaunes : "
                  "tout le tableau de bord se recalcule.", F_SUB, border=False)

    # Selectors
    for r, (label, default) in enumerate([("Année", 2017), ("Région", "Toutes"), ("Catégorie", "Toutes")], start=4):
        put(ws, f"B{r}", label, F_BOLD)
        put(ws, f"C{r}", default, F_INPUT, fill=FILL_INPUT, align=Alignment(horizontal="center"))
    dv_year = DataValidation(type="list", formula1='"2014,2015,2016,2017"', allow_blank=False)
    dv_region = DataValidation(type="list", formula1='"Toutes,' + ",".join(REGIONS) + '"', allow_blank=False)
    dv_cat = DataValidation(type="list", formula1='"Toutes,' + ",".join(CATEGORIES) + '"', allow_blank=False)
    for dv, ref in ((dv_year, "C4"), (dv_region, "C5"), (dv_cat, "C6")):
        dv.error, dv.errorTitle = "Choisissez une valeur dans la liste.", "Valeur invalide"
        dv.showErrorMessage = True
        ws.add_data_validation(dv)
        dv.add(ref)

    # Helper cells (criteria): "*" matches every value in SUMIFS
    put(ws, "E4", "Critères (calculés) :", F_HELPER, border=False)
    put(ws, "F4", "=C4-1", F_HELPER, "0", border=False)
    put(ws, "F5", '=IF(C5="Toutes","*",C5)', F_HELPER, border=False)
    put(ws, "F6", '=IF(C6="Toutes","*",C6)', F_HELPER, border=False)
    put(ws, "G4", "← année N-1", F_HELPER, border=False)
    put(ws, "G5", "← critère région", F_HELPER, border=False)
    put(ws, "G6", "← critère catégorie", F_HELPER, border=False)

    def flt(year_ref):
        return f"d_Annee,{year_ref},d_Region,$F$5,d_Categorie,$F$6"

    kpis = [
        # label, formula template ({y} = year cell, {ca}/{pr}/{co} = KPI cells), format, higher_is_better
        ("Chiffre d'affaires", "=SUMIFS(d_CA," + flt("{y}") + ")", FMT_USD, True),
        ("Profit", "=SUMIFS(d_Profit," + flt("{y}") + ")", FMT_USD, True),
        ("Marge", "=IF({ca}=0,0,{pr}/{ca})", FMT_PCT, True),
        # Distinct orders: one flag per order (or per order x category when a category is selected)
        ("Commandes", '=IF($C$6="Toutes",SUMIFS(d_NewOrder,' + flt("{y}") + "),SUMIFS(d_NewOrderCat,"
                      + flt("{y}") + "))", FMT_INT, True),
        ("Panier moyen", "=IF({co}=0,0,{ca}/{co})", FMT_USD, True),
        ("Taux de retour", '=IF({co}=0,0,IF($C$6="Toutes",SUMIFS(d_NewOrder,' + flt("{y}")
                           + ',d_Retour,"Oui"),SUMIFS(d_NewOrderCat,' + flt("{y}") + ',d_Retour,"Oui"))/{co})',
         FMT_PCT, False),
        ("Délai moyen d'expédition", "=IFERROR(AVERAGEIFS(d_Delai," + flt("{y}") + "),0)", FMT_DAYS, False),
    ]
    cols = "BCDEFGH"
    put(ws, "B8", "Indicateurs clés", F_SECTION, border=False)
    for k, (label, formula, fmt, up) in enumerate(kpis):
        c = cols[k]
        refs_n = dict(y="$C$4", ca="$B$11", pr="$C$11", co="$E$11")
        refs_p = dict(y="$F$4", ca="$B$12", pr="$C$12", co="$E$12")
        put(ws, f"{c}10", label, F_BOLD, fill=FILL_CARD, align=CENTER)
        put(ws, f"{c}11", formula.format(**refs_n), F_KPI, fmt, FILL_CARD, CENTER)
        put(ws, f"{c}12", formula.format(**refs_p), Font(name=FONT, size=9, color=GREY), fmt, FILL_CARD,
            Alignment(horizontal="center"))
        put(ws, f"{c}13", f'=IF({c}12=0,"",{c}11/{c}12-1)', F_BOLD, '"vs N-1 : "+0.0%;"vs N-1 : "-0.0%;"vs N-1 : 0 %"',
            FILL_CARD, Alignment(horizontal="center"))
        good, bad = (">0", "<0") if up else ("<0", ">0")
        ws.conditional_formatting.add(f"{c}13", FormulaRule(formula=[f'AND({c}13<>"",{c}13{good})'], font=GREEN_FONT))
        ws.conditional_formatting.add(f"{c}13", FormulaRule(formula=[f'AND({c}13<>"",{c}13{bad})'], font=RED_FONT))
    put(ws, "I11", "← année N", F_HELPER, border=False)
    put(ws, "I12", "← année N-1", F_HELPER, border=False)
    ws.row_dimensions[10].height = 28
    ws.row_dimensions[11].height = 30

    # Monthly table + line chart
    put(ws, "B15", "Évolution mensuelle du CA", F_SECTION, border=False)
    for k, h in enumerate(["Mois", "CA N", "CA N-1", "Profit N"]):
        put(ws, f"{get_column_letter(2 + k)}16", h)
    style_header(ws, 16, 2, 5)
    for m in range(1, 13):
        r = 16 + m
        put(ws, f"A{r}", m, F_HELPER, border=False)
        put(ws, f"B{r}", MONTHS_FR[m - 1])
        put(ws, f"C{r}", f"=SUMIFS(d_CA,{flt('$C$4')},d_Mois,$A{r})", fmt=FMT_USD)
        put(ws, f"D{r}", f"=SUMIFS(d_CA,{flt('$F$4')},d_Mois,$A{r})", fmt=FMT_USD)
        put(ws, f"E{r}", f"=SUMIFS(d_Profit,{flt('$C$4')},d_Mois,$A{r})", fmt=FMT_USD)
    ws.conditional_formatting.add("E17:E28", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
    line = LineChart()
    line.title = "CA mensuel : année N vs N-1"
    line.height, line.width = 7.5, 15.5
    line.add_data(Reference(ws, min_col=3, max_col=4, min_row=16, max_row=28), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=2, min_row=17, max_row=28))
    line.series[0].graphicalProperties.line.solidFill = BLUE
    line.series[0].graphicalProperties.line.width = 28000
    line.series[1].graphicalProperties.line.solidFill = "9AA5B1"
    line.series[1].graphicalProperties.line.dashStyle = "dash"
    for series in line.series:
        series.smooth = False
    line.y_axis.numFmt = '#,##0'
    line.y_axis.majorGridlines = None
    _clean_chart(line)
    ws.add_chart(line, "F15")

    # Category table + bar chart (ignores the category selector)
    put(ws, "B31", "Par catégorie (année et région sélectionnées)", F_SECTION, border=False)
    for k, h in enumerate(["Catégorie", "CA", "Profit", "Marge"]):
        put(ws, f"{get_column_letter(2 + k)}32", h)
    style_header(ws, 32, 2, 5)
    for i, cat in enumerate(CATEGORIES, start=33):
        put(ws, f"B{i}", cat)
        put(ws, f"C{i}", f"=SUMIFS(d_CA,d_Annee,$C$4,d_Region,$F$5,d_Categorie,$B{i})", fmt=FMT_USD)
        put(ws, f"D{i}", f"=SUMIFS(d_Profit,d_Annee,$C$4,d_Region,$F$5,d_Categorie,$B{i})", fmt=FMT_USD)
        put(ws, f"E{i}", f"=IF(C{i}=0,0,D{i}/C{i})", fmt=FMT_PCT)
    ws.conditional_formatting.add("D33:E35", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
    bar = BarChart()
    bar.type = "bar"
    bar.title = "CA et profit par catégorie"
    bar.height, bar.width = 6.5, 15.5
    bar.add_data(Reference(ws, min_col=3, max_col=4, min_row=32, max_row=35), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=2, min_row=33, max_row=35))
    bar.series[0].graphicalProperties.solidFill = BLUE
    bar.series[1].graphicalProperties.solidFill = "16A34A"
    bar.x_axis.numFmt = "#,##0"
    bar.y_axis.numFmt = "#,##0"
    bar.y_axis.majorGridlines = None
    _clean_chart(bar)
    ws.add_chart(bar, "F31")

    # Top / flop sub-categories by profit, via LARGE/SMALL + INDEX/MATCH on a helper table
    h0 = 50   # helper table rows h0+1 .. h0+n (columns L:O)
    put(ws, f"L{h0}", "Table de calcul (sous-catégories dans la sélection)", F_HELPER, border=False)
    for k, h in enumerate(["Sous-catégorie", "CA", "Profit", "Clé top", "Clé flop"]):
        put(ws, f"{get_column_letter(12 + k)}{h0 + 1}", h, F_HELPER, border=False)
    n = len(subcats)
    for i, sc in enumerate(subcats, start=h0 + 2):
        put(ws, f"L{i}", sc, F_HELPER, border=False)
        put(ws, f"M{i}", f"=SUMIFS(d_CA,{flt('$C$4')},d_SousCat,L{i})", F_HELPER, "0", border=False)
        put(ws, f"N{i}", f"=SUMIFS(d_Profit,{flt('$C$4')},d_SousCat,L{i})", F_HELPER, "0", border=False)
        # unique keys (tie-break on row number); sub-categories absent from the selection are pushed out
        put(ws, f"O{i}", f"=IF(M{i}=0,-1E+12,N{i}+ROW()/1E+6)", F_HELPER, "0", border=False)
        put(ws, f"P{i}", f"=IF(M{i}=0,1E+12,N{i}+ROW()/1E+6)", F_HELPER, "0", border=False)
    keys_top = f"$O${h0 + 2}:$O${h0 + 1 + n}"
    keys_flop = f"$P${h0 + 2}:$P${h0 + 1 + n}"
    names = f"$L${h0 + 2}:$L${h0 + 1 + n}"
    profits = f"$N${h0 + 2}:$N${h0 + 1 + n}"

    put(ws, "B38", "Top 5 sous-catégories", F_SECTION, border=False)
    put(ws, "D38", "Flop 5 sous-catégories", F_SECTION, border=False)
    for c0, title in (("B", "top"), ("D", "flop")):
        c1 = get_column_letter(ord(c0) - 64 + 1)
        put(ws, f"{c0}39", "Sous-catégorie")
        put(ws, f"{c1}39", "Profit")
        style_header(ws, 39, ord(c0) - 64, ord(c0) - 64 + 1)
        for k in range(1, 6):
            r = 39 + k
            if title == "top":
                key = f"LARGE({keys_top},{k})"
                name = f'=IF({key}<-1E+11,"",INDEX({names},MATCH({key},{keys_top},0)))'
                val = f'=IF({key}<-1E+11,"",INDEX({profits},MATCH({key},{keys_top},0)))'
            else:
                key = f"SMALL({keys_flop},{k})"
                name = f'=IF({key}>1E+11,"",INDEX({names},MATCH({key},{keys_flop},0)))'
                val = f'=IF({key}>1E+11,"",INDEX({profits},MATCH({key},{keys_flop},0)))'
            put(ws, f"{c0}{r}", name)
            put(ws, f"{c1}{r}", val, fmt=FMT_USD)
        ws.conditional_formatting.add(f"{c1}40:{c1}44", CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))

    ws.freeze_panes = "A7"
    ws.print_area = "B1:L45"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _clean_chart(chart):
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False


def build_home(wb):
    ws = wb.create_sheet("Accueil", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 112
    put(ws, "B2", "Reporting commercial Superstore 2014-2017", F_TITLE, border=False)
    put(ws, "B3", "Classeur 100 % formules, sans macro : tout se recalcule si les données changent.", F_SUB, border=False)
    put(ws, "B5", "Navigation", F_SECTION, border=False)
    pages = [
        ("Tableau de bord", "KPI interactifs (année, région, catégorie), évolution mensuelle, top/flop sous-catégories"),
        ("Analyse", "CA et marge par région, objectifs vs réalisé, impact des remises, sous-catégories, retours"),
        ("TCD", "Tableau croisé dynamique : CA et profit par région × année, filtres catégorie et segment"),
        ("Hypothèses", "Objectifs de croissance et seuil de remise (cellules à saisir)"),
        ("Données", "Table tblVentes : 9 994 lignes de commande et 9 colonnes calculées"),
        ("Retours", "Commandes retournées (296)"),
        ("Responsables", "Responsable commercial par région"),
    ]
    for i, (sheet, desc) in enumerate(pages, start=6):
        c = put(ws, f"B{i}", sheet, Font(name=FONT, size=10, color=BLUE, underline="single"))
        c.hyperlink = f"#'{sheet}'!A1"
        put(ws, f"C{i}", desc)
    put(ws, "B14", "Légende", F_SECTION, border=False)
    put(ws, "B15", "Cellule à saisir", F_INPUT, fill=FILL_INPUT)
    put(ws, "C15", "Fond jaune, texte bleu : valeur saisie (sélecteur, hypothèse)")
    put(ws, "B16", "Lien vers un autre onglet", Font(name=FONT, size=10, color="008000"))
    put(ws, "C16", "Texte vert : formule qui reprend une valeur d'un autre onglet")
    put(ws, "B17", "Formule", F_BASE)
    put(ws, "C17", "Texte noir : calcul")
    put(ws, "B19", "Fonctions Excel utilisées", F_SECTION, border=False)
    funcs = [
        ("Agrégation conditionnelle", "SOMME.SI.ENS, NB.SI.ENS, MOYENNE.SI.ENS, SOMMEPROD (SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT)"),
        ("Recherche", "INDEX + EQUIV (INDEX/MATCH), NB.SI pour les correspondances"),
        ("Classement", "GRANDE.VALEUR, PETITE.VALEUR, RANG (LARGE, SMALL, RANK)"),
        ("Logique et texte", "SI imbriqués, ET, OU, SIERREUR, ESTNUM, CHERCHE"),
        ("Dates", "ANNEE, MOIS, écarts de dates"),
        ("Outils", "Tableau structuré, plages nommées, TCD, validation de données (listes déroulantes), "
                   "mise en forme conditionnelle, graphiques, liens hypertexte, volets figés"),
    ]
    for i, (k, v) in enumerate(funcs, start=20):
        put(ws, f"B{i}", k, F_BOLD)
        put(ws, f"C{i}", v)
    put(ws, "B27", "Source des données", F_SECTION, border=False)
    put(ws, "B28", "Sample Superstore (Tableau)", F_BOLD)
    put(ws, "C28", "Jeu de données d'exemple fictif d'un distributeur américain (fournitures, mobilier, high-tech), "
                   "montants en dollars US.")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        step_a, step_b = Path(tmp) / "a.xlsx", Path(tmp) / "b.xlsx"
        n = build_data_workbook(step_a)
        print(f"1/4 data sheets: {n} rows")
        subprocess.run([sys.executable, str(ROOT / "scripts" / "add_pivot.py"), str(step_a), str(step_b)], check=True)
        print("2/4 pivot table added (LibreOffice)")
        wb = load_workbook(step_b)

    format_data_sheets(wb, n)
    build_assumptions(wb)
    subcats = build_analysis(wb)
    build_dashboard(wb, subcats)
    build_home(wb)

    tcd = wb["TCD"]
    tcd["A1"].font = F_SECTION
    tcd["A2"].font = F_SUB
    tcd.column_dimensions["A"].width = 22
    for c in "BCDEFGHIJ":
        tcd.column_dimensions[c].width = 15
    for pivot in tcd._pivots:
        pivot.cache.refreshOnLoad = True   # Excel rebuilds the pivot from the data on opening
        pivot.dataCaption, pivot.grandTotalCaption = "Valeurs", "Total général"
        for field in pivot.dataFields:
            field.name = field.name.replace("Sum - ", "Somme de ")
    labels = {"Sum - ": "Somme de ", "Total Result": "Total général", "Filter": "Filtre", "Data": "Valeurs"}
    for row in tcd.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                for en, fr in labels.items():
                    cell.value = cell.value.replace(en, fr)

    # Print setup: one page wide for the report sheets
    for name in ("Accueil", "Analyse", "TCD", "Hypothèses"):
        ws = wb[name]
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    wb["TCD"].page_setup.orientation = "landscape"

    order = ["Accueil", "Tableau de bord", "Analyse", "TCD", "Hypothèses", "Données", "Retours", "Responsables"]
    wb._sheets = [wb[s] for s in order]
    wb.active = 1
    for s in wb.worksheets:
        s.sheet_view.tabSelected = s.title == "Tableau de bord"
    wb["Tableau de bord"].sheet_properties.tabColor = BLUE
    wb["Accueil"].sheet_properties.tabColor = NAVY
    wb.save(OUTPUT)
    print(f"3/4 workbook saved: {OUTPUT.name}")


if __name__ == "__main__":
    main()

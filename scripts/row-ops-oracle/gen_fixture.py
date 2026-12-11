"""Plik testowy do wyroczni Excela: wstawianie/usuwanie wierszy i kolumn."""
import datetime
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table, TableStyleInfo

out = sys.argv[1]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Dane"
inne = wb.create_sheet("Inne")

ws.append(["Nr", "Nazwa", "Kwota", "Data", "Dwa", "Wzory", "Scal", "H", "I"])
for i in range(2, 13):
    ws.cell(i, 1, i - 1)
    ws.cell(i, 2, f"N{i}")
    ws.cell(i, 3, i * 10)
    ws.cell(i, 4, datetime.date(2024, 1, i))
# F: różne odwołania (E dopisze Excel jako formułę wspólną)
F = {
    2: "=SUM(C2:C12)", 3: "=SUM($C$2:$C$12)", 4: "=C5", 5: "=C$6+$C7", 6: "=SUM(C:C)",
    7: "=COUNTA(B5:B6)", 8: "=C13", 9: "=Inne!B2", 10: "=SUM(C2:C4)", 11: "=SUM(C5:C5)",
    12: "=C4+C12", 14: "=SUM(Kwoty)", 15: "=SUM(Tabela1[Ile])", 16: "=Tabela1[[#Totals],[Ile]]",
    17: "=INDEX(C:C,5)", 18: "=SUM(A1:I1)", 19: "=$D5", 20: "=SUM(B2:D12)",
}
for r, f in F.items():
    ws.cell(r, 6, f)
ws["G13"] = ArrayFormula("G13:G14", "=C2:C3*2")
# scalenia
ws.merge_cells("G4:G7")
ws.merge_cells("H2:I2")
ws.merge_cells("G10:H10")
ws.merge_cells("A20:B21")
# formatowanie warunkowe
red = PatternFill("solid", start_color="FFFFC7CE", end_color="FFFFC7CE")
ws.conditional_formatting.add("C2:C12", CellIsRule(operator="greaterThan", formula=["100"], fill=red))
ws.conditional_formatting.add("A2:D12", FormulaRule(formula=["$C2>200"], fill=red))
ws.conditional_formatting.add("G2:G3 H5:H8", FormulaRule(formula=["G1<>\"\""], fill=red))
ws.conditional_formatting.add("B5:B6", FormulaRule(formula=["LEN(B5)>2"], fill=red))
# listy wyboru
dv1 = DataValidation(type="list", formula1="Inne!$A$1:$A$3")
dv1.add("B2:B12")
dv2 = DataValidation(type="custom", formula1="D2>DATE(2020,1,1)")
dv2.add("D2:D12")
dv3 = DataValidation(type="whole", operator="between", formula1="1", formula2="$C$5")
dv3.add("A5:A6")
for dv in (dv1, dv2, dv3):
    ws.add_data_validation(dv)
# tabela K1:M13 (wiersz sumy 13)
ws["K1"], ws["L1"], ws["M1"] = "Kto", "Ile", "Razy"
for r in range(2, 13):
    ws.cell(r, 11, f"K{r}")
    ws.cell(r, 12, r)
    ws.cell(r, 13, f"=Tabela1[[#This Row],[Ile]]*2")
ws["K13"] = "Suma"
ws["L13"] = "=SUBTOTAL(109,Tabela1[Ile])"
t = Table(displayName="Tabela1", ref="K1:M13", totalsRowCount=1)
t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
from openpyxl.worksheet.filters import AutoFilter
t.autoFilter = AutoFilter(ref="K1:M12")
t._initialise_columns()
t.tableColumns[0].totalsRowLabel = "Suma"
t.tableColumns[1].totalsRowFunction = "sum"
for tc, nm in zip(t.tableColumns, ["Kto", "Ile", "Razy"]):
    tc.name = nm
ws.add_table(t)
# autofiltr arkusza
ws.auto_filter.ref = "A1:F12"
# hiperłącza i notatki
ws["B3"].hyperlink = "https://example.com/"
ws["B8"].hyperlink = "#Inne!A1"
ws["C3"].comment = Comment("notatka C3", "t")
ws["C8"].comment = Comment("notatka C8", "t")
# nazwy
wb.defined_names["Kwoty"] = DefinedName("Kwoty", attr_text="Dane!$C$2:$C$12")
wb.defined_names["Jedna"] = DefinedName("Jedna", attr_text="Dane!$C$8")
wb.defined_names["Wiersze"] = DefinedName("Wiersze", attr_text="Dane!$5:$6")
ws.print_area = "A1:F12"
ws.defined_names["Lokalna"] = DefinedName("Lokalna", attr_text="Dane!$B$5")
# wysokości, ukrycie, szerokości
ws.row_dimensions[7].height = 30
ws.row_dimensions[9].hidden = True
ws.column_dimensions["B"].width = 20
ws.column_dimensions["E"].hidden = True
ws.freeze_panes = "B2"
# inny arkusz
for i, v in enumerate(["tak", "nie", "może"], 1):
    inne.cell(i, 1, v)
G = {2: "=Dane!C8", 3: "=SUM(Dane!C2:C12)", 4: "=SUM(Dane!5:6)", 5: "=SUM(Dane!B:B)", 6: "=Dane!C5",
     7: "='Dane'!F12", 8: "=SUM(Kwoty)", 9: "=Dane!C5:C6", 10: "=SUM(Dane!C4:C5)", 11: "=Dane!$C$12"}
for r, f in G.items():
    inne.cell(r, 2, f)
wb.save(out)
print("ok", out)

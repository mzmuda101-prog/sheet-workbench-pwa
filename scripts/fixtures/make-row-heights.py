"""Generuje scripts/fixtures/row-heights.xlsx (test row-height-fixed-playwright.js).

Arkusz „Stałe”: 260 wierszy (nowy silnik przejmuje od 200), każdy z ht=14.25 customHeight=1 jak w
„Obiegu terenów”. Kolumna B wąska z datą i stylem „Zawijaj tekst”, kolumna C wąska z „Zawijaj tekst”
i co 5. wiersz długim opisem. Excel rysuje wszystkie wiersze równo (data się nie łamie, tekst ucina).
Arkusz „Auto”: wiersze bez własnej wysokości — długi zawijany tekst wiersz podnosi (autodopasowanie).
Arkusz „Hash”: za wąska data / procent → ### jak w Excelu; mieszcząca się data, tekst i liczba w formacie
Ogólny — bez ###.
Uruchom: .venv/bin/python scripts/fixtures/make-row-heights.py
"""
import datetime
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "row-heights.xlsx")
WRAP = Alignment(wrap_text=True)
wb = Workbook()
ws = wb.active
ws.title = "Stałe"
ws.append(["Nr", "od", "Uwagi", "Status"])
for i in range(1, 261):
    note = "bardzo długi opis do zawinięcia w kilku liniach" if i % 5 == 0 else "ok"
    ws.append([i, datetime.date(2026, 10, 1 + i % 28), note, "tak"])
    for col in ("B", "C"):
        ws["%s%d" % (col, i + 1)].alignment = WRAP
    ws["B%d" % (i + 1)].number_format = "d mmm yy"
for r in range(1, 262):
    ws.row_dimensions[r].height = 14.25
ws.column_dimensions["B"].width = 6
ws.column_dimensions["C"].width = 8

auto = wb.create_sheet("Auto")
auto.append(["Nr", "Uwagi", "Status"])
for i in range(1, 11):
    auto.append([i, "bardzo długi opis do zawinięcia w kilku liniach" if i == 3 else "ok", "tak"])
    auto["B%d" % (i + 1)].alignment = WRAP
auto.column_dimensions["B"].width = 8
hs = wb.create_sheet("Hash")
hs.append(["data", "data_ok", "tekst", "procent", "ogolny"])
for i in range(1, 6):
    hs.append([datetime.date(2026, 10, 29), datetime.date(2026, 10, 29), "bardzo dlugi tekst", 12345678901.5, 3.14159265])
    hs["A%d" % (i + 1)].number_format = "dddd d mmmm yyyy"
    hs["B%d" % (i + 1)].number_format = "d mmm yy"
    hs["D%d" % (i + 1)].number_format = "0.00%"
for col, w in zip("ABCDE", (4, 20, 4, 4, 4)):
    hs.column_dimensions[col].width = w
wb.save(OUT)
print(OUT)

"""rowops_dump.py — zrzut pliku .xlsx do porównania po wstawianiu/usuwaniu wierszy i kolumn.

Wypisuje (posortowane, linia = fakt): komórki z wartością albo formułą (formuły wspólne
rozwinięte przez openpyxl), scalenia, formatowanie warunkowe (zakresy + formuły), listy wyboru,
tabele, autofiltr, nazwy, hiperłącza, notatki, wysokości/ukrycie wierszy, szerokości/ukrycie
kolumn, zablokowane okienka, wymiar arkusza. Używane przez scripts/row-ops-test.js do porównania
naszego wyniku z plikiem zapisanym przez prawdziwego Excela po tej samej operacji.

  .venv/bin/python -I scripts/py/rowops_dump.py plik.xlsx
"""
import re
import sys
import zipfile

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula


def norm_f(f):
    if isinstance(f, ArrayFormula):
        return f"{{array {f.ref}}} {norm_f(f.text)}"
    if isinstance(f, str):
        # Excel dopisuje SINGLE (@) przy ponownym zapisie odwołania do zakresu w zwykłej komórce
        f = f.replace("_xlfn.", "").replace("_xlws.", "")
        return re.sub(r"SINGLE\(([^()]*)\)", r"\1", f)
    return f


def dump(path):
    out = []
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        s = ws.title
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None or v == "":
                    continue
                out.append(f"{s}!{c.coordinate} = {norm_f(v)!r}")
        for m in ws.merged_cells.ranges:
            out.append(f"{s} merge {m.coord}")
        for cf in ws.conditional_formatting:
            for r in cf.rules:
                out.append(f"{s} cf {cf.sqref} {r.type} {r.operator or ''} {[norm_f(x) for x in (r.formula or [])]}")
        for dv in ws.data_validations.dataValidation:
            out.append(f"{s} dv {dv.sqref} {dv.type} {norm_f(dv.formula1)} {norm_f(dv.formula2)}")
        for t in ws.tables.values():
            out.append(f"{s} table {t.displayName} {t.ref} af={t.autoFilter.ref if t.autoFilter else None} totals={t.totalsRowCount} cols={[c.name for c in t.tableColumns]}")
        if ws.auto_filter and ws.auto_filter.ref:
            out.append(f"{s} autofilter {ws.auto_filter.ref}")
        for row in ws.iter_rows():
            for c in row:
                if c.hyperlink:
                    h = c.hyperlink
                    out.append(f"{s} link {c.coordinate} {h.target or ''} {h.location or ''}")
                if c.comment:
                    out.append(f"{s} note {c.coordinate} {c.comment.text.strip()!r}")
        for i, d in sorted(ws.row_dimensions.items()):
            if d.customHeight or d.hidden:
                out.append(f"{s} row {i} ht={d.height if d.customHeight else None} hidden={bool(d.hidden)}")
        for k, d in sorted(ws.column_dimensions.items()):
            if d.customWidth or d.hidden:
                out.append(f"{s} col {d.min}-{d.max} w={d.width if d.customWidth else None} hidden={bool(d.hidden)}")
        if ws.freeze_panes:
            out.append(f"{s} freeze {ws.freeze_panes}")
        for n, dn in ws.defined_names.items():
            out.append(f"{s} localname {n} {dn.attr_text}")
        if ws.print_area:
            out.append(f"{s} printarea {ws.print_area}")
    for n, dn in wb.defined_names.items():
        out.append(f"name {n} {dn.attr_text}")
    # prosto z XML: wymiar arkusza (openpyxl liczy własny) i listy wyboru x14 (openpyxl je gubi)
    with zipfile.ZipFile(path) as z:
        for p in sorted(z.namelist()):
            if re.match(r"xl/worksheets/sheet\d+\.xml$", p):
                xml = z.read(p).decode("utf8")
                m = re.search(r'<dimension ref="([^"]+)"', xml)
                out.append(f"{p} dimension {m.group(1) if m else None}")
                for dv in re.findall(r"<x14:dataValidation\b.*?</x14:dataValidation>", xml, re.S):
                    fs = re.findall(r"<xm:f>(.*?)</xm:f>", dv)
                    sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", dv)
                    out.append(f"{p} x14dv {sq.group(1) if sq else None} {fs}")
    return sorted(out)


if __name__ == "__main__":
    print("\n".join(dump(sys.argv[1])))

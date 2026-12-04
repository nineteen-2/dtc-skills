#!/usr/bin/env python3
"""Build the synthetic example files. Every brand, model and barcode here is invented."""

from pathlib import Path

import openpyxl

HERE = Path(__file__).parent


def good() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Catalog"
    ws.append(["Model name", "Model reference", "Model year", "Barcode", "Size", "Color"])
    barcode = 2000000000001
    for name, ref in (("Glacier 88", "GL88"), ("Summit Pro", "SPRO")):
        for size in ("164", "171", "178"):
            ws.append([name, ref, "2026", str(barcode), size, "Blue"])
            barcode += 1
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = "@"
    wb.save(HERE / "good-catalog.xlsx")


def messy() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Skis"
    ws.append(["Alpina Test — test fleet 2026"])
    ws.append([])
    ws.append(["Nom du modèle", "Référence", "Année", "Code barre", "Taille", "Coloris", "Quantité"])
    rows = [
        ["Glacier 88", "GL88", 2026, 2000000000011, 164, "Blue", 1],
        [None, "GL88", 2026, 2000000000012, 171, "Blue", 1],
        [None, "GL88", 2026, 2000000000012, 178, "Blue", 1],      # duplicated barcode
        ["GLACIER-88", "GL88", 2026, 200000000014, 178, "Blue", 1],  # variant + lost leading digit
        ["Summit  Pro", "SPRO", "FW26", 2000000000015, "171 cm", "Red", 1],
        ["Summit Pro", "SPRO", 2026, "2.00000000002E+12", "178 cm", "Red", 1],
        ["Summit Pro Women", "SPRO", 2026, 2000000000017, 158, "Red", 1],  # reference with a second name
        ["Ridge 100", "RD100", 2026, None, 180, "Green", 4],
        ["Ridge 100", "RD100", 2026, None, 172, "Green", 3],
        ["Ridge 100", "RD100", 2026, 2000000000018, 164, "Green", 2],  # quantity with a barcode
        ["Total", None, None, None, None, None, 13],
    ]
    for r in rows:
        ws.append(r)
    ws.merge_cells("A4:A6")

    boots = wb.create_sheet("Chaussures")
    boots.append(["Nom du modèle", "Référence", "Année", "Code barre", "Taille", "Coloris", "Quantité"])
    for size in ("26", "26.5", "27", "27.5", "28"):
        boots.append(["Peak Boot 110", "PB110", 2026, None, size, "Black", 2])

    notes = wb.create_sheet("Notes")
    notes.append(["Sent by the brand, to check before import"])
    wb.save(HERE / "messy-catalog.xlsx")


if __name__ == "__main__":
    good()
    messy()

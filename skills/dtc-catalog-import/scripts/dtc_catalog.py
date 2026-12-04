#!/usr/bin/env python3
"""Check and fix a Digital Test Center models and equipments import file.

    python3 dtc_catalog.py check FILE [--key reference|name] [--mode both|models] [--json]
    python3 dtc_catalog.py fix FILE -o OUT.xlsx [--key ...] [--mode ...] [--decisions decisions.json]

The rules come from reference/format.md. The source file is only read.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: pip install openpyxl")

# Back-office field -> heading written by `fix`, and the headings recognised for it.
FIELDS: dict[str, tuple[str, list[str]]] = {
    "model_name": ("Model name", [
        "model name", "name", "model", "modele", "nom", "nom du modele", "nom modele", "product",
        "product name", "produit", "nom produit", "nom du produit", "designation", "libelle",
        "modellname", "modell", "nom du modele", "denomination", "nom article", "libelle article",
        "modelo", "nombre", "nombre modelo", "denominacion", "modello", "nome", "bezeichnung",
    ]),
    "model_reference": ("Model reference", [
        "model reference", "reference", "ref", "reference modele", "ref modele", "reference du modele",
        "product reference", "reference produit", "ref produit", "style", "style number", "style code",
        "model code", "code modele", "model number", "article number", "item number", "modellnummer",
        "code", "codigo", "code produit", "material", "material number", "materialnummer", "artikelnummer",
        "codice", "referencia", "riferimento",
    ]),
    "model_reference_aliases": ("Model reference aliases", [
        "model reference aliases", "reference aliases", "aliases", "alias", "autres references",
        "other references", "alias reference", "reference alias du modele",
    ]),
    "model_year": ("Model year", [
        "model year", "year", "annee", "annee modele", "annee du modele", "millesime", "jahr",
    ]),
    "model_description": ("Model description", ["model description", "description", "descriptif", "description du modele"]),
    "model_link": ("Link to model page", [
        "link to model page", "link", "lien", "url", "product url", "page url", "product page", "lien vers la page du modele",
    ]),
    "model_images": ("Model images", [
        "model images", "images", "image", "image url", "images url", "photo", "photos", "picture",
        "pictures", "visuel", "visuels", "model images url", "images du modele url", "images du modele",
    ]),
    "barcode": ("Barcode", [
        "barcode", "barcode qr code", "bar code", "dtc barcode", "barcode dtc", "code barre dtc", "qr", "code barre", "code barres", "codebarre", "ean",
        "ean13", "ean 13", "upc", "gtin", "qr code", "qrcode", "code barres qr code", "code barre qr code",
    ]),
    "size": ("Size", [
        "size", "taille", "pointure", "length", "longueur", "groesse", "grosse", "talla", "talle", "taglia",
        "misura", "grid value", "lange", "schuhgrosse",
    ]),
    "color": ("Color", ["color", "colour", "couleur", "coloris", "colorway", "farbe"]),
    "serial_number": ("Serial number", [
        "serial number", "serial", "serial no", "sn", "numero de serie", "n de serie", "no de serie",
        "num serie", "seriennummer",
    ]),
    "sku": ("SKU", [
        "sku", "reference sku", "variant sku", "variant reference", "item sku", "reference article",
        "ref article", "reference de l article",
    ]),
    "comment": ("Comment", [
        "comment", "comments", "commentaire", "commentaires", "remarque", "remarques", "note", "notes",
    ]),
    # Not back-office fields: used by the checks and the fix only.
    "quantity": ("Quantity", [
        "quantity", "quantities", "qty", "quantite", "quantites", "qte", "nombre", "nb", "nombre d articles",
        "nb articles", "units", "unites", "menge", "anzahl", "quantita", "cantidad", "confirmed qty",
        "qty confirmed", "stuck", "stueck", "pieces", "pcs",
    ]),
    "category": ("Category", [
        "category", "categorie", "categories", "product type", "type de produit", "type produit", "type",
        "famille", "family", "product family", "univers", "kategorie", "produktart", "groupe de location",
        "rental group", "groupe", "product group", "familia", "categoria",
    ]),
}
EXTRA_FIELDS = {"quantity", "category"}
MULTI_COLUMN_FIELDS = {"model_images", "model_description", "model_link", "barcode"}
PERSONAL = re.compile(r"^(prenom|nom de famille|first ?name|last ?name|surname|e ?mail|courriel|telephone|phone|"
                      r"mobile|code client|client|customer|adresse|address|date de naissance|birth)", re.I)

TEXT_SPACES = re.compile("[\u00a0\u2007\u202f\u2000-\u200a\u3000]")
INVISIBLE = re.compile("[\u200b-\u200d\u2060\ufeff\u00ad]")
JUNK_KEY = re.compile(r"^(sous[-\s]?)?total|^sub[-\s]?total|^grand total", re.I)
URL = re.compile(r"^https?://", re.I)


def fold(value: str) -> str:
    return unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode()


def norm_heading(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", " ", fold(str(value or "")).lower()).strip()


def heading_key(value: object) -> str:
    """The key the back office derives from a heading (slug with underscores)."""
    return norm_heading(value).replace(" ", "_")


def spelling_key(value: str) -> str:
    """Two spellings of one value share this key: "HI SPEED 120" and "Hi-Speed120"."""
    return re.sub(r"[\W_]+", "", fold(value), flags=re.UNICODE).upper()


ALIASES = {alias: fid for fid, (_, aliases) in FIELDS.items() for alias in aliases}
LABELS = {label.lower(): fid for fid, (label, _) in FIELDS.items()}


def field_of(heading: object) -> str | None:
    """The field a heading names: "Material [Item]", "DTC Barcode 2", "Taille (cm)"..."""
    h = norm_heading(heading)
    if not h:
        return None
    for candidate in (h, norm_heading(re.sub(r"[\[(].*?[\])]", " ", str(heading))), re.sub(r"\s*\d+$", "", h)):
        if candidate in ALIASES:
            return ALIASES[candidate]
    return None


def merge_key(heading: object) -> str:
    fid = field_of(heading)
    return fid if fid and not re.search(r"\d+$", norm_heading(heading)) else norm_heading(heading)


def field_id(name: str) -> str | None:
    """A field from its id, back-office name or any alias; "ignore" to leave a column out."""
    name = name.strip()
    if name in FIELDS or name == "ignore":
        return name
    return LABELS.get(name.lower()) or ALIASES.get(norm_heading(name))


@dataclass
class Issue:
    severity: str  # blocking | decide | fixed | info
    code: str
    message: str
    column: str | None = None
    rows: list[int] = field(default_factory=list)
    examples: list = field(default_factory=list)
    suggestion: dict | None = None

    def as_dict(self) -> dict:
        data = {k: v for k, v in self.__dict__.items() if v not in (None, [], {})}
        if len(self.rows) > 50:
            data["rows"] = self.rows[:50]
            data["rows_total"] = len(self.rows)
        return data


@dataclass
class Table:
    source: Path
    sheet: str
    header_row: int
    headings: list[str]
    rows: list[tuple[object, list]]  # (row id: source row number, or "Sheet!row" once sheets are merged; raw values)
    fields: dict[str, int]  # field id -> column index
    issues: list[Issue] = field(default_factory=list)
    row_sheet: dict = field(default_factory=dict)  # row id -> source sheet
    barcodes: list[int] = field(default_factory=list)  # every barcode column, first one included
    keep: set[int] = field(default_factory=set)  # columns written although no field uses them

    def col(self, fid: str) -> int | None:
        return self.fields.get(fid)

    def label(self, index: int) -> str:
        return self.headings[index] or f"(column {index + 1})"


# ---------------------------------------------------------------- reading


def load(path: Path, sheet: str | None = None) -> Table:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        table = build(path, "Sheet1", read_csv(path), [])
        table.issues.insert(0, Issue("fixed", "csv", "The file is a CSV: the back office only accepts .xlsx. The fixed file is an .xlsx."))
    elif suffix in (".xlsx", ".xlsm"):
        table = load_xlsx(path, sheet)
    else:
        sys.exit(f"{path.name}: unsupported format. Save it as an Excel workbook (.xlsx) first.")
    return table


def build(path: Path, title: str, grid: list[list], merged: list, prefix: str = "") -> Table:
    issues: list[Issue] = []
    header_index = find_header(grid)
    if header_index > 0:
        issues.append(Issue("fixed", "header_not_first",
                            f"{prefix}the headings are on row {header_index + 1}: the rows above them would be read as headings.",
                            rows=list(range(1, header_index + 1))))

    width = max((len(r) for r in grid), default=0)
    headings = [clean_text(c) if c is not None else "" for c in pad(grid[header_index], width)] if grid else []
    rows = [(i + 1, pad(r, width)) for i, r in enumerate(grid) if i > header_index]

    last = max((n for n, r in rows if any(not blank(v) for v in r)), default=header_index + 1)
    trailing = [n for n, _ in rows if n > last]
    rows = [(n, r) for n, r in rows if n <= last]
    if len(trailing) > 20:
        issues.append(Issue("fixed", "trailing_rows", f"{prefix}{len(trailing)} empty rows after the data (up to row {trailing[-1]}) are removed."))

    table = Table(path, title, header_index + 1, headings, rows, {}, issues)
    unmerge(table, merged, prefix)
    table.row_sheet = {n: title for n, _ in rows}
    return table


def read_csv(path: Path) -> list[list]:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [[c if c != "" else None for c in row] for row in csv.reader(text.splitlines(), dialect)]


def load_xlsx(path: Path, only: str | None) -> Table:
    wb = openpyxl.load_workbook(path, data_only=True)
    wf = openpyxl.load_workbook(path, data_only=False)
    first = wb.worksheets[0].title

    sheets, ignored, lost = [], [], []
    for ws in wb.worksheets:
        grid = [list(r) for r in ws.iter_rows(values_only=True)]
        filled = [r for r in grid if any(not blank(c) for c in r)]
        known = max((sum(1 for c in r if field_of(c)) for r in grid[:20]), default=0)
        if only is not None:
            keep = ws.title == only
        else:
            keep = len(filled) >= 2 and known >= 2
        if not keep:
            if filled and only is None:
                ignored.append(ws.title)
            continue
        for row in wf[ws.title].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("=") and ws[cell.coordinate].value is None:
                    lost.append(f"{ws.title}!{cell.coordinate}")
        merged = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
        sheets.append((ws.title, grid, merged))

    if only is not None and not sheets:
        sys.exit(f'No sheet "{only}". Sheets: ' + ", ".join(ws.title for ws in wb.worksheets))
    if not sheets:  # nothing looks like a catalog: fall back on the first sheet
        ws = wb.worksheets[0]
        sheets = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)], [])]
        ignored = [t for t in ignored if t != ws.title]

    if len(sheets) == 1:
        title, grid, merged = sheets[0]
        table = build(path, title, grid, merged)
        if title != first:
            table.issues.insert(0, Issue("fixed", "data_not_first_sheet",
                                         f'The data is on sheet "{title}", not the first one: the back office reads the first sheet.'))
    else:
        parts = [build(path, t, g, m, prefix=f'Sheet "{t}": ') for t, g, m in sheets]
        table = merge_sheets(path, parts)

    if ignored:
        table.issues.append(Issue("fixed", "extra_sheets",
                                  "Sheets without catalog data are left out of the fixed file: " + ", ".join(ignored) + "."))
    if lost:
        table.issues.append(Issue("blocking", "formula_without_value",
                                  "Formulas without a computed value: open the file in Excel and save it again, or paste the values.",
                                  examples=lost[:10]))
    return table


def merge_sheets(path: Path, parts: list[Table]) -> Table:
    """One table from several sheets, matching columns by heading."""
    headings: list[str] = []
    index: dict[str, int] = {}
    for part in parts:
        for h in part.headings:
            key = merge_key(h)
            if h and key not in index:
                index[key] = len(headings)
                headings.append(h)
    rows, row_sheet, issues = [], {}, []
    for part in parts:
        mapping = {i: index[merge_key(h)] for i, h in enumerate(part.headings) if h}
        for n, raw in part.rows:
            values = [None] * len(headings)
            for i, j in mapping.items():
                values[j] = raw[i]
            rid = f"{part.sheet}!{n}"
            rows.append((rid, values))
            row_sheet[rid] = part.sheet
        for issue in part.issues:
            issue.rows = [f"{part.sheet}!{n}" for n in issue.rows]
            issues.append(issue)
    counts = Counter(row_sheet.values())
    issues.insert(0, Issue("decide", "several_sheets",
                           f"The data is spread over {len(parts)} sheets: "
                           + ", ".join(f'"{p.sheet}" ({counts[p.sheet]} rows)' for p in parts)
                           + ". The back office reads only the first one, so the fix gathers them on one sheet. "
                           "If the sheets hold different product types, make one file per sheet instead (--split-by sheet).",
                           suggestion={"split_by": "sheet"}))
    for part in parts:
        missing = [h for h in headings if merge_key(h) not in {merge_key(x) for x in part.headings}]
        if missing:
            issues.append(Issue("info", "sheet_missing_columns",
                                f'Sheet "{part.sheet}" has no ' + ", ".join(f'"{m}"' for m in missing) + " column: these cells stay empty for its rows."))
    return Table(path, parts[0].sheet, parts[0].header_row, headings, rows, {}, issues, row_sheet)


def find_header(grid: list[list]) -> int:
    for i, row in enumerate(grid[:20]):
        if sum(1 for c in row if field_of(c)) >= 2:
            return i
    for i, row in enumerate(grid[:20]):
        if sum(1 for c in row if not blank(c)) >= 2:
            return i
    return 0


def pad(row: list, width: int) -> list:
    return list(row) + [None] * (width - len(row))


def blank(value) -> bool:
    return value is None or (isinstance(value, str) and clean_text(value) == "")


def detect_fields(table: Table, mapping: dict[str, str]) -> None:
    """Fields from the explicit mapping first, then from the headings."""
    by_field: dict[str, list[int]] = defaultdict(list)
    ignored = set()
    for i, h in enumerate(table.headings):
        if h in mapping:
            if mapping[h] == "ignore":
                ignored.add(i)
            elif mapping[h] == "keep":
                table.keep.add(i)
            else:
                by_field[mapping[h]].insert(0, i)
    unknown = [h for h in mapping if h not in table.headings]
    if unknown:
        sys.exit("--map: no column " + ", ".join(f'"{h}"' for h in unknown) + ". Columns: " + ", ".join(f'"{h}"' for h in table.headings if h))
    for i, h in enumerate(table.headings):
        if i in ignored or h in mapping:
            continue
        fid = field_of(h)
        if fid and not (fid in by_field and any(table.headings[j] in mapping for j in by_field[fid])):
            by_field[fid].append(i)
    for fid, cols in by_field.items():
        table.fields[fid] = cols[0]
        if fid == "barcode":
            table.barcodes = cols
        elif len(cols) > 1 and fid not in MULTI_COLUMN_FIELDS:
            table.issues.append(Issue("decide", "ambiguous_columns",
                                      f"Several columns look like {FIELDS[fid][0]}: " + ", ".join(f'"{table.label(c)}"' for c in cols)
                                      + f'. The first one is used; choose with --map "<heading>={fid}".', column=FIELDS[fid][0]))


def column_values(table: Table, index: int) -> list[str]:
    return [clean_text(r[index]) for _, r in table.rows]


def guess_fields(table: Table, key: str, mode: str) -> None:
    """Content tells what headings do not: a unit code, a model code, a model name."""
    used = set(table.fields.values()) | set(table.barcodes) | table.keep
    rows = len(table.rows) or 1

    def profile(i):
        values = [v for v in column_values(table, i) if v]
        return values, len(set(values))

    def guess(fid: str, index: int, why: str) -> None:
        table.fields[fid] = index
        if fid == "barcode":
            table.barcodes = [index]
        used.add(index)
        values, _ = profile(index)
        table.issues.append(Issue("decide", "guessed_column",
                                  f'Column "{table.label(index)}" is taken as {FIELDS[fid][0]}: {why}. '
                                  f'Confirm it, or choose another column with --map "<heading>={fid}".',
                                  column=table.label(index), examples=list(dict.fromkeys(values))[:5]))

    # A "serial number" that repeats is a model code (some rental system exports).
    sn = table.col("serial_number")
    if sn is not None and table.headings[sn] not in table.keep:
        values, distinct = profile(sn)
        if values and distinct < len(values) * 0.8:
            del table.fields["serial_number"]
            used.discard(sn)
            if table.col("model_reference") is None:
                guess("model_reference", sn, f"its values repeat ({distinct} values on {len(values)} rows), so they are not serial numbers")

    # A short, repeated "description" is the model name (some ERP exports).
    dc = table.col("model_description")
    if table.col("model_name") is None and dc is not None:
        values, distinct = profile(dc)
        if values and distinct < len(values) and max(len(v) for v in values) <= 80:
            del table.fields["model_description"]
            guess("model_name", dc, "its values are short and shared by several rows")

    free = [i for i, h in enumerate(table.headings) if i not in used and h]
    for i in free:
        values, distinct = profile(i)
        if len(values) < rows * 0.8:
            continue
        codes = all(re.fullmatch(r"[A-Za-z0-9._/-]{3,25}", v) for v in values)
        if mode == "both" and table.col("barcode") is None and distinct == len(values) \
                and all(" " not in v for v in values) \
                and sum(1 for v in values if re.fullmatch(r"[A-Za-z]?\d{6,14}", v)) >= len(values) * 0.8:
            guess("barcode", i, "a different code of 6 to 14 digits on every row")
        elif table.col("model_reference") is None and codes and distinct < len(values) \
                and any(re.search(r"[A-Za-z]", v) for v in values) and any(re.search(r"\d", v) for v in values):
            guess("model_reference", i, "codes without spaces shared by several rows")
        elif table.col("size") is None and distinct < len(values) \
                and sum(1 for v in values if size_family(v) or re.fullmatch(r"\d{2}-\d{2}", v)) >= len(values) * 0.8:
            guess("size", i, "values that look like sizes")
        elif table.col("model_name") is None and distinct < len(values) \
                and sum(1 for v in values if " " in v and re.search(r"[A-Za-z]{3}", v)) >= len(values) * 0.5:
            guess("model_name", i, "names shared by several rows")

    # A key column left empty: the other key is the only choice.
    kc = table.col("model_reference" if key == "reference" else "model_name")
    other = table.col("model_name" if key == "reference" else "model_reference")
    if kc is not None and other is not None and not any(column_values(table, kc)) and any(column_values(table, other)):
        table.issues.append(Issue("blocking", "key_column_empty",
                                  f'The column "{table.label(kc)}" is empty: use the other unique key (--key {"name" if key == "reference" else "reference"}).'))


def heading_checks(table: Table) -> None:
    written = set(table.fields.values()) | set(table.barcodes) | table.keep
    keys: dict[str, list[int]] = defaultdict(list)
    for i, h in enumerate(table.headings):
        if h:
            keys[heading_key(h)].append(i)
    for cols in keys.values():
        if len(cols) > 1:
            names = ", ".join(f'"{table.headings[c]}"' for c in cols)
            if sum(1 for c in cols if c in written) > 1:
                table.issues.append(Issue("blocking", "duplicate_headings",
                                          f"These headings give the same key in the back office, so one column is lost: {names}. Rename one of them."))
            else:
                table.issues.append(Issue("fixed", "duplicate_headings",
                                          f"These headings give the same key in the back office: {names}. The fixed file keeps only the useful one."))
    for i, h in enumerate(table.headings):
        if not h and any(not blank(r[i]) for _, r in table.rows):
            table.issues.append(Issue("decide", "data_without_heading",
                                      f"Column {col_letter(i)} holds data but has no heading: the back office cannot read it."))
    dropped = [h for i, h in enumerate(table.headings) if h and i not in written]
    if dropped:
        personal = [h for h in dropped if PERSONAL.match(norm_heading(h))]
        message = (f"{len(dropped)} columns no Digital Test Center field uses are left out of the fixed file: "
                   + ", ".join(f'"{h}"' for h in dropped[:15]) + (" ..." if len(dropped) > 15 else "")
                   + '. Keep a custom field with --map "<heading>=keep".')
        if personal:
            message += " Some hold personal data (" + ", ".join(f'"{h}"' for h in personal) + "), which has no place in a catalog."
        table.issues.append(Issue("fixed", "unused_columns", message))


def col_letter(index: int) -> str:
    return openpyxl.utils.get_column_letter(index + 1)


def unmerge(table: Table, merged: list, prefix: str = "") -> None:
    by_row = {n: r for n, r in table.rows}
    hit = []
    for r1, c1, r2, c2 in merged:
        if r2 <= table.header_row or r1 == r2:
            continue
        top = by_row.get(r1)
        if top is None:
            continue
        for n in range(r1 + 1, r2 + 1):
            if n in by_row:
                for c in range(c1 - 1, c2):
                    by_row[n][c] = top[c]
        hit.append(f"{col_letter(c1 - 1)}{r1}:{col_letter(c2 - 1)}{r2}")
    if hit:
        table.issues.append(Issue("fixed", "merged_cells",
                                  f"{prefix}{len(hit)} merged cell ranges: only their first row has a value for the back office. "
                                  "The value is copied onto every row.", examples=hit[:10]))


# ---------------------------------------------------------------- cleaning


def clean_text(value, keep_newlines: bool = False) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, dt.datetime):
        value = value.date().isoformat() if value.time() == dt.time() else value.isoformat(sep=" ")
    text = INVISIBLE.sub("", TEXT_SPACES.sub(" ", str(value)))
    if keep_newlines:
        lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
        return "\n".join(lines).strip()
    return re.sub(r"\s+", " ", text).strip()


def clean_barcode(value) -> tuple[str, str | None]:
    """Clean barcode text and a problem, if any."""
    if value is None:
        return "", None
    if isinstance(value, float):
        if not value.is_integer() or abs(value) >= 1e15:
            return clean_text(value), "precision"
        value = int(value)
    text = re.sub(r"\s+", "", INVISIBLE.sub("", str(value)))
    if re.fullmatch(r"\d+(\.\d+)?[eE]\+?\d+", text):
        return text, "scientific"
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return text, None


def clean_year(value) -> tuple[str, bool]:
    """The year as text, and False when Excel had turned it into a date."""
    if value is None:
        return "", True
    if isinstance(value, (dt.date, dt.datetime)):
        return str(value.year), False
    text = clean_text(value)
    if re.fullmatch(r"\d{4}\.0+", text):
        text = text[:4]
    return text, True


SEASON_IN_TEXT = re.compile(r"(?<![\d/])((?:19|20)?\d{2})\s*/\s*((?:19|20)?\d{2})(?![\d/])")


def parse_year(text: str) -> tuple[str, int, int] | None:
    """("year", 2026, 2026) for 2026, ("season", 2026, 2027) for 26/27, 2026/27 or 2026-2027."""
    t = text.strip()
    if re.fullmatch(r"(?:19|20)\d{2}", t):
        return "year", int(t), int(t)
    m = re.fullmatch(r"((?:19|20)?\d{2})\s*[/-]\s*((?:19|20)?\d{2})", t)
    if not m:
        return None
    a, b = m.groups()
    start = int(a) if len(a) == 4 else 2000 + int(a)
    end = int(b) if len(b) == 4 else start // 100 * 100 + int(b)
    if len(b) == 2 and end < start:  # 99/00
        end += 100
    return "season", start, end


def year_shape(text: str) -> str:
    return re.sub(r"\d", "9", text.strip())


def format_season(start: int, end: int, shape: str) -> str | None:
    """A season written like the shape: 99/99, 9999/99, 9999/9999, 9999-9999..."""
    m = re.fullmatch(r"(9{2}|9{4})(\s*[/-]\s*)(9{2}|9{4})", shape)
    if not m:
        return None
    left = f"{start:04d}" if len(m.group(1)) == 4 else f"{start % 100:02d}"
    right = f"{end:04d}" if len(m.group(3)) == 4 else f"{end % 100:02d}"
    return left + m.group(2) + right


def clean_aliases(value) -> str:
    parts = re.split(r"[,;|\n]+", clean_text(value, keep_newlines=True))
    seen = []
    for p in (p.strip() for p in parts):
        if p and p not in seen:
            seen.append(p)
    return ", ".join(seen)


def cleaned(table: Table) -> list[tuple[int, list[str]]]:
    """Values as the fix writes them; records what changed."""
    special = {table.col(f): f for f in ("model_year", "model_reference_aliases") if table.col(f) is not None}
    special |= {i: "barcode" for i in table.barcodes}
    multiline = {table.col(f) for f in ("model_description",) if table.col(f) is not None}
    multiline |= {i for i, h in enumerate(table.headings) if norm_heading(h).startswith(("description", "descriptif"))}

    out, spaces, barcodes, years = [], 0, defaultdict(list), []
    for n, raw in table.rows:
        values = []
        for i, v in enumerate(raw):
            kind = special.get(i)
            if kind == "barcode":
                text, problem = clean_barcode(v)
                if problem:
                    barcodes[problem].append(n)
            elif kind == "model_year":
                text, ok = clean_year(v)
                if not ok:
                    years.append(n)
            elif kind == "model_reference_aliases":
                text = clean_aliases(v)
            else:
                text = clean_text(v, keep_newlines=i in multiline)
            if isinstance(v, str) and text != v.strip() and kind != "model_reference_aliases":
                spaces += 1
            values.append(text)
        if any(values):
            out.append((n, values))

    if spaces:
        table.issues.append(Issue("fixed", "spaces",
                                  f"{spaces} cells with repeated, non-breaking or invisible spaces: values that look identical would not match."))
    if barcodes["scientific"] or barcodes["precision"]:
        damaged = set(barcodes["scientific"] + barcodes["precision"])
        rows = [n for n, _ in table.rows if n in damaged]
        table.issues.append(Issue("blocking", "barcode_lost",
                                  "Barcodes damaged by Excel (scientific notation or too many digits for a number): "
                                  "they cannot be recovered from this file. Format the column as text and paste them again from their source.",
                                  column="Barcode", rows=rows))
    if years:
        table.issues.append(Issue("decide", "year_was_date",
                                  "Model years Excel turned into dates: the fix keeps their year, but a season such as 26/27 may have "
                                  "been read as a day and a month. Check them against the source.",
                                  column="Model year", rows=years))
    return out


def row_seasons(table: Table, v: list[str]) -> set[tuple[int, int]]:
    """The seasons (2026, 2027) written in the name or the category of a row."""
    found = set()
    for c in (table.col("model_name"), table.col("category")):
        if c is None:
            continue
        for a, b in SEASON_IN_TEXT.findall(v[c]):
            parsed = parse_year(f"{a}/{b}")
            if parsed and parsed[2] == parsed[1] + 1:
                found.add(parsed[1:])
    return found


def year_checks(table: Table, data) -> None:
    """Model years must be written one way and agree with the seasons the names carry."""
    yc = table.col("model_year")
    texts = [c for c in (table.col("model_name"), table.col("category")) if c is not None]
    this_year = dt.date.today().year

    def seasons_in(v) -> set[tuple[int, int]]:
        return row_seasons(table, v)

    if yc is None or not any(v[yc] for _, v in data):
        named = Counter(s for _, v in data for s in seasons_in(v))
        if named:
            usual = named.most_common(1)[0][0]
            value = f"{usual[0] % 100:02d}/{usual[1] % 100:02d}" if len(named) == 1 else "from-names"
            table.issues.append(Issue(
                "decide", "year_in_names",
                "No Model year, but the names carry seasons ("
                + ", ".join(f"{a % 100:02d}/{b % 100:02d}: {k} rows" for (a, b), k in named.most_common()) + "). "
                'Add the year the brand uses for its models: the decision {"year": "from-names"} takes the season of each name, '
                '{"year": "26/27"} gives every row the same one.',
                suggestion={"year": value}))
        return

    rows = [(n, v, parse_year(v[yc])) for n, v in data if v[yc]]
    invalid = [(n, v[yc]) for n, v, p in rows if p is None]
    if invalid:
        table.issues.append(Issue("decide", "invalid_year",
                                  "Model years that are neither a year (2026) nor a season (26/27, 2026/27): "
                                  "a model is found again only with exactly the same year.",
                                  column="Model year", rows=[n for n, _ in invalid],
                                  examples=sorted({t for _, t in invalid})[:10]))
    valid = [(n, v, p) for n, v, p in rows if p]

    gaps = [(n, v[yc]) for n, v, p in valid if p[0] == "season" and p[2] != p[1] + 1]
    if gaps:
        table.issues.append(Issue("decide", "year_season_gap",
                                  "Seasons whose two years do not follow each other (a typing slip?).",
                                  column="Model year", rows=[n for n, _ in gaps], examples=sorted({t for _, t in gaps})[:10]))

    odd = [(n, v[yc]) for n, v, p in valid if not this_year - 15 <= p[1] <= this_year + 2]
    if odd:
        table.issues.append(Issue("decide", "year_out_of_range",
                                  f"Model years far from today ({this_year}): check them.",
                                  column="Model year", rows=[n for n, _ in odd], examples=sorted({t for _, t in odd})[:10]))

    # One way of writing the year.
    kinds = Counter(p[0] for _, _, p in valid)
    main_kind = kinds.most_common(1)[0][0] if kinds else None
    shapes = Counter(year_shape(v[yc]) for _, v, p in valid if p[0] == main_kind)
    if len(kinds) > 1:
        minority = min(kinds, key=kinds.get)
        table.issues.append(Issue("decide", "year_and_season_mixed",
                                  f"The Model year mixes plain years ({kinds['year']} rows) and seasons ({kinds['season']} rows). "
                                  "A year such as 2026 can stand for 25/26 or 26/27: choose the form the brand uses, then the value of each row.",
                                  column="Model year", rows=[n for n, _, p in valid if p[0] == minority],
                                  examples=sorted({v[yc] for _, v, p in valid if p[0] == minority})[:10]))
    if len(shapes) > 1:
        usual = shapes.most_common(1)[0][0]
        mapping = {}
        for _, v, p in valid:
            if year_shape(v[yc]) != usual:
                target = format_season(p[1], p[2], usual) if p[0] == "season" else None
                if target:
                    mapping[v[yc]] = target
        table.issues.append(Issue("decide", "year_formats",
                                  "Model years written in several ways (" + ", ".join(f'"{s}": {k} rows' for s, k in shapes.most_common())
                                  + "): a model is found again only with exactly the same year. Use the most common form.",
                                  column="Model year",
                                  rows=[n for n, v, p in valid if p[0] == main_kind and year_shape(v[yc]) != usual],
                                  examples=[{"from": a, "to": b} for a, b in list(mapping.items())[:10]],
                                  suggestion={"replace": {"Model year": mapping}} if mapping else None))

    # The year against the season written in the name or the category.
    mismatch = []
    for n, v, p in valid:
        named = seasons_in(v)
        if not named:
            continue
        agrees = any((p[1], p[2]) == s if p[0] == "season" else p[1] in s for s in named)
        if not agrees:
            mismatch.append((n, v))
    if mismatch:
        examples = list({(v[texts[0]], v[yc]): None for _, v in mismatch})[:10]
        table.issues.append(Issue("decide", "year_name_mismatch",
                                  "The Model year disagrees with the season written in the name or the category.",
                                  column="Model year", rows=[n for n, _ in mismatch],
                                  examples=[{"name": a, "year": b} for a, b in examples]))


# ---------------------------------------------------------------- checks


def check(table: Table, key: str, mode: str) -> list[tuple[int, list[str]]]:
    data = cleaned(table)
    key_fid = "model_reference" if key == "reference" else "model_name"
    kc, nc, rc, yc, bc = (table.col(f) for f in (key_fid, "model_name", "model_reference", "model_year", "barcode"))

    if kc is None:
        table.issues.append(Issue("blocking", "missing_key",
                                  f"No column for {FIELDS[key_fid][0]}, the chosen unique key. Add it, or choose the other key."))
        return data
    if nc is None:
        table.issues.append(Issue("blocking", "missing_name", "No Model name column: new models cannot be created without a name."))

    qc = table.col("quantity")
    junk = [n for n, v in data
            if JUNK_KEY.search(v[kc]) or (nc is not None and JUNK_KEY.search(v[nc]))
            or (not v[kc] and (nc is None or not v[nc]) and (any(JUNK_KEY.search(x) for x in v) or (qc is not None and v[qc])))]
    if junk:
        table.issues.append(Issue("fixed", "junk_rows",
                                  "Rows of totals (a total label, or a quantity without a model) are not models: the fix removes them.",
                                  rows=junk))
        data[:] = [(n, v) for n, v in data if n not in set(junk)]

    # Barcodes ordered but not given to any item yet.
    spare = [n for n, v in data if any(v[b] for b in table.barcodes)
             and not any(x for i, x in enumerate(v) if i not in table.barcodes)]
    if spare:
        table.issues.append(Issue("fixed", "unassigned_barcodes",
                                  "Rows with a barcode only (barcodes not given to an item yet): the fix leaves them out.",
                                  rows=spare))
        data[:] = [(n, v) for n, v in data if n not in set(spare)]

    # Rows the back office skips.
    empty = [n for n, v in data if v[kc] in ("", "0")]
    if empty:
        table.issues.append(Issue("blocking", "empty_key",
                                  f"Rows without {FIELDS[key_fid][0]} are skipped without warning.",
                                  column=FIELDS[key_fid][0], rows=empty))

    year_checks(table, data)

    # Spelling variants.
    for fid in dict.fromkeys([key_fid, "model_name", "model_reference", "color", "size"]):
        c = table.col(fid)
        if c is not None:
            variants(table, data, c, FIELDS[fid][0])

    # One value of a column carrying several values of another.
    if rc is not None and nc is not None:
        conflicts(table, data, rc, nc, "reference_several_names",
                  "A Model reference carries several names: only the first name is kept, the other rows join that model."
                  if key == "reference" else
                  "A Model reference carries several names: with the name as key, it becomes several models.")
        conflicts(table, data, nc, rc, "name_several_references",
                  "A Model name carries several references: with the name as key, these models are merged into one."
                  if key == "name" else
                  "A Model name carries several references: they become several models with the same name.",
                  severity="blocking" if key == "name" else "decide")
    if yc is not None:
        conflicts(table, data, kc, yc, "key_several_years",
                  "A key appears with several years: each year becomes its own model.", severity="info")

    # A variant SKU used as the model reference.
    if mode == "both" and rc is not None and nc is not None and len(data) > 3:
        refs = Counter(v[rc] for _, v in data if v[rc])
        names = Counter(v[nc] for _, v in data if v[nc])
        if refs and max(refs.values()) == 1 and max(names.values(), default=1) > 1:
            table.issues.append(Issue("decide", "reference_looks_like_sku",
                                      "Every row has its own Model reference while names repeat: the reference column looks like a variant SKU. "
                                      "Each row would become a separate model. Put the SKU in a SKU column and the shared model reference in Model reference.",
                                      column="Model reference"))

    # Quantities and product types.
    if mode == "both":
        quantities(table, data)
    elif table.col("quantity") is not None:
        table.issues.append(Issue("info", "quantity_ignored", "Models only: the Quantity column is not used."))
    product_types(table, data)

    # Barcodes.
    if mode == "both":
        if bc is None:
            table.issues.append(Issue("info", "no_barcode", "No barcode column: Digital Test Center will generate one barcode per row."))
        else:
            barcodes(table, data, bc)

    ic = [i for i, h in enumerate(table.headings) if ALIASES.get(norm_heading(h)) == "model_images"]
    bad = [n for n, v in data for i in ic if v[i] and not any(URL.match(u) for u in re.split(r"[\s;|]+", v[i]))]
    if bad:
        table.issues.append(Issue("info", "image_not_url", "Image cells without an http(s) URL are ignored.", rows=bad))
    return data


def parse_quantity(text: str) -> int | None:
    """The whole number in a quantity cell ("3", "3.0", "x3", "3 pcs"), or None."""
    m = re.fullmatch(r"[^\d]*?(\d+)(?:[.,]0+)?\s*[^\d]*", text.strip())
    return int(m.group(1)) if m else None


def quantities(table: Table, data) -> None:
    qc = table.col("quantity")
    if qc is None:
        return
    unclear, zero, many, total = [], [], [], 0
    for n, v in data:
        q = parse_quantity(v[qc])
        if q is None:
            unclear.append(n)
            total += 1
        elif q == 0:
            zero.append(n)
        else:
            total += q
            if q > 1:
                many.append(n)
    if many:
        table.issues.append(Issue("fixed", "quantity_expanded",
                                  f"{len(many)} rows carry a quantity above 1, but the back office needs one row per equipment: "
                                  f"the fix writes one row per unit ({total} rows in all) and removes the Quantity column.",
                                  column="Quantity", rows=many))
        sc = table.col("serial_number")
        clash = []
        for n, v in data:
            q = parse_quantity(v[qc])
            given = sum(1 for c in table.barcodes if v[c])
            if q and q > 1 and ((given and given != q) or (sc is not None and v[sc])):
                clash.append(n)
        if clash:
            table.issues.append(Issue("blocking", "quantity_with_unique_value",
                                      "Rows with a quantity above 1 do not carry one barcode per unit, or carry a serial number, "
                                      "which belongs to one unit only. Give one barcode per unit (one row, or one barcode column, per unit), "
                                      "or no barcode at all to let Digital Test Center generate them.",
                                      rows=clash))
    if zero:
        table.issues.append(Issue("decide", "quantity_zero", "Rows with a quantity of 0: the fix leaves them out.",
                                  column="Quantity", rows=zero))
    if unclear:
        table.issues.append(Issue("decide", "quantity_unclear",
                                  "Quantities that are empty or not a whole number: the fix counts one unit for each of these rows.",
                                  column="Quantity", rows=unclear, examples=sorted({v[qc] for n, v in data if n in set(unclear)})[:10]))


def expand_quantities(table: Table, data) -> list:
    """One row per unit; the unit k takes the k-th barcode of the row."""
    qc = table.col("quantity")
    first = table.col("barcode")
    out = []
    for n, v in data:
        codes = [v[c] for c in table.barcodes if v[c]]
        q = parse_quantity(v[qc]) if qc is not None else None
        units = len(codes) if q is None and qc is None else (1 if q is None else q)
        units = max(units, 1) if qc is None else units
        for k in range(units):
            row = list(v)
            if first is not None:
                row[first] = codes[k] if k < len(codes) else ""
            out.append((n, row))
    return out


SIZE_FAMILIES = {
    "letters": "letter sizes (XS, S, M, L...)",
    "length": "lengths from 60 cm (skis, snowboards, poles...)",
    "numeric": "numbers under 60 (shoes, boots, numeric clothing sizes...)",
}
LETTER = r"(?:\d?x{0,3}s|m|\d?x{0,3}l|tu|os|u|one ?size|taille ?unique|unique)"


def size_family(text: str) -> str | None:
    v = text.strip().lower().replace(",", ".")
    if not v:
        return None
    if re.fullmatch(rf"{LETTER}(?: ?[/-] ?{LETTER})?", v):
        return "letters"
    m = re.fullmatch(r"(?:(?:eu|fr|uk|us|mp|mondo)\s*)?(\d+(?:\.\d+)?)(?:\s*(cm|eu|uk|us))?(?: ?[1-2]/[2-3])?", v)
    if m:
        number = float(m.group(1))
        return "length" if m.group(2) == "cm" or number >= 60 else "numeric"
    m = re.fullmatch(r"(?:wide\s*)?(\d{2,3}(?:\.\d)?)\s*(?:w|mw|x|wide)", v) or re.fullmatch(r"wide\s*(\d{2,3}(?:\.\d)?)", v)
    if m:  # 159W, WIDE 159: a wide board or ski
        return "length" if float(m.group(1)) >= 60 else "numeric"
    m = re.fullmatch(r"(\d+(?:\.\d+)?) ?/ ?(\d+(?:\.\d+)?)", v)  # 26/26.5 (mondopoint) or 128/134 (kids)
    if m:
        return "length" if float(m.group(1)) >= 60 else "numeric"
    return None


def product_types(table: Table, data) -> None:
    """Digital Test Center imports one product type at a time."""
    sc = table.col("size")
    if sc is not None:
        families = defaultdict(list)
        for n, v in data:
            family = size_family(v[sc])
            if family:
                families[family].append((n, v[sc]))
        present = {f: r for f, r in families.items() if len(r) >= 2}
        if len(present) > 1:
            table.issues.append(Issue(
                "blocking", "mixed_size_families",
                "The sizes mix several families, so the file very likely mixes product types: "
                + "; ".join(f"{SIZE_FAMILIES[f]}: {len(r)} rows" for f, r in present.items())
                + ". Digital Test Center imports one product type at a time: make one file per product type (--split-by size-family).",
                column="Size", rows=[n for f in sorted(present, key=lambda f: len(present[f]))[:-1] for n, _ in present[f]],
                examples=[{"family": f, "sizes": sorted({s for _, s in r})[:8]} for f, r in present.items()],
                suggestion={"split_by": "size-family"}))
    cc = table.col("category")
    if cc is not None:
        counts = Counter(v[cc] for _, v in data if v[cc])
        groups = defaultdict(list)
        for value in counts:
            groups[spelling_key(value)].append(value)
        if len(groups) > 1:
            table.issues.append(Issue(
                "blocking", "several_categories",
                f'The column "{table.label(cc)}" holds {len(groups)} product categories: '
                + ", ".join(f'"{v}" ({c} rows)' for v, c in counts.most_common(10))
                + ". Digital Test Center imports one product type at a time: make one file per category"
                f' (--split-by "{table.label(cc)}").',
                column=table.label(cc), suggestion={"split_by": table.label(cc)}))


def split_key(table: Table, by: str):
    if by == "sheet":
        return lambda n, v: table.row_sheet.get(n, table.sheet)
    if by == "size-family":
        sc = table.col("size")
        if sc is None:
            sys.exit("--split-by size-family needs a Size column.")
        return lambda n, v: size_family(v[sc]) or "other-sizes"
    index = next((i for i, h in enumerate(table.headings) if h == by), None)
    if index is None:
        sys.exit(f'--split-by: no column "{by}". Use sheet, size-family or a heading of the file.')
    return lambda n, v: v[index] or "empty"


def slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", fold(str(text)).lower()).strip("-") or "group"


def variants(table: Table, data, c: int, label: str) -> None:
    counts = Counter(v[c] for _, v in data if v[c])
    groups = defaultdict(list)
    for value in counts:
        groups[spelling_key(value)].append(value)
    found = [sorted(g, key=lambda x: -counts[x]) for g in groups.values() if len(g) > 1]
    if not found:
        return
    suggestion = {label: {v: g[0] for g in found for v in g[1:]}}
    examples = [{"values": {v: counts[v] for v in g}, "suggested": g[0]} for g in found]
    rows = [n for n, v in data if v[c] in suggestion[label]]
    table.issues.append(Issue("decide", "spelling_variants",
                              f"{label}: {len(found)} value(s) written in several ways, each spelling becomes a different value.",
                              column=label, rows=rows, examples=examples[:20], suggestion={"replace": suggestion}))


def conflicts(table: Table, data, a: int, b: int, code: str, message: str, severity: str = "decide") -> None:
    seen: dict[str, Counter] = defaultdict(Counter)
    for n, v in data:
        if v[a] and v[b]:
            seen[v[a]][v[b]] += 1
    several = {k: c for k, c in seen.items() if len(c) > 1}
    if not several:
        return
    examples = [{"value": k, "others": dict(c.most_common())} for k, c in several.items()]
    table.issues.append(Issue(severity, code, message, column=table.label(a),
                              rows=[n for n, v in data if v[a] in several], examples=examples[:20]))


def barcodes(table: Table, data, c: int) -> None:
    values = [(n, v[b]) for n, v in data for b in table.barcodes if v[b]]
    counts = Counter(b for _, b in values)
    dup = {b for b, k in counts.items() if k > 1}
    if dup:
        table.issues.append(Issue("blocking", "duplicate_barcodes",
                                  "The same barcode on several rows: only the first row becomes an equipment.",
                                  column="Barcode", rows=[n for n, b in values if b in dup],
                                  examples=[{"barcode": b, "rows": counts[b]} for b in sorted(dup)][:20]))
    odd = [(n, b) for n, b in values if not re.fullmatch(r"[A-Za-z0-9._-]+", b)]
    if odd:
        table.issues.append(Issue("decide", "barcode_odd_characters",
                                  "Barcodes with unexpected characters, often typing or scanning slips: the label on the item will not match.",
                                  column="Barcode", rows=[n for n, _ in odd], examples=[b for _, b in odd][:10]))
    missing = [n for n, v in data if not any(v[b] for b in table.barcodes)]
    if missing:
        table.issues.append(Issue("info", "missing_barcode", "Rows without a barcode: Digital Test Center generates one for them.",
                                  column="Barcode", rows=missing))
    digits = [(n, b) for n, b in values if b.isdigit()]
    lengths = Counter(len(b) for _, b in digits)
    if len(digits) >= 5 and lengths:
        usual, freq = lengths.most_common(1)[0]
        short = [(n, b) for n, b in digits if len(b) < usual]
        if short and freq / len(digits) >= 0.8:
            table.issues.append(Issue("decide", "barcode_short",
                                      f"Barcodes shorter than the usual {usual} digits: Excel may have removed their leading zeros.",
                                      column="Barcode", rows=[n for n, _ in short], examples=[b for _, b in short][:10],
                                      suggestion={"pad_barcodes": usual}))


# ---------------------------------------------------------------- fix


def column_index(table: Table, heading: str) -> int | None:
    """A column by its heading in the file or by its back-office name."""
    index = next((i for i, h in enumerate(table.headings) if h == heading), None)
    if index is None:
        fid = next((f for f, (lbl, _) in FIELDS.items() if lbl == heading), None) or ALIASES.get(norm_heading(heading))
        index = table.col(fid) if fid else None
    return index


def apply_decisions(table: Table, data, decisions: dict) -> None:
    replace = decisions.get("replace", {})
    for heading, mapping in replace.items():
        index = column_index(table, heading)
        if index is None:
            sys.exit(f'decisions: no column "{heading}"')
        for _, v in data:
            if v[index] in mapping:
                v[index] = mapping[v[index]]
    for edit in decisions.get("set", []):
        index = column_index(table, edit["column"])
        hits = [v for n, v in data if str(n) == str(edit["row"])]
        if index is None or not hits:
            sys.exit(f"decisions: no cell {edit['column']} on row {edit['row']}")
        for v in hits:
            v[index] = str(edit["value"])
    if decisions.get("year"):
        yc = table.col("model_year")
        if yc is None:
            table.headings.append("Model year")
            yc = len(table.headings) - 1
            table.fields["model_year"] = yc
            for _, v in data:
                v.append("")
        for _, v in data:
            if v[yc]:
                continue
            if decisions["year"] == "from-names":
                seasons = row_seasons(table, v)
                if len(seasons) == 1:
                    a, b = next(iter(seasons))
                    v[yc] = f"{a % 100:02d}/{b % 100:02d}"
            else:
                v[yc] = str(decisions["year"])
    pad_to = decisions.get("pad_barcodes")
    bc = table.col("barcode")
    if pad_to and bc is not None:
        for _, v in data:
            if v[bc].isdigit():
                v[bc] = v[bc].zfill(int(pad_to))
    drop = {str(n) for n in decisions.get("drop_rows", [])}
    data[:] = [(n, v) for n, v in data if str(n) not in drop]


def write(table: Table, data, out: Path, title: str | None = None) -> None:
    names = {i: FIELDS[f][0] for f, i in table.fields.items() if f not in EXTRA_FIELDS}
    multi = {i for i, h in enumerate(table.headings) if field_of(h) in MULTI_COLUMN_FIELDS - {"barcode"}}
    keep = sorted(set(names) | multi | table.keep)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = re.sub(r"[\\/?*\[\]:]", " ", title or table.sheet)[:31]
    ws.append([names.get(i, table.headings[i]) for i in keep])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for _, values in data:
        ws.append([values[i] or None for i in keep])
    for col, i in enumerate(keep, start=1):
        letter = col_letter(col - 1)
        for cell in ws[letter][1:]:
            cell.number_format = "@"
        width = max([len(str(ws.cell(1, col).value or ""))] + [len(v[i]) for _, v in data[:500]])
        ws.column_dimensions[letter].width = min(max(width + 2, 10), 60)
    ws.freeze_panes = "A2"
    wb.save(out)


# ---------------------------------------------------------------- output

ORDER = {"blocking": 0, "decide": 1, "fixed": 2, "info": 3}
TITLES = {"blocking": "Blocking", "decide": "To decide", "fixed": "Fixed automatically", "info": "Information"}


def summary(table: Table, data, key: str, mode: str) -> dict:
    kc = table.col("model_reference" if key == "reference" else "model_name")
    return {
        "file": table.source.name,
        "sheet": table.sheet,
        "header_row": table.header_row,
        "rows": len(data),
        "models": len({v[kc] for _, v in data if v[kc]}) if kc is not None else None,
        "key": key,
        "mode": mode,
        "columns": {table.label(i): role(table, i) for i, h in enumerate(table.headings) if h},
        "issues": [i.as_dict() for i in sorted(table.issues, key=lambda i: ORDER[i.severity])],
    }


def role(table: Table, index: int) -> str | None:
    for fid, i in table.fields.items():
        if i == index:
            return FIELDS[fid][0] + (" (not imported, used by the fix)" if fid in EXTRA_FIELDS else "")
    if index in table.barcodes:
        return "Barcode (one unit each)"
    if index in table.keep:
        return "kept as is"
    fid = field_of(table.headings[index])
    return FIELDS[fid][0] if fid in MULTI_COLUMN_FIELDS else None


def print_text(result: dict) -> None:
    print(f"{result['file']} — sheet \"{result['sheet']}\", headings on row {result['header_row']}")
    print(f"{result['rows']} data rows, {result['models']} distinct models by {result['key']}\n")
    print("Columns:")
    for heading, fid in result["columns"].items():
        print(f"  {heading!r:40} -> {fid or '(not used: left out)'}")
    by = defaultdict(list)
    for issue in result["issues"]:
        by[issue["severity"]].append(issue)
    for severity in ORDER:
        if not by[severity]:
            continue
        print(f"\n{TITLES[severity]}:")
        for issue in by[severity]:
            print(f"  - [{issue['code']}] {issue['message']}")
            if issue.get("rows"):
                more = f" (+{issue['rows_total'] - 50} more)" if issue.get("rows_total") else ""
                print(f"    rows: {', '.join(map(str, issue['rows'][:15]))}{' ...' if len(issue['rows']) > 15 else ''}{more}")
            for ex in issue.get("examples", [])[:5]:
                print(f"    e.g. {json.dumps(ex, ensure_ascii=False)}")
    if not result["issues"]:
        print("\nNo problem found.")


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="command", required=True)
    for name in ("check", "fix"):
        s = sub.add_parser(name)
        s.add_argument("file", type=Path)
        s.add_argument("--key", choices=["reference", "name"], default="reference")
        s.add_argument("--mode", choices=["both", "models"], default="both")
        s.add_argument("--sheet", help="read only this sheet (by default, every sheet holding catalog data)")
        s.add_argument("--json", action="store_true")
        s.add_argument("--map", action="append", default=[], metavar="HEADING=FIELD",
                       help='use this column for this field (id, back-office name, "keep" or "ignore")')
        if name == "fix":
            s.add_argument("-o", "--output", type=Path)
            s.add_argument("--decisions", type=Path)
            s.add_argument("--split-by", help='one file per group: "sheet", "size-family" or a heading of the file')
    args = p.parse_args(argv)

    mapping = {}
    for item in args.map:
        heading, _, name = item.rpartition("=")
        fid = "keep" if name.strip() == "keep" else field_id(name)
        if not heading or not fid:
            sys.exit(f'--map "{item}": expected "<heading>=<field>", fields: ' + ", ".join(FIELDS) + ", keep, ignore")
        mapping[heading.strip()] = fid

    table = load(args.file, args.sheet)
    detect_fields(table, mapping)
    guess_fields(table, args.key, args.mode)
    heading_checks(table)
    data = check(table, args.key, args.mode)

    if args.command == "fix":
        out = args.output or args.file.with_name(args.file.stem + "-dtc.xlsx")
        if out.resolve() == args.file.resolve():
            sys.exit("The output must be a new file: the source is never overwritten.")
        out.parent.mkdir(parents=True, exist_ok=True)
        if args.decisions:
            apply_decisions(table, data, json.loads(args.decisions.read_text()))
        if args.mode == "both" and (table.col("quantity") is not None or len(table.barcodes) > 1):
            data = expand_quantities(table, data)
        if args.split_by:
            key_of = split_key(table, args.split_by)
            groups = defaultdict(list)
            for n, v in data:
                groups[key_of(n, v)].append((n, v))
            for group, rows in groups.items():
                target = out.with_name(f"{out.stem}-{slug(group)}{out.suffix}")
                write(table, rows, target, title=str(group))
                table.issues.append(Issue("info", "written", f'{len(rows)} rows of "{group}" written to {target}'))
        else:
            write(table, data, out)
            table.issues.append(Issue("info", "written", f"{len(data)} rows written to {out}"))

    result = summary(table, data, args.key, args.mode)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print_text(result)
    return 1 if any(i.severity == "blocking" for i in table.issues) else 0


if __name__ == "__main__":
    sys.exit(main())

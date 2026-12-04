---
name: dtc-catalog-import
description: Checks and fixes an Excel file of models and articles (products and equipments) before it is imported into the Digital Test Center back office. Finds what makes an import go wrong (rows above the headings, several sheets, several product types in one file, quantities instead of one row per article, spelling variants of one model, a reference carrying several names, barcodes mangled by Excel, duplicated barcodes, merged cells) and produces corrected .xlsx files with a report. Use when someone shares a catalog, product list, equipment or article list, stock file or barcode file to import into Digital Test Center, or asks why such an import gave duplicated or missing models.
---

# Digital Test Center catalog import

Help a Digital Test Center customer get a file of **models** (products) and **articles** (equipments, one per physical item) that the back office imports correctly. The original file is never changed: corrected files are written next to it.

Read [reference/format.md](reference/format.md) before giving advice on the format: it is the source for every rule below.

## Workflow

1. **Get the file.** Ask for the `.xlsx` if none was shared. A `.csv` is converted by the script; ask for an `.xls`, `.numbers` or `.ods` to be saved as `.xlsx` first.
2. **Ask two questions**, unless the user already said:
   - Does the import create **models and articles** (one row per article, usually with barcodes) or **models only**? Use `--mode both` or `--mode models`.
   - Which **unique key** will they choose on the matching screen: the **model reference** (recommended when every model has one) or the **model name** (the back-office default)? Use `--key reference` or `--key name`.
3. **Check:**
   ```bash
   python3 scripts/dtc_catalog.py check FILE --key reference --mode both
   ```
   The script needs `openpyxl` (`pip install openpyxl`). Add `--json` to read every detail, including the suggested decisions. It reads every sheet that holds catalog data; `--sheet NAME` reads one only.
4. **Confirm the columns.** Brand exports rarely use our headings: the script recognises them by name, then by content (a unique code on every row is a barcode, a repeated code is a model reference, a "serial number" that repeats is a model reference too). Show the user the *Columns* list and every `guessed_column`, and fix any wrong one with `--map "<heading>=<field>"` (`model_name`, `model_reference`, `model_year`, `barcode`, `size`, `color`, `serial_number`, `sku`, `comment`, `quantity`, `category`), `--map "<heading>=keep"` for a custom field, or `--map "<heading>=ignore"`. Only the columns used are written: say so when the file holds other data, personal data above all.
5. **Report** in the user's language, in their words (*model* and *article*), grouped by severity:
   - **Blocking**: the import would fail or create a wrong catalog.
   - **To decide**: the script cannot know the right answer.
   - **Fixed automatically**: what `fix` changes on its own.
   Quote the rows (`Sheet!row` when the file has several sheets) and values the script gives. For a long list, give the count and a few examples.
6. **Ask the decisions**, one topic at a time:
   - **Product types.** Digital Test Center imports one product type at a time. When the sizes or a category column mix product types, or the sheets hold different products, propose one file per group with `--split-by size-family`, `--split-by sheet` or `--split-by "<category heading>"`, and name the groups to the user.
   - **Spelling variants and conflicts.** Propose the most frequent value and let the user confirm or choose. Never pick silently.
   - **Barcodes** that are damaged, too short, duplicated or carry stray characters: only the user can give the right value.
   - **Model year.** A model is found again only with exactly the same year, so the year must be written one way and agree with the season in the names. Ask which form the brand uses (`2026` or a season such as `26/27`) when the file mixes them; `year_formats` suggests the replacements to that form. When the file has no year, ask whether to add one: from the season of each name, or the same for every row.
7. **Fix:**
   ```bash
   python3 scripts/dtc_catalog.py fix FILE --key reference --mode both --decisions decisions.json [--split-by ...] -o FILE-dtc.xlsx
   ```
   `decisions.json` holds the user's answers. `replace` changes a value in a whole column, `set` changes one cell, `drop_rows` removes rows, `pad_barcodes` adds the leading zeros Excel removed, `year` fills the empty years (`"from-names"` takes the season written in each name). Columns are named by their heading in the file or their back-office name; rows by the id the report gives.
   ```json
   {
     "replace": {"Model name": {"HI SPEED 120": "Hi-Speed 120"}},
     "set": [{"row": "Skis!7", "column": "Barcode", "value": "2000000000014"}],
     "drop_rows": ["Skis!12"],
     "year": "from-names",
     "pad_barcodes": 13
   }
   ```
8. **Check each corrected file again** and share it with a short summary of what changed and what is left. Remind the user to choose, on the matching screen, the same unique key and the product type of each file.

## What the fix does on its own

- Keeps the catalog sheets, gathered on one sheet, and removes the rows above the headings, the rows of totals and the barcodes not given to an item yet.
- Writes only the columns Digital Test Center uses, plus the ones kept with `--map`.
- Writes **one row per article** when the file has a quantity column, giving each unit its own barcode when the file lists them in several columns (`Barcode 1`, `Barcode 2`...), then removes the quantity column.
- Renames recognised headings (English, French, German...) to the back-office field names (`Model name`, `Model reference`, `Barcode`...); unknown headings, such as custom fields, are kept as they are.
- Unmerges merged cells and copies their value onto every row they covered.
- Trims cells, collapses repeated spaces, removes non-breaking and invisible characters.
- Writes barcodes as text without spaces or a trailing `.0`.
- Normalises reference alias separators to commas.
- Applies the user's decisions, then writes one file, or one per group with `--split-by`.

It does **not** invent data: a damaged barcode, a missing reference or a season used as a year stays reported until the user gives the right value.

## Limits

- The script reads the file only; it does not know the models already in the back office. A key that matches an existing model reuses it: say so when the brand already has a catalog.
- Size families are a hint, not a proof: lengths of 60 and more, numbers under 60 and letter sizes. Confirm the product types with the user before splitting.
- This skill does not upload anything to Digital Test Center.

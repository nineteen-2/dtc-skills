# Models and equipments import: expected file

This page describes the file the Digital Test Center back office reads when a brand imports its **models** (products) and **equipments** (the physical items, one per barcode). It explains how each column is read, so that a file can be checked before it is uploaded.

## File

- One `.xlsx` file. Other formats (`.xls`, `.csv`, `.numbers`, `.ods`) are refused at upload: save the file as an Excel workbook first.
- The **first sheet** is the one shown on the matching screen. Keep the data on a single sheet and remove the other sheets.
- **One product type per file.** The import creates every new model with the single product type chosen in the form (skis, boots, jackets...). A file mixing skis and boots gives boots typed as skis.
- **Row 1 holds the headings.** Titles, logos, notes or blank rows above the headings shift everything: the back office then reads the title as headings.
- **One row per equipment** when equipments are imported (a model with 12 sizes takes 12 rows, repeating the model columns). When only models are imported, one row per model.
- Every value is read as text and trimmed. Formulas are read through their last computed value.
- Merged cells only keep their value in the first cell: the other rows of the merge are read as empty.

## Headings and matching

After the upload, the back office shows a **matching screen**: for each field below, the user chooses which column of the file goes into it. The headings therefore do not need an exact spelling, but they must be:

- **present and unique**: the headings are turned into keys (lowercase, accents and punctuation replaced by `_`). Two headings that give the same key, such as `Size` and `size `, collide and one of them is lost;
- **clear enough to choose from**: using the names below avoids mistakes on the matching screen.

## Model fields

| Field | Suggested heading | Rules |
| --- | --- | --- |
| Model name | `Model name` | Text. Required to **create** a model. |
| Model reference | `Model reference` | Text. The reference of the **model**, shared by all its sizes and colors: not the SKU of one variant. |
| Model reference aliases | `Model reference aliases` | Other references of the same model, separated by commas. |
| Model year | `Model year` | Free text, compared exactly: `2026`, or a season such as `26/27`. Use one form for the whole brand. When this column is matched, a model is only found again with the **same year**. |
| Model description | `Model description` | Text, one column per language. Line breaks are kept. |
| Link to model page | `Link to model page` | URL, one column per language. |
| Model images (URL) | `Model images` | One or more `https://` URLs per cell, separated by spaces, line breaks, `;` or `|`. Several columns can be matched. |

## Equipment fields

| Field | Suggested heading | Rules |
| --- | --- | --- |
| Barcode / QR Code | `Barcode` | Unique per equipment. Spaces are removed. Leave the column out to let Digital Test Center generate the barcodes. |
| Size | `Size` | Text. |
| Color | `Color` | Text. |
| Serial number | `Serial number` | Text. |
| Reference / SKU | `SKU` | The reference of this **variant** (size and color). |
| Comment | `Comment` | Text. |

Custom fields (metafields) defined by the brand can also be matched; they are read as trimmed text.

## How rows become models

The user chooses a **unique key** on the matching screen: the **model name** (the default) or the **model reference**. For each row:

1. A row whose key cell is empty or `0` is **skipped**, silently.
2. The back office looks for an active model of the brand whose key equals the cell, exactly (case, spaces and dashes count). With the reference as key, the reference aliases also count. When the year column is matched, the year must match too.
3. If no model is found, a model is created from this row (unless the import only updates). **The next rows with the same key reuse this model: their name, year and description are ignored.**
4. Each row then creates or finds one equipment, by barcode.

## Known problems

These are the mistakes that most often give a wrong catalog after an import that looked successful.

| Problem | Effect | What to do |
| --- | --- | --- |
| Spelling variants of one model (`Hi-Speed 120`, `HI SPEED 120`, `Hi Speed  120`) | One model per spelling | Pick one spelling and use it everywhere. |
| One reference with several names | Only the first name is kept; the other rows silently join it | Fix the reference or the names. |
| One name with several references | With the name as key, different models are merged into one | Use the reference as key, or tell the models apart in their names. |
| A variant SKU in the model reference column | One model per size or color | Put the SKU in `SKU` and the shared model reference in `Model reference`. |
| Barcodes turned into numbers by Excel (`1.23457E+12`, lost leading zeros) | Wrong or duplicated barcodes, impossible to scan | Format the column as text before typing or pasting barcodes. A barcode shown in scientific notation is lost and must be retyped from its source. |
| The same barcode on two rows | The second row is ignored as "already existing": one equipment is missing | Each equipment needs its own barcode. |
| A barcode already used by another brand | The row fails | Check the barcode; it may belong to equipment already registered elsewhere. |
| Years written in several forms (`26/27`, `2026/27`, `2026-2027`) | Each form becomes its own model | Use the form the brand already uses, on every row. |
| Plain years mixed with seasons (`2026` next to `26/27`) | `2026` can stand for 25/26 or 26/27: models split or join the wrong ones | Choose one form, then the value of each row. |
| A season whose years do not follow each other (`26/28`), or a year far from today | A typing slip, and a model on its own | Correct the year. |
| A year that disagrees with the season written in the name (`Glacier 88 25/26` with `26/27`) | A model filed under the wrong season | Correct the name or the year. |
| No year, while the names carry the season | Models of different seasons are mixed up | Add the year, taken from the names or the same for every row. |
| A season Excel turned into a date | `26/27` read as 26 July, for example | Format the column as text and type the year again. |
| Empty key cells (merged cells, cells left blank under the first row of a model) | Rows skipped without warning | Fill the model columns on every row. |
| Double spaces, non-breaking spaces, invisible characters | Values that look identical but are not | Clean the cells. |
| Rows of totals or notes under the data, even when the word "total" sits in another column | Junk models, and quantities counted twice | Remove them. |
| Exports from a rental or stock system, with dozens of columns (status, location, customer, first name...) | A confusing matching screen, and personal data sent for nothing | Keep only the columns of the fields above. |
| A "serial number" column that holds the model code (the same value on many rows) | Every unit gets a wrong serial number, and the model reference is missing | Use that column as the model reference. |
| Barcodes with stray characters (`A123456=`, `A123457(`), often typing or scanner slips | The label on the item does not match | Correct them from the label. |
| A reference glued to another code (`GL8820000000123`) | One model more, with one item | Correct the reference. |
| Barcodes ordered but not given to an item yet | Empty models or failed rows | Leave them out until they are stuck on an item. |
| A quantity column (`Glacier 88`, size 171, quantity 4) | One equipment instead of four: the back office has no quantity | Write one row per unit. Barcodes and serial numbers belong to one unit only. |
| Data spread over several sheets | Only the first sheet is read | Gather the rows on one sheet, or make one file per sheet when they hold different product types. |
| Several product types in one file, often visible in the sizes (lengths in cm next to `S`/`M`/`L` or shoe sizes) | Every model gets the product type chosen in the form | Make one file per product type. |

# Product Catalogue Updater

A Python script that updates the Product Excel using the Farmer Extract Excel.

- **Sale Price**: `price` column is overwritten with the farmer's Sale Price
- **MRP**: `mrp_price` column is overwritten with the farmer's MRP
- **Stock**: delivered quantity is added to `stock` (see the note on packs below)

Every other cell in the product file is left exactly as it was.

## Output

Running the script creates two files in the `output` folder:

1. **Product Details XL - Updated.xlsx**: the updated product file.
2. **Update Report.xlsx**: a report with these sheets:
   - *Summary*: counts and run details
   - *Updated*: old and new price, MRP and stock for every updated product
   - *Manual Review*: products that need a human decision, with the likely candidates
   - *Unmatched Products*: farmer products that are not in the catalogue (new/additional products)
   - *Data Issues*: errors and warnings found in the data

### Result on the given files

| Farmer product | Result | Catalogue row | What changed |
|---|---|---|---|
| Palak | Matched to "Palak / Spinach - Natural" | 89 | stock 990 to 1035 (price/MRP same) |
| Yellow Capsicum | Matched to "Yellow Capsicum - Natural", 250 gm pack | 517 | price 69 to 55, MRP 70 to 55, stock 0 to 8 |
| Raw Banana | Matched to "Raw Banana (For Curry) - Natural" | 527 | price 25 to 21, stock 1 to 5 |
| Papaya | Matched to "Papaya" (950-1050 gm piece) | 522 | stock 3 to 8 |
| Rose Apple | Manual review: the product exists, but the catalogue has 500 gm and 1 kg packs and the farmer sent 250 gm packs | 68 / 69 | nothing |
| Cauliflower, 1 pc | Not in catalogue | - | nothing |
| Lettuce Green | Not in catalogue | - | nothing |
| Mint Leaves | Not in catalogue | - | nothing |
| Beetroot Ooty | Not in catalogue | - | nothing |

Some catalogue names look close but are different products, so they are **not** matched:

- Mint Leaves vs "Bay Leaf"
- Beetroot Ooty vs "Kanji Drink (Beetroot)"
- Beetroot Ooty vs "Snack Cucumber (From Ooty)"

## How to run

Python 3.10 or newer is needed.

**Easy way (Windows):** keep both Excel files in the `input` folder and double-click `run.bat`. The first time, it creates a virtual environment and installs the libraries.

**From the terminal:**

```
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python update_catalogue.py --products "input/Product Details XL.xls" --farmer "input/Farmer Extract XL.xls"
```

Optional arguments:

- `--out-dir` : output folder (default `output`)
- `--dry-run` : only creates the report and does not change the product file
- `--stock-mode packs` or `--stock-mode delivered` : how stock is added (explained below)
- `--config` / `--mappings` : use a different config or mapping file

**To run the tests:**

```
.venv\Scripts\python -m unittest discover -s tests -v
```

## Approach

### Reading the files

- The given `.xls` files are actually `.xlsx` inside, so the script checks the file content instead of trusting the extension. Real old `.xls` files also work.
- Column positions are not fixed in the code. The script searches for the header row by name, and the accepted header names are listed in `config.json`. For example, "Delivered Qnty", "Delivered Quantity" and "Delivered Qty" are all accepted. So if the farmer sends a file with columns in a different order, it still works.
- Numbers like "₹29" or "1,250" are cleaned. Blank or text values are reported instead of crashing the script.

### Product matching

Matching is done in two steps.

**Step 1: find the product by name.** Both names are first cleaned:

- converted to lowercase;
- common words like Natural, Organic and Fresh are removed;
- plurals are made singular (leaves becomes leaf);
- Hindi or local names are converted using a small synonym list (pudina = mint, shimla mirch = capsicum, chukandar = beetroot, etc.);
- names with a `/` are treated as alternative names, so "Palak / Spinach" can match either "Palak" or "Spinach".

Then the words are compared, with RapidFuzz used to allow spelling mistakes. Word order does not matter, so "Capsicum Yellow" and "Yelow Capsicam" both match "Yellow Capsicum".

Each important word has to be found in the other name. Because of this, "Yellow Capsicum" will not match "Red Capsicum".

Score rules:

- 0.85 or more with one clear winner: matched automatically
- 0.85 or more, but two products are very close (for example just "Banana"): sent to manual review
- between 0.60 and 0.85: sent to manual review
- below 0.60: reported as unmatched / additional product

**Step 2: find the correct pack size.** One product can have many rows (250 gm, 500 gm, 1 kg...), so the farmer's Pack Size and Unit are converted (0.25 kg = 250 gm) and compared with each row's quantity and unit.

For Papaya, the catalogue unit is "Piece" but the description says "950 - 1050 gm", so a 1 kg pack matches that row. If no row matches, or more than one does, the product goes to manual review rather than being guessed. This is why Rose Apple was flagged.

### Stock and packs

The catalogue stock is the number of packs available. The farmer file gives the delivered quantity in kg, and has its own "Count of Pack" column (Delivered / Pack Size).

So by default the script adds packs. Yellow Capsicum is 2 kg in 0.25 kg packs, which gives 8 packs added to the 250 gm row. For all the other products the pack size is 1, so it makes no difference there.

If the plain delivered quantity should be added instead, use `--stock-mode delivered`.

### Data checks

| Problem | What the script does |
|---|---|
| Sale price is higher than MRP | Prices are not updated; shown as an error |
| Price is missing | The old price is kept; shown as a warning |
| Price is not a number, or is 0 or less | That field is not updated; shown as an error |
| Delivered quantity is missing, negative or text | Stock is not changed |
| Delivered is more than ordered | Warning |
| Cost per pack is more than the sale price | Warning (possible loss) |
| Price changes by more than 50% | Warning (the limit can be changed in the config) |
| Same product appears twice in the farmer file | Stock is added for both lines and the last price is used; warning |

The catalogue itself is also checked, and these are reported only, never changed:

- existing price higher than MRP
- duplicate item codes
- rows with no product name

The catalogue has some duplicate `product_id` values. Because of this, updates are done using the Excel row number and not the product id.

### Making sure nothing else changed

After saving, the script opens the original and the updated file again and compares every cell. If anything other than the price, MRP and stock cells being updated has changed, it stops with an error. For the given files, 11,452 cells were checked.

### Reusing for new files

- **Settings:** thresholds, header names, synonyms and the stock mode are in `config.json`, so the code doesn't need changing.
- **Manual mapping:** after checking the Manual Review sheet, a decision can be saved in `manual_mappings.csv`. For example `Rose Apple,MAP,22000,approved` maps the product, and `Mint Leaves,IGNORE,,` skips it. These rules are applied every time the script runs, so the same product doesn't need to be reviewed again.

## Tools used

- Python 3.13
- **openpyxl**: reads and writes the Excel files and keeps the formatting
- **RapidFuzz**: fuzzy text matching
- **xlrd**: support for old `.xls` files
- **unittest**: tests

## Files

```
update_catalogue.py        main script (run this)
catalogue_updater/
    io_excel.py            opening files, finding the header columns
    normalize.py           cleaning numbers, units, pack sizes and names
    matcher.py             name matching and pack size selection
    updater.py             main flow: read, match, check, update, verify
    report.py              creates the report Excel
config.json                settings
manual_mappings.csv        manual match decisions
tests/test_updater.py      tests
run.bat                    one-click run on Windows
input/                     input Excel files
output/                    updated Excel and report
```

## Limitations

- The synonym list only has common names. A new local name might need to be added to `config.json`.
- If the product file is an old binary `.xls`, the output is saved as `.xlsx` with all the values, but the cell formatting is not kept.
- Matching is based on words. If a product has a completely different name in the catalogue, it needs one entry in `manual_mappings.csv`.

# Invoice Consolidator

Open `index.html` in Chrome or Edge (double-click). There is no install and no server. The invoice is processed in the browser and never leaves the computer.

1. Drop the commercial invoice (`.xlsx`) on the page.
2. Check which lines will be combined.
3. Click **Download consolidated invoice**.

Columns and the header row are detected automatically. If something needs fixing (a column under a name the tool doesn't recognize, or the FDA/manufacturer/UOM rules), open **Settings** at the bottom. Settings opens by itself when the tool can't find the HTS column.

## Starting the tool
- **Double-click `Start Invoice Consolidator.bat`.** It starts the local helper (`server.py`, Python standard library only) and opens **http://localhost:8765**. Keep its window open while you work. This is needed for FDA product codes.
- Opening `index.html` directly still works for everything except FDA product codes.

## FDA product codes (FDA Product Code Builder API)
1. **One-time setup:** in the tool, open **Settings › FDA Product Code Builder**, enter your FDA API user (`Authorization-User`) and key (`Authorization-Key`), and click **Save and test**. They are stored on this computer only, in `%APPDATA%\InvoiceConsolidator\fda-credentials.json`, never in this folder. FDA's server doesn't accept calls from web pages, so the local helper makes the calls and adds the credentials. The helper only listens on this computer, only relays FDA's documented endpoints, and only answers the tool itself.
2. **Which lines:** the **FDA product codes** panel lists products whose HTS number falls in an area FDA usually regulates (food and drinks, tobacco, drugs and vitamins, cosmetics, medical devices, radiation-emitting electronics, food-contact articles), plus any line that already has an FDA code on the invoice. Tick or untick **FDA** to change that per product.
3. **Find code:** searches FDA's product list with the product's description. Results from FDA industries that fit the HTS area come first; for example, tableware brings up *Cups, Mugs (Foodware…)* before orthopaedic ceramics. Pick the product, then the **subclass** and **process indicator**; only combinations FDA lists for that product are offered. The 7-character code is assembled (industry + class + subclass + process indicator + product), and **Use this code** applies it. Other uncoded products with the same HTS get the same code; change them if needed.
4. Codes typed in, or already on the invoice, are checked with FDA (**✓ valid** / **✗ invalid**).
5. **On the invoice:** codes go into the invoice's FDA product code column if there is one; otherwise a **FDA PRODUCT CODE** column is added after the table (after HTS CODE, before the weights). Lines combine only when their FDA codes match, unless the FDA rule is switched off in Settings.

The FDA flag is a guide based on the HTS number, not FDA's official per-HTS flags. Check it for anything borderline.

## Packing list → net and gross weight columns
Drop the invoice and its packing list together (select both files), or click **Add packing list** after opening the invoice. If the invoice workbook has a packing-list sheet of its own, that sheet is used automatically.

- The packing list's table is found by its **NET WEIGHT** / **GROSS WEIGHT** columns. A single "Total Weight" column is treated as net weight. The unit comes from the header (KG or LB).
- Packing-list lines are linked to invoice lines **in order** when both have the same number of lines and the descriptions, marks or quantities agree. Otherwise they are linked by content: description, carton marks, quantity and HTS code.
- **Mixed cartons:** when several items share one carton and the gross weight is given once (on the first line, or in a cell merged over the carton's lines), it is split across the items in proportion to their net weight. The total stays the same.
- If the packing list gives gross weight only as a total ("Total Gross Weight: 6124.7 kg"), that total is split across the lines by net weight, and the tool says so.
- After consolidation, each combined line gets the **sum** of its lines' weights. Two columns, `NET WEIGHT (KG)` and `GROSS WEIGHT (KG)`, are added in the first empty columns right of the line-item table. They use the table's header and cell styles, and the TOTAL row gets `SUM` formulas. Nothing on the invoice is moved or overwritten. The print area is widened to include them.
- The result reports any invoice line without a packing-list match (its weight cells stay empty), any packing-list line that matched nothing, and whether the written totals equal the packing list's.
- If the invoice already has both weight columns, no new columns are added.

## HS codes vs HTS numbers
- **Line has a 10-digit HTS number:** it is used directly.
- **Line has a 4-digit heading or a 6- or 8-digit HS code:** a **Classify HS codes** table appears first, with one row per distinct product (same code and description). It lists every US 10-digit HTS line under that code:
  - If only one US line exists (e.g. 8471.30 → 8471.30.0100), it is filled in automatically.
  - Otherwise the best keyword match against the product description is pre-selected. Check it, change it if needed, and tick **I have checked the HTS numbers above**. Download stays disabled until you do.
  - **Suggest with AI** (optional): paste an Anthropic API key and Claude (`claude-opus-5-5`) picks from the same candidate list, with a confidence level and a short reason. Only the product details and HS codes of those lines are sent; the key is kept in memory only. Server-side model fallback is enabled, so if Claude Opus 5.5 declines a request it is retried on a fallback model automatically.
  - Lines split by value ("valued not over $20 each") are decided from the line's unit price.
  - **Type it in:** every row has an **"or type HTS (10 digits)"** box. A typed number is checked against the US schedule. If it's valid it is used and marked *Chosen by you*; if not, the row says so.
  - If the seller's 6-digit subheading no longer exists in the US (e.g. **4421.90**, which the US split into 4421.91 bamboo / 4421.99 other), every US line under the 4-digit heading is offered. If even the heading is missing, the whole schedule is searched by the description.
  - 8-digit codes that aren't US subheadings (another country's tariff number) fall back to their first 6 digits.
- The chosen HTS number is written into the line's existing HS-code cell (e.g. `6109.10` → `6109.10.0012`). The column header and everything else stay as they are. Lines are then consolidated on that HTS number.
- A 10-digit number that isn't in the current US schedule is flagged as a warning.

The US schedule is bundled in `vendor/hts-data.js` (downloaded from hts.usitc.gov). USITC revises the HTS several times a year. To refresh it, run:

```
powershell -ExecutionPolicy Bypass -File tools\build-hts-data.ps1
```

Classification is the importer's legal responsibility. The tool narrows the choice to valid US lines, but the final number should be confirmed by someone qualified to classify the goods.

### No HS/HTS code at all
Lines without any code are classified from their description:
- **No HTS column:** the tool finds the line-item table by its description and quantity/amount columns. After consolidation it adds an **HTS CODE** column in the first empty column right of the table, styled like the table. If packing-list weights are added too, they go after it.
- **HTS column present but a cell is blank:** the classified number is written into that blank cell.
- The whole US schedule is searched with the description. Everyday invoice words are translated into tariff wording ("laptop" → *portable automatic data processing machines*, "polyester" → *synthetic fibers*, "incense" → *agarbatti*…), and the 40 best-matching 10-digit lines are offered. The best match is pre-selected and marked **Found from description: please check**.
- **Suggest with AI** works in two steps for these lines: Claude first names the likeliest 6-digit subheadings, then picks the 10-digit line from every US line under them. Classifying from a description alone is less reliable than from a seller's HS code, so this step is strongly recommended. Either way, the result must be reviewed.

If the invoice has no country-of-origin column but states it in the header block (e.g. `Country of Origin: INDIA`), that origin is used for every line.

## Rules
Lines are combined only when they have the same:
- 10-digit HTS number (`6109.10.0012`, `6109100012` and `6109 10 0012` count as the same number)
- country of origin
- currency (values in different currencies are never added together)
- FDA product code, manufacturer and unit of measure (on by default; each can be switched off)

Lines whose code can't be turned into a 10-digit HTS number are left as they are and listed as warnings.

## What changes in the file
Every line in a group is folded into the group's **first row**, and the other rows in the group are deleted. Nothing else in the workbook is touched.

| Column | In a combined line |
|---|---|
| Quantity, amount, weights, cartons | added up |
| Unit price | recalculated as total amount ÷ total quantity |
| Description, part no. and other text | distinct values joined with `; ` (if they are all the same, the cell is not changed) |
| Line number | renumbered 1…n |
| Key columns (HTS, origin, …) | not changed |

Rows that are not combined keep their values, formulas and formatting. When rows are removed, everything below them moves up the same way it does when you delete rows in Excel: total formulas such as `SUM(K10:K19)` become `SUM(K10:K15)`, and merged cells, signature images, print area, conditional formatting and references from other sheets move with them. After writing the file, the tool reads it back and checks that the quantity and value totals match the original.

## Tests
`test/fda-e2e.html` runs a live FDA check (open it at http://localhost:8765/test/fda-e2e.html with the helper running and credentials set). Open `test/run-tests.html` in a browser to run the engine tests, and `test/ui-smoke.html` to run the end-to-end UI check. `sample-invoice.xlsx` (10-digit HTS) and `sample-invoice-hs.xlsx` (6-digit HS codes) are demo invoices to try the tool on. `sample-packing-list.xlsx` is the packing list for `sample-invoice.xlsx`, including a mixed carton. Add `?file=sample-invoice-hs.xlsx` to the smoke-test URL to run it on the HS sample.

## Notes on what the tool reads and writes
- The line items end at the TOTAL row. Numbers below it (bank account, IEC no.) are never treated as items.
- A quantity or amount merged over several rows (one value for a mixed carton) is counted once.
- Rows that only continue an item's description (no HTS, quantity or amount) are removed together with their item. Their text is kept on the combined line.
- Two pieces of hidden or unsupported Excel metadata are dropped because Excel would refuse to open the file otherwise. These are the `_FilterDatabase` autofilter bookkeeping name, which Excel recreates, and conditional-formatting rules of types the library can't write, such as "highlight duplicate values". The result tells you when this happens.

## Limits
- Only `.xlsx` is supported. Save `.xls` or `.csv` files as `.xlsx` in Excel first. PDF invoices can't be edited in place.
- Macros (`.xlsm`) and charts may be dropped, because the library used to read and write the file doesn't keep them.

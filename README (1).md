# Zepto_Sales_Analysis.pbix — Full Analysis & Dataset Extract

I opened the `.pbix` file directly (it's a zip container — I extracted the Layout JSON for the report structure, and read the compressed data model to pull out the real table, its 6,412 rows, and the 4 live DAX measures). Everything below is extracted from your actual file, not inferred from a screenshot.

## ⚠️ Important finding: source data

The Power Query (M code) behind this report loads from:
```
Excel.Workbook(File.Contents("C:\Users\Chaos\Desktop\BlinkIT Grocery Data.xlsx"))
```
And the `Outlet Type` column still contains literal values like `"Blinkit mart type 1"`. This confirms the underlying data is the public **BlinkIT Grocery Sales** dataset — the report has been relabeled "Zepto Grocery Sales" / "Zepto" in the visuals and header text, but the source rows, column names, and outlet-type labels are unchanged from BlinkIT. Flagging this so you're aware before presenting or submitting it as original Zepto data.

## 1. Data model

**Table:** `Zepto Grocery Sales` — 6,412 rows × 12 columns, single flat table, no relationships (this is a one-table model).

| Column | Type | Notes |
|---|---|---|
| Item Identifier | text | e.g. `FDY49` — product code |
| Item Protein Content | text | `High Protein` (4,150 rows) / `Regular` (2,262 rows) — this is a renamed version of the original "Item Fat Content" field |
| Item Type | text | 16 categories, top 3: Fruits & Vegetables, Snack Foods, Household |
| Item Visibility | decimal | shelf visibility ratio |
| Item Weight | decimal | **1,036 nulls out of 6,412** — needs handling before analysis |
| Outlet Identifier | text | e.g. `OUT027` |
| Outlet Establishment Year | integer | 2011–2022 |
| Outlet Location Type | text | Tier 1 / Tier 2 / Tier 3 |
| Outlet Size | text | Small / Medium / High |
| Outlet Type | text | `Blinkit mart type 1/2/3`, `Grocery Store` |
| Sales | decimal | the core sales figure per row |
| Rating | integer | per-row rating, avg 3.89 |

## 2. DAX measures (extracted verbatim from the model)

```dax
TOTAL SALES = sum('Zepto Grocery Sales'[Sales])

AVG SALES = AVERAGE('Zepto Grocery Sales'[Sales])

NO OF ITEMS = COUNTROWS('Zepto Grocery Sales')

AVG RATING = AVERAGE('Zepto Grocery Sales'[Rating])
```

## 3. Field parameter: "Metrics"

The dashboard uses a **field parameter** (a calculated table) so a single slicer can switch which measure the main card displays:

```dax
Metrics = {
    ("TOTAL SALES", NAMEOF('Zepto Grocery Sales'[TOTAL SALES]), 0),
    ("AVG SALES", NAMEOF('Zepto Grocery Sales'[AVG SALES]), 1),
    ("NO OF ITEMS", NAMEOF('Zepto Grocery Sales'[NO OF ITEMS]), 2),
    ("AVG RATING", NAMEOF('Zepto Grocery Sales'[AVG RATING]), 3)
}
```
This is a nice technique worth reusing: instead of 4 separate cards, one card + one slicer lets the viewer toggle between metrics.

## 4. Report layout — 1 page, 27 visual objects

| # | Type | Title / Field | Notes |
|---|---|---|---|
| 3 | Card | Bound to `Metrics` field parameter | Main KPI card, switches via slicer |
| 5 | Slicer | `Metrics` | Controls which measure the card (3) shows |
| 6 | Donut chart | "Protein Content Details" — `Item Protein Content` × `TOTAL SALES` | |
| 7 | Card | `TOTAL SALES` | Secondary fixed card |
| 8 | Clustered bar | "Protein Content by Outlet" — `Outlet Location Type` × `Item Protein Content` × `TOTAL SALES` | |
| 11 | Bar chart | "Item Type" — `Item Type` × `TOTAL SALES` | |
| 13 | Line chart | "Outlet Establishment Year" — Month (date hierarchy) × `TOTAL SALES` | |
| 15 | Donut chart | "Outlet Size" — `Outlet Size` × `TOTAL SALES` | |
| 16 | Funnel | "Outlet Location" — `Outlet Location Type` × `SUM(Sales)` | |
| 18 | Slicer | `Outlet Location Type` | Filter panel |
| 19 | Slicer | `Outlet Size` | Filter panel |
| 20 | Slicer | `Item Type` | Filter panel |
| 1–2 | Textbox | "Zepto" / "10 Min Grocery Delivery" | Header branding |
| 21 | Textbox | "Filter Panel" | Section label |
| 22–26 | Image | icon/logo assets | Registered resource images (rating, filter, sales icons) |
| 0, 4, 9, 10, 12, 14, 17 | Shape | — | Decorative background panels/dividers |

Canvas size: **1400 × 800**, single page named "Page 1."

## 5. Quick data analysis

- **Total Sales:** ₹900,445.96 across all rows
- **Avg Sales per row:** ₹140.43
- **Row count (items sold):** 6,412
- **Avg Rating:** 3.89 / 5

**By outlet:**
- Tier 3 outlets lead sales (₹340,182), followed by Tier 2 (₹282,857) and Tier 1 (₹277,406) — despite Tier 1 having the fewest rows, all three tiers are fairly close, suggesting per-outlet efficiency rather than sheer count drives sales.
- Outlet sizes: Medium (2,865 rows) > Small (2,286) > High (1,261) — "High" size outlets are the rarest.
- `Blinkit mart type 1` dominates by volume (4,312 of 6,412 rows, ~67%); `Grocery Store`, `type 2`, and `type 3` are roughly even at 650–790 rows each.

**By item:**
- Top-selling categories by total sales: Fruits & Vegetables (₹134,937), Snack Foods (₹133,754), Household (₹98,543).
- High Protein items outnumber Regular items roughly 2:1 (4,150 vs 2,262).
- `Item Weight` is missing for 1,036 rows (16% of the dataset) — if you build a weight-based measure, use `AVERAGE` (which ignores blanks by default) rather than assuming 0.

## 6. Files in this package

| File | Contents |
|---|---|
| `zepto_grocery_sales_data.csv` | The real 6,412-row dataset extracted directly from the .pbix data model |
| `zepto_grocery_sales_data.xlsx` | Same data, Excel format |
| `README.md` | This file |

This is the actual data your dashboard is built on — clean, typed, ready to reload into Power BI or use elsewhere (e.g. `Get Data → Text/CSV`, or drop straight into a new `.pbix`).

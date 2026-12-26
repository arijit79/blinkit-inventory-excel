# Blinkit Quick-Commerce Inventory Tracker (Advanced Excel)

![Dashboard](dashboard.png)

By **Arijit Majumder** — fresher Data Analyst (MBA in Data Analytics, EIILM Kolkata). Learning portfolio project. This one is close to my real work: in my Devansh Retail (Toonyports) internship I built Excel/Power Query inventory trackers and Power BI inventory-ageing dashboards for marketplace stock. Here I rebuilt that same logic for quick commerce, where stockouts hurt in hours, not weeks.

**Business problem:** A dark store can lose sales today from empty shelves while cash sits locked in slow stock on the next shelf. Which lines need reordering now, and how much money is stuck in overstock?

**Tools:** Advanced Excel (formulas, conditional formatting, filters, COUNTIFS summary), CSV data layer.

## Key insights at a glance

| Metric | Value | What it means for the business |
|---|---|---|
| Store-SKU lines tracked | 180 (6 Kolkata dark stores × 30 SKUs) | Every store carries the same core range, so stores are directly comparable |
| Total stock value | ₹138.8 lakh | That is the cash sitting on shelves right now |
| Reorder lines (<2 days cover) | 60 lines = 33% | One-third of lines can stock out today/tomorrow |
| Lines under 1 day cover | 18 lines | These are same-day emergencies, not tomorrow's problem |
| Overstock lines (>5 days cover) | 31 lines | Slow stock crowding shelves |
| Value locked in overstock | ₹40.8 lakh (29% of stock value) | Almost a third of inventory cash is in lines that will not sell this week |
| Healthy lines (2–5 days) | 89 lines = 49% | Only half the range is in the safe zone |
| Average / median days of cover | 3.1 / 3.1 days | The average looks fine — the tails are the problem |
| Stores with most reorder lines | Howrah, New Town, Salt Lake — 12 each | Stockout risk is spread, not one bad store |
| Lowest average cover | Howrah, 2.76 days | Howrah is running leanest and will feel stockouts first |
| Highest stock value | Salt Lake, ₹31.5 lakh | Biggest store by value, yet still 12 reorder lines — value does not equal availability |

## Detailed findings

1. **Stockout risk is immediate and wide.** 60 of 180 lines (33%) have under 2 days of cover, and 18 lines are under 1 day. In quick commerce a stockout is not a delayed sale, it is a lost order and often a lost customer to a competitor app. Recommendation: the 18 sub-1-day lines get same-day replenishment or inter-store transfer; the full 60 go on today's purchase order.
2. **₹40.8 lakh is locked in overstock.** 31 lines above 5 days cover hold ₹40.8 lakh — 29% of all stock value — while reorder lines hold only ₹13.9 lakh. The business is simultaneously short of what sells and long on what does not. Recommendation: pause reordering on overstock lines, run bundle/discount pushes, and move excess to stores where the same SKU is in Reorder.
3. **No single "bad store" — the process is the problem.** Howrah, New Town and Salt Lake each have 12 reorder lines; Behala 10, Dum Dum 8, Garia 6. When three of six stores tie at the top, it is a replenishment-rule problem, not a store-manager problem. Recommendation: fix the reorder trigger centrally (order at 2.5 days cover, not when shelves look empty).
4. **Garia shows the opposite failure.** Garia has the fewest reorder lines (6) but the most overstock lines (8) and highest average cover (3.47 days). It is over-ordering to avoid stockouts. Recommendation: store-level cover targets, not one blanket order quantity.
5. **Salt Lake proves value ≠ availability.** Salt Lake holds the most stock value (₹31.5 lakh) and still has 12 reorder lines. Money is in the wrong SKUs. Recommendation: judge stores on reorder-line count and cover distribution, not stock value.
6. **High-value SKUs deserve tighter control.** Banana 1doz (₹9.4 lakh across stores), Bread (₹9.2 lakh), Soap 4pc (₹8.6 lakh) and Paneer 200g (₹8.4 lakh) carry the most value. A stockout or expiry hit on these lines costs the most. Recommendation: daily review for top-value SKUs, weekly for the tail.
7. **Average cover of 3.1 days hides both tails.** Median is also 3.1, which sounds healthy — until you see 33% under 2 days and 17% over 5. Recommendation: always report the distribution (Reorder / Healthy / Overstock counts), never just the average. This is the same lesson as inventory ageing in my internship.

## How I built this — step by step

### 1. Data source (honest note)
Clearly-labelled **realistic synthetic inventory snapshot**: 180 store-SKU lines across 6 Kolkata dark stores (Salt Lake, New Town, Howrah, Behala, Dum Dum, Garia), 30 SKUs per store. Columns: `store, sku, daily_sales_units, stock_units, days_of_cover, unit_cost, stock_value, status`. Not Blinkit's real data — but the structure and the decisions are exactly what a dark-store tracker needs, and every number here is computed from the included files.

### 2. Cleaning and checks
- Confirmed 180 rows, no missing values, no duplicates; every store has exactly 30 lines so store comparison is fair.
- Verified the two calculated fields by hand on sample rows: days of cover = stock ÷ daily sales; stock value = stock × unit cost.
- Checked status thresholds are consistent: Reorder <2 days, Healthy 2–5, Overstock >5. Counts: 60 / 89 / 31.

### 3. Excel workbook structure (`Blinkit_Inventory_Tracker.xlsx`)
Two sheets, deliberately simple so a store manager can use it without training:
- **Inventory sheet** (181 rows incl. header): Store, SKU, Daily Sales, Stock, Days of Cover, Unit Cost, Stock Value, Status.
- **Summary sheet**: headline numbers and per-store reorder counts, all formula-driven.

### 4. Formulas — exactly what I used
- Days of Cover (E2): `=IF(C2=0,0,D2/C2)` — stock divided by daily sales, with an IF guard so a zero-sales SKU does not throw a #DIV/0! error.
- Stock Value (G2): `=D2*F2` — stock units × unit cost.
- Status (H2): `=IF(E2<2,"Reorder",IF(E2>5,"Overstock","Healthy"))` — nested IF applying the 2-day and 5-day rules. Change stock or sales and the flag updates instantly; nothing is typed by hand.
- Summary total stock value: `=SUM(Inventory!G2:G181)`
- Reorder / overstock counts: `=COUNTIF(Inventory!H2:H181,"Reorder")` and the same for "Overstock".
- Average cover: `=AVERAGE(Inventory!E2:E181)`
- Per-store reorder lines: `=COUNTIFS(Inventory!A2:A181,"Salt Lake",Inventory!H2:H181,"Reorder")` — COUNTIFS with two criteria (store + status) is what turns a flat list into a store scorecard.
- Conditional formatting on Status (Reorder red, Overstock amber, Healthy green) and filters on Store/Status, so a manager filters "my store + Reorder" and gets today's action list in seconds.

### 5. Dashboard design choices
- The screenshot leads with the three numbers that force a decision: reorder lines, overstock value, total stock value.
- Store comparison chart so Howrah/New Town/Salt Lake tying at 12 reorder lines is visible, not buried in a table.
- Colour means the same thing everywhere: red = act today, amber = cash locked, green = fine. No decorative colours.

### 6. Validation
Recomputed totals from the CSV independently: stock value ₹1,38,82,005 (₹138.8 lakh), status counts 60/89/31, average cover 3.06 days. Workbook formulas and CSV agree.

## Files in this repo

| File | What it is |
|---|---|
| `dashboard.png` | Dashboard screenshot above |
| `Blinkit_Inventory_Tracker.xlsx` | Inventory + Summary sheets, all formula-driven |
| `data/blinkit_inventory.csv` | 180 store-SKU lines behind every number |
| `README.md` | This file |

## How to reproduce
1. Open `Blinkit_Inventory_Tracker.xlsx`. On Inventory, change any Stock or Daily Sales value — Days of Cover, Stock Value and Status recalculate immediately.
2. Filter Status = Reorder to see the 60 urgent lines; filter by your store for a store action list.
3. Check Summary: total value, reorder/overstock counts and per-store COUNTIFS update from the same data.
4. To rebuild from scratch: paste the CSV into a sheet, add the three formulas above in columns E, G, H, fill down, then build the Summary with SUM / COUNTIF / COUNTIFS / AVERAGE.

## Skills demonstrated
Advanced Excel formula design (nested IF, COUNTIF/COUNTIFS, SUM, AVERAGE), conditional formatting for operations use, inventory cover/ageing logic, working-capital thinking, designing a tracker a non-analyst manager can actually use.

## What I learned
Quick commerce inventory is a distribution problem, not an average problem — 3.1 days average cover sounded safe while a third of lines were about to stock out. I also learned to design for the user: my internship trackers only got used when a manager could filter to "my store, red lines" in two clicks. Formulas nobody opens help nobody.

## Limitations and next steps
- One snapshot, no time series — real replenishment needs sales trend, lead time and expiry dates (critical for milk/bread/paneer).
- Synthetic data with the same 30 SKUs per store; real assortments differ by store.
- No supplier lead-time or minimum-order logic yet. Next step: reorder quantity = (target cover − current cover) × daily sales, plus an expiry-risk flag for perishables.
- Next build: Power Query refresh so daily stock exports update the tracker in one click, like I did with marketplace trackers in my internship.

## 60-second interview explanation
"This is the inventory logic from my Devansh Retail internship, rebuilt for quick commerce. I tracked 180 store-SKU lines across 6 Kolkata dark stores in Advanced Excel. Every line calculates days of cover from stock and daily sales, flags Reorder under 2 days and Overstock above 5 with nested IFs, and values the stock. A COUNTIFS summary gives each store's reorder count. The finding: 60 lines stock out within 2 days while ₹40.8 lakh sits locked in overstock — the business is short of what sells and long on what doesn't. My recommendation was same-day transfer for the 18 sub-1-day lines and a central reorder trigger at 2.5 days cover."

## LinkedIn post draft (reach format)
60 of 180 SKU lines will stock out in under 2 days.

I built a Blinkit-style dark-store tracker in Advanced Excel — days of cover, reorder alerts, and ₹40.8 lakh locked in overstock, all formula-driven.

In quick commerce, is stockout or overstock the bigger killer?

#DataAnalyst #Excel #QuickCommerce

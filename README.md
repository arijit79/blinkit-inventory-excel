# Blinkit Quick-Commerce Inventory Tracker (Advanced Excel)

By **Arijit Majumder** — fresher Data Analyst (MBA Data Analytics, EIILM Kolkata). Learning portfolio project.

**Tools:** Advanced Excel (formulas, conditional formatting, filters), Power Query-style cleaning

**Data source:** Clearly-labelled realistic synthetic inventory snapshot (180 store-SKU lines, 6 Kolkata dark stores). Insights computed from included data.

![Dashboard](dashboard.png)

## Key insights
- 180 store-SKU lines across 6 Kolkata dark stores; total stock value ₹138.8 lakh.
- 60 lines (33%) have under 2 days of cover — stockout risk today/tomorrow.
- 31 lines are overstocked above 5 days of cover, locking ₹40.8 lakh of working capital.
- Worst store: Howrah with 12 reorder lines.
- Average days of cover across all lines: 3.1 days.

## Files
- `dashboard.png`
- `Blinkit_Inventory_Tracker.xlsx`
- `data/blinkit_inventory.csv`

## 60-second interview explanation
This is the same inventory-ageing logic I used in my Devansh Retail internship, rebuilt for quick commerce. Every line calculates days of cover from stock and daily sales, flags Reorder under 2 days and Overstock above 5, and values the stock. The summary sheet uses COUNTIFS per store so a manager sees stockout risk and locked capital in one view.

## LinkedIn post draft (reach format)
60 of 180 SKU lines will stock out in under 2 days.

I built a Blinkit-style dark-store tracker in Advanced Excel — days of cover, reorder alerts, and ₹40.8 lakh locked in overstock, all formula-driven.

In quick commerce, is stockout or overstock the bigger killer?

#DataAnalyst #Excel #QuickCommerce

# Sales Analysis with Advanced Excel Formulas (XLOOKUP, INDEX/MATCH, IFS)

[Українська версія](README.md)

A training project in Excel: 5,000 online store orders from January–February 2026 taken from a raw export to an interactive dashboard with KPI cards, charts and slicers. The calculations are done with formulas in Excel tables and with pivot tables.

![Dashboard](images/dashboard.png)

## What is in the file

| Sheet | Contents |
|---|---|
| `Data_Raw` | raw data as received: dates and numbers stored as text |
| `Data_Clean` | cleaned `SalesData` table with calculated columns |
| `Ref_Tables` | lookups: manager and target delivery time (SLA) for each region |
| `Pivot_Calc` | pivot tables and KPI formulas |
| `Dashboard` | KPI cards, charts, slicers |

## What was done

Cleaning. In the raw data, dates are stored as `dd/mm/yyyy` text, and prices, discounts and ratings are text as well. They were converted to real dates and numbers; otherwise Excel can neither sum them nor group them by month.

Calculated columns in the `SalesData` table:

- `revenue = quantity × price × (1 − discount)` and `Gross_Amount` before discount;
- an order code built with `CONCAT`, `TEXT` and `IFS`, e.g. `ORD-10001-01012026-S`;
- the region's target delivery time with `INDEX` + `MATCH` from the `Ref_SLA` lookup;
- the region's manager with `XLOOKUP` from the `Ref_Managers` lookup;
- a delay flag `IF(delivery_days > SLA_Target)`;
- an order size segment with `IFS`: up to 300 small, up to 1,500 medium, above that large.

All formulas reference table columns by name (`SalesData[revenue]`) rather than ranges like `O2:O5001`, so new rows are picked up automatically.

Pivot tables calculate revenue, average order value, order count and delay rate by month, category, manager and region. Slicers on the dashboard filter all charts at once.

## Results

| Metric | Value |
|---|---|
| Revenue | 5.11M |
| Orders | 5,000 |
| Average order value | 1,022 |
| Orders delivered late | 60.7% |

Electronics brings the most revenue (1.83M), Beauty the least (0.77M).

The share of late orders differs a lot by region: West 74%, East 65%, South 57%, North 47%. Before drawing conclusions about logistics, I checked where the gap comes from. Actual delivery time is the same in every region, about 6.1 days, from 1 to 11 days. The difference comes only from the target in the lookup table: 3 days for West, 6 for North. So here the "delay" metric measures how realistic the SLA is, not how delivery performs in a region. For West, the first question to the business is whether 3-day delivery is possible at all.

## About the data

The dataset is a training one and, judging by its distributions, generated: quantity, price, discount, delivery time and rating are all uniformly distributed. For example, the average customer rating is the same (2.97) for on-time and late orders, which does not happen in a real store. So the project shows Excel work rather than real business patterns. Analysis on real data is in my [olist-sql-audit](https://github.com/ShatunovaKateryna/olist-sql-audit) and [olist-bi-dashboard](https://github.com/ShatunovaKateryna/olist-bi-dashboard) projects.

## How to open

Excel 2021 or Microsoft 365: `XLOOKUP`, `IFS` and `CONCAT` do not work in older versions.

# Irish Property Prices in Excel (2024–2025)

An Excel workbook built on the official Property Price Register: 116,142 full-market-price sales (priced €10,000 to €10m) across Ireland's 26 counties in 2024 and 2025. Everything in the summary is a live formula, so it updates if the data changes.

![Average price by county](avg_price_2025.png)

## What's inside `irish_property_2024_2025.xlsx`

| Sheet | What it does | Excel skills |
|---|---|---|
| **Data** | One row per sale: date, year, county, region, price, new or second-hand. Filters and frozen header. | AutoFilter, number formats |
| **Regions** | County to region lookup table | Lookup table design |
| **Summary** | Sales count, average price, year-on-year change, sales over €500k and new-build share for every county | COUNTIFS, AVERAGEIFS, multi-condition criteria, % formats, bar chart |
| **Notes** | What each formula does, plus a PivotTable exercise | Documentation |

The region column uses `XLOOKUP`, with an `INDEX/MATCH` fallback so it works in older Excel versions too.

## Findings

- National average sale price rose from **€399,500 (2024) to €421,325 (2025)**, about +5.5%.
- **Dublin**: 18,436 sales in 2025, average €587,115, and 8,080 sales over €500k.
- **Longford** had the lowest 2025 average (€207,245). **Leitrim** (€220,229) rose +16.6%, behind only Cavan (+20.7%) and Laois (+19.6%).
- **Wicklow's average rose 5.0%.** An earlier version of this workbook showed a fall of 18.8%. That was wrong: one €388m bulk deal recorded in Wicklow in October 2024 inflated the 2024 average. Filtering out sales over €10m removes it.
- Dublin's 2025 median (€475,000) is still well below its average (€587,115), which shows how much expensive sales pull averages up.

## Limitations

- Averages are sensitive to a small number of very expensive sales; medians tell a steadier story.
- New-build prices in the register exclude VAT, so they're not directly comparable with second-hand prices.
- Only full-market-price sales priced €10,000 to €10m are included, the same rule as [irish-property-sql](https://github.com/smadhu6364-beep/irish-property-sql). This drops 142 sales over €10m (mostly blocks of apartments recorded as one price) and 37 under €10,000.

## Rebuild it

```bash
pip install pandas openpyxl matplotlib
python build_workbook.py
```

Needs `PPR-ALL.csv` from [propertypriceregister.ie](https://www.propertypriceregister.ie). Open the workbook in Excel to calculate the formulas.

Data: Property Services Regulatory Authority, Residential Property Price Register.

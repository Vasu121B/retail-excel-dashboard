# Retail numbers on one Excel sheet

The summary tables from my retail sales project, put into a workbook a manager could read in a minute. Four headline numbers at the top, two charts under them, and the data sheets behind.

![Revenue by month](images/revenue_by_month.svg)

Total revenue is about £10.64 million. November 2011 was the best month, the Regency Cakestand 3 Tier was the top product, and the UK share was 84.6%.

The part I care about: those headline cells are formulas, not typed numbers. SUM for the total, MAX for the best month, INDEX with MATCH to name that month, and SUMIF for the UK share. Change a data sheet and the dashboard follows. There is also a check cell, Monthly total minus Countries total, which sits at 0 when the sheets agree. A Notes sheet explains the source and what revenue means here.

`build_workbook.py` writes the workbook with Python and openpyxl, using the CSVs in `data/` that come from my [retail-sales-check](https://github.com/Vasu121B/retail-sales-check) project (public UCI Online Retail data, Dec 2010 to Dec 2011, not employer data). December 2011 is a part month and the figures are revenue, not profit. I built this with Excel formulas, not Power BI, and I would say so plainly if asked.

```
pip install -r requirements.txt
python3 build_workbook.py
python3 -m pytest tests/
```

The workbook lands in `output/retail_dashboard.xlsx`, set to print landscape, fit to one page wide.

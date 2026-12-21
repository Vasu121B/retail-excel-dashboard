# Retail numbers on one Excel sheet

The summary tables from my retail sales project, in a workbook a manager could read in a minute. Four headline numbers at the top, two charts under them, data sheets behind.

![Revenue by month](images/revenue_by_month.svg)

Total revenue about £10.64 million, November 2011 the best month, Regency Cakestand 3 Tier the top product, UK share 84.6%.

The part I care about: those headline cells are formulas, not typed numbers. SUM for the total, MAX for the best month, INDEX with MATCH to name it, SUMIF for the UK share. Change a data sheet and the dashboard follows. A check cell, Monthly total minus Countries total, sits at 0 when the sheets agree. A Notes sheet explains the source and what revenue means here.

`build_workbook.py` writes the workbook with Python and openpyxl from the CSVs in `data/`, which come from [retail-sales-check](https://github.com/Vasu121B/retail-sales-check) (public UCI Online Retail data, Dec 2010 to Dec 2011, not employer data). December 2011 is a part month; figures are revenue, not profit. Excel formulas, not Power BI. I would say that plainly if asked.

## Run it

```
pip install -r requirements.txt
python3 build_workbook.py
python3 -m pytest tests/
```

The workbook lands in `output/retail_dashboard.xlsx`, print set to landscape, fit to one page wide. It is not committed to this repo, so run the script to see the sheet itself.

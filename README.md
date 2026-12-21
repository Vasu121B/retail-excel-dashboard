# Retail Excel dashboard

Personal project. Can the retail headline numbers sit on one Excel
sheet that a manager can read in a minute?

Total revenue about £10.64 million, best month November 2011, top
product Regency Cakestand 3 Tier, UK share 84.6%. Those four sit at
the top of the Dashboard sheet, with two charts under them.

The summary tables come from my retail-sales-check project, which
uses the public UCI Online Retail set (Dec 2010 to Dec 2011), not
employer data. The CSVs in `data/` are monthly revenue, top
products, and revenue by country.

`build_workbook.py` uses Python and openpyxl to write the workbook.
The Dashboard numbers are live Excel formulas (SUM, MAX, INDEX with
MATCH, SUMIF for the UK share), not typed values, so they change if
a data sheet changes. One cell checks Monthly total minus Countries
total; 0 means the sheets agree. A Notes sheet states the source,
what revenue means here, and the limits. Print setup is landscape,
fit to one page wide.

December 2011 is a part month, and the figures are revenue, not
profit, because the file has no costs. Built with Python and Excel
formulas, not Power BI. I would say that plainly if asked.

```
pip install -r requirements.txt
python3 build_workbook.py
python3 -m pytest tests/
```

The workbook lands in `output/retail_dashboard.xlsx`.

# Alpha Avenue

An open-source personal finance platform for Indian retail investors.

**Live site:** https://YOUR-USERNAME.github.io/alpha-avenue/

Alpha Avenue puts the numbers behind everyday money products in one place. The first module is a mutual fund screener covering 2,000+ Indian mutual funds. Fixed deposits, gold, loans, tax and calculators are planned.

## Features

- **Mutual fund screener**: search, sort and filter 2,000+ funds by asset class, category, fund size and expense ratio.
- **Filter by any metric**: add conditions on 27 metrics (returns, Sharpe, Sortino, alpha, beta, standard deviation, calendar-year returns and more), with each filtered metric added as a sortable column.
- **Category snapshot**: median returns for every SEBI category.
- **Fund factsheet**: returns history, risk ratios and portfolio details for each fund, with shareable links.
- **Holdings**: top 15 holdings and sector (or credit-rating) split for 1,977 funds, built from all 56 AMCs' monthly portfolio disclosures (124,000+ holding rows). Number of holdings and top-10 concentration are also filterable in the screener.

## Tech stack

- Static HTML, CSS and vanilla JavaScript, with no framework and no build step
- JSON data files read in the browser
- Python data pipeline: `tools/build_funds.py` turns raw CSV exports into `mutual-funds/funds.json`; `tools/build_holdings.py` matches each fund to its AMC portfolio disclosure (name normalisation + fuzzy matching with strict token checks) and writes `mutual-funds/holdings.json`
- Hosted on GitHub Pages

## Project structure

```
index.html              Landing page
categories.json         Product modules shown on the landing page ("live" or "soon")
mutual-funds/
  index.html            Screener and factsheet
  funds.json            Fund data built by the pipeline
  holdings.json         Top holdings and sector split per fund
tools/
  build_funds.py        CSV → JSON data pipeline
  build_holdings.py     AMC disclosures → holdings.json
```

## Updating the data

```
python tools/build_funds.py MAIN.csv ANNUAL.csv QUARTERLY.csv MONTHLY.csv "December 2026"
```

This rewrites `mutual-funds/funds.json`. Then refresh holdings from the month's all-AMC workbook:

```
pip install pandas openpyxl rapidfuzz
python tools/build_holdings.py November_2026_All_AMC_Scheme_Holdings.xlsx "30 November 2026"
```

Both files are rewritten in place. Commit and push them, and GitHub Pages redeploys on its own.

## Run locally

```
python -m http.server 8000
```

Then open http://localhost:8000.

## Roadmap

- [x] Mutual fund screener with metric filters
- [ ] SEBI 2026 category mapping for every scheme
- [x] Holdings data from AMC monthly disclosures
- [ ] Portfolio overlap between two funds
- [ ] Fixed deposit rate tracker
- [ ] Gold, loans, tax and calculators modules

## Disclaimer

This is an educational project. Nothing here is investment advice or a recommendation to buy, sell or hold any security. Mutual fund investments are subject to market risks. Read all scheme-related documents carefully.

## License

MIT

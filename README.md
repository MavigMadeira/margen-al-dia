# Margen al Día

**Margen al Día** is a product prototype for restaurant owners: a margins screen that also says **how much each number can be trusted**, plus 24 months of history, a 3-month forecast and menu suggestions.

Built by Lucas Mavignier Madeira as part of my application for the **AI Product Maker** role at haddock. All restaurant data (dishes, sales, prices, documents) is sample data. This is not a haddock product.

**Live demo:** open `index.html` in a browser, or see the GitHub Pages link in the repo description.

## The problem

Public negative reviews of restaurant back-office tools repeat three things: documents read wrongly that owners must fix by hand, bugs and slow support, and little visible value in the first months. When one extracted price is wrong, the margin is wrong, and the owner stops trusting the whole screen.

## What it does

| Tab | What the owner gets |
| --- | --- |
| Noviembre 2026 | Margin per dish vs last month, with the cause. A trust layer: which numbers depend on unverified documents, the margin shown as a range, and a short review queue that recalculates everything in one click. A small assistant that answers with the numbers on screen and says when it is not sure. |
| Histórico y previsión | 24 months of sales and gross margin, a forecast for the next 3 months, and the seasonal dishes (ice cream, gazpacho, crema catalana). |
| Sugerencias | Menu engineering (popularity × contribution margin, Kasavana & Smith) and 6 actions derived from the data, each with an estimated monthly impact. |

The **Descargar Excel** button downloads the same data as a workbook with live formulas (`data/`).

## Decisions

- **Not built:** better document extraction. That is the AI engineers' work; this screen only uses the confidence the extraction already produces.
- **Not built:** automatic menu price changes. The owner decides; the screen gives the number.
- **Forecast:** same month last year × each dish's trend (Sep–Nov this year vs last year), at the latest purchase prices. Simple on purpose, so an owner can follow it.

## How I would measure it

- Share of food cost backed by verified documents, per account and week.
- Time to review a document that moves margin by more than 0.5 points.
- Support tickets about "numbers that don't add up" per 100 accounts.
- Suggestions applied and their effect on the next month's margin.

## Repo structure

```
index.html            the prototype (single file, no build step needed to view it)
data/                 the Excel workbook the page downloads
src/gen.py            generates the sample data, forecast, menu engineering and suggestions
src/build_xlsx.py     builds the Excel workbook with formulas
src/template.html     page template
src/build_page.py     injects data and the workbook into index.html
```

To rebuild: `cd src && python3 gen.py && python3 build_xlsx.py && python3 build_page.py` (needs Python 3 and `openpyxl`), then copy `index.html` and the workbook to the repo root and `data/`.

## Built with

Claude (Anthropic) for research, prototyping and code, HTML/CSS/JavaScript, Python and openpyxl.

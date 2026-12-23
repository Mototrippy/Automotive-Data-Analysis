# Automotive Retail Sales & Profitability Intelligence Dashboard

Sales, margin and target analysis for a five-dealer automotive retail network.

**Tools:** Excel, Power Query, Power BI (DAX)

![Dashboard preview](images/dashboard.png)

*Preview image drawn in Python from the sample data. It is not a Power BI screenshot.*

## Business questions
- How are revenue and gross profit trending year on year?
- Which dealers are meeting their targets?
- Which models earn the best margin?

## Key figures (Jan–Nov 2026)
| Revenue | Gross profit | Margin | Target achieved | YoY growth |
|---|---|---|---|---|
| ₹182.5 Cr | ₹9.6 Cr | 5.3% | 99.4% | 9.4% |

## Repository
| Folder | Contents |
|---|---|
| `data/` | Raw sales (with deliberate quality issues) and monthly targets |
| `excel/` | Excel dashboard with formulas and charts |
| `powerbi/` | Power Query code, data model, DAX measures and page layout |
| `scripts/` | Python data generator (needs numpy, pandas, openpyxl) |
| `images/` | Dashboard preview |

## How to use
1. Open the workbook in `excel/` and pick a year in cell B2.
2. Follow `powerbi/PowerBI_Build_Guide.md` to build the Power BI report.

All data is synthetic and does not describe any real business.

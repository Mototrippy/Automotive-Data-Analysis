# 🚗 Automotive Retail Sales & Profitability Dashboard

This project answers a simple question: **how well are five car dealers selling, and how much profit are they making?**

![Dashboard preview](<img width="2080" height="1170" alt="dashboard" src="https://github.com/user-attachments/assets/fddef451-9a7a-4ca2-b259-9570ece0ac34" />
)

*Preview drawn in Python from the sample data. It is not a Power BI screenshot.*

> All data is made up for practice. It does not describe any real business.

## 🎯 What this project shows
- Total sales and profit
- Which dealer and car model sell the most
- Whether sales targets are being met
- How 2026 compares with 2025

## 📊 Main results (January–November 2026)
| Measure | Result | Meaning |
|---|---|---|
| Revenue | ₹182.5 Cr | Total sales after discounts |
| Gross profit | ₹9.6 Cr | Revenue minus vehicle cost |
| Gross margin | 5.3% | About ₹5 profit on every ₹100 of sales |
| Units sold | 1,656 | Vehicles sold |
| Target achieved | 99.4% | Just below target |
| Growth | +9.4% | Revenue compared with the same months of 2025 |

## 💡 Key findings
- **Chennai South** has the highest revenue (₹53.0 Cr).
- **Terra** is the biggest model by revenue (₹81.8 Cr).
- **Nova and Volt** have the lowest margins, so their pricing and discounts are worth reviewing.

## 🛠️ Tools used
| Tool | Used for |
|---|---|
| Excel | Dashboard with formulas and charts |
| Power Query | Cleaning the raw data |
| Power BI (DAX) | Data model and calculations (build guide) |
## 📁 Folders
```
automotive-sales-dashboard/
├── data/      Raw sales and target files (CSV)
├── excel/     Excel dashboard
├── powerbi/   Step-by-step Power BI guide
├── images/    Dashboard preview
└── scripts/   Sample data generator
```

## ▶️ How to use
**Excel**
1. Download `excel/Automotive_Sales_Dashboard.xlsx`.
2. Open it and choose 2025 or 2026 in cell **B2**.

**Power BI**
1. Download the files in `data/`.
2. Follow `powerbi/PowerBI_Build_Guide.md`.
3. Change the file paths in the Power Query code to match your computer.

## 👤 Author
**Pras**

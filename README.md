# Sales MIS Report Automation (Python → Excel)

A Python script that turns a raw CRM booking export into a **formatted, management-ready monthly MIS workbook** in one command. It replaces the manual routine of cleaning, building pivots, copy-pasting and formatting.

This is a public demo of the kind of automation I build at work, using **synthetic real-estate sales data** (all names and numbers are randomly generated).

---

## 🎯 Problem

Every month the sales MIS was built by hand from a CRM export:
- Fix inconsistent text (`SKYLINE TOWERS  `, `channel partner`), remove blank rows and cancelled bookings
- Build pivots for Direct vs. Channel Partner, RM and TL performance, project mix and top partners
- Apply number formats, colors, borders and column widths so leadership can read it

This took time every month and was easy to get wrong.

## ✅ What the Script Does

```bash
python build_mis_report.py data/raw_crm_export.csv
# Report written: output/Sales_MIS_Nov-2026.xlsx  (166 net bookings)
```

| Sheet | Contents |
|---|---|
| **Summary** | Direct vs. Channel Partner split, plus a KPI panel (net bookings, booking value, avg ticket, CP share, active partners) |
| **RM Performance** | Relationship Managers ranked by booking value, with their TL, avg ticket and share % |
| **TL Performance** | Team-level roll-up |
| **Project Mix** | Bookings and value by project |
| **Top Partners** | Top 10 channel partners by booking value |
| **Clean Data** | The cleaned rows behind every number, for audit |

**Formatting applied automatically:** header styling, ₹ number formats, % formats, total rows, data bars, frozen header rows, auto-fit column widths, hidden gridlines, and landscape print setup (fit to one page wide).

## 🧹 Cleaning Rules
- Strip whitespace and standardize case in Project, Source, RM, TL
- Drop fully blank rows
- Parse `DD-MM-YYYY` dates
- Exclude cancelled bookings, so the report shows net bookings only

## 📈 Sample Output (Nov-2026, synthetic data)

- **166 net bookings worth ₹205.7 Cr**, avg ticket ₹1.24 Cr
- **Channel Partners drove 66% of bookings**, from 38 active partners
- **Top RM:** RM Pooja, with 28 bookings and ₹30.1 Cr (14.6% of the total)

Run the script to create the full workbook in `output/`.

## ▶️ How to Run

```bash
pip install -r requirements.txt
python data/generate_sample_export.py      # creates data/raw_crm_export.csv
python build_mis_report.py data/raw_crm_export.csv --out output/
```
The script accepts `.csv` or `.xlsx` input.

## 📁 Structure
```
├── build_mis_report.py              # main script: clean → summarize → format
├── data/
│   ├── generate_sample_export.py    # synthetic CRM export generator
│   └── raw_crm_export.csv           # created by the generator
├── output/                          # created when you run the script
└── requirements.txt
```

## 🧰 Tools
Python · pandas · openpyxl

---
**Author:** Anil Kumar · [LinkedIn](https://www.linkedin.com/in/anil-prajapat-56a885191)

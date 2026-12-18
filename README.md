# Daily report builder

Fills the AM Solar daily report from the billing exports.

## What it needs
1. `ExportedEnergy-*.xlsx` (billing export)
2. `ImportedEnergy-*.xlsx` (billing import)
3. Any previous `Daily_Report_*.xlsx` (used as the layout; every value is replaced)

`main_invoice` and `PF_calculator` are not needed.

## What it fills
| Report cell(s) | Source |
|---|---|
| B1 title date | report day |
| D11/E11 imported | ImportedEnergy › Daily_summary meter 1/2 (kWh ÷ 1000) |
| D13/E13 exported | ExportedEnergy › Daily_summary meter 1/2 |
| D14/E14 accumulated | export meter reading at 00:00 + day's export |
| F15 deemed | Daily_summary deemed energy |
| F16 month | (today's accumulated − meter readings on the 1st at 00:00) |
| C20:C31 / F20:F31 inverters | ExportedEnergy › Report, Inverter n kWh A / B at next day 00:00 |
| K9:M12 irradiance | Calculations: horizontal K/L/M, tilted H/I/J (max, 24 h average) |
| K13:M14 ambient temp | Report AB/AC/AD (max, average) |
| K15:M17 module temp | Calculations D/E/F (max, min, average) |
| K18/K19 soiling, K20/K21 loss | Report Z/AA last reading of the day; loss = 100 − value |
| K22 availability, K23 PRm | Daily_summary I / P |
| Energy vs Irr sheet | 144 × 10-min: average tilted irradiance, exported MWh |
| Irr & Energy sheet | 05:00–19:59 one-minute grid, interpolated irradiance and power (MW) |

All formulas in the report (totals, load sharing, capacity factors, CO2) are kept.

## Run on a computer
```bash
pip install openpyxl
python fill_report.py ExportedEnergy.xlsx ImportedEnergy.xlsx Daily_Report_old.xlsx [--day 2026-12-17]
```

## Website
A static site: Python runs in the visitor's browser (Pyodide), so no server is
needed and the files never leave the visitor's computer. Hosted with GitHub Pages from the root of this repository
(`index.html` + `fill_report.py`). It also works on Netlify or Cloudflare Pages.

To test locally: `python -m http.server 8000`, open http://localhost:8000
(opening `index.html` directly from disk does not work).

The same `fill_report.py` is used by the website and the command line.

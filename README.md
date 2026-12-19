# Daily report builder

Fills the AM Solar daily report from the billing exports.

## What it needs
1. `ExportedEnergy-*.xlsx` (billing export)
2. `ImportedEnergy-*.xlsx` (billing import)
The report layout is built in (`template.xlsx`, stored for the website as `template.b64`).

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
python fill_report.py ExportedEnergy.xlsx ImportedEnergy.xlsx template.xlsx [--day 2026-12-17]
```

## Website
A static site: Python runs in the visitor's browser (Pyodide), so no server is
needed and the files never leave the visitor's computer. Hosted with GitHub Pages from the root of this repository
(`index.html` + `fill_report.py`). It also works on Netlify or Cloudflare Pages.

To test locally: `python -m http.server 8000`, open http://localhost:8000
(opening `index.html` directly from disk does not work).

The same `fill_report.py` is used by the website and the command line.

# IPP4 and NEPCO daily reports (IPP4 tab)

`ipp4_report.py` fills two reports from the **EnergyCharge** billing workbook
(`PPA_..._EnergyCharge-*.xlsx`) and the readings typed on the page:

- `templates/ipp4.xlsx`: AES Levant IPP4 daily report
- `templates/nepco.xlsx`: NEPCO daily report (Fuel and Energy sheet, plus one new row in the Tanks log)

## From the billing file
| Report value | Billing source (EnergyCharge) |
|---|---|
| Gross generation per engine | Inputforinformation T..AI, sum of the day's 48 half-hours |
| Engine run hours | InputCalculation AP/BG/BX running fractions ÷ 2 |
| Exported energy | InputCalculation X..AA ÷ 2 |
| Aux consumption | Inputforinformation CE ÷ 1000 |
| Imported energy | Inputforinformation CP |
| Actual heat rate, GHR | Dailyreportsum G, H |
| MTD capacity factor | Dailyreportsum C, days 1..D ÷ (D × 24 × dependable capacity) |
| Natural gas Sm3 / GJ | Inputforinformation IC at next-day 00:00 / HT counter |
| LFO, pilot fuel | InputCalculation FA, FB |
| LFO per engine | Inputforinformation CR..DG counters over the previous day |
| Gas LHV/HHV/methane | Inputforinformation HQ/HO/IK at 23:30 of the day before |
| Ambient temperature | InputCalculation DO, average |
| Hourly MW profile | Inputforinformation AJ, two half-hours around each hour |
| NEPCO transformer MWh readings | InputCalculation D/I/N/S at 00:00 and next-day 00:00 |

A day is the 48 rows stamped 00:00 to 23:30. Energy figures are billing meter
values and can differ slightly from SCADA.

## Typed on the page
Maintenance and fault hours, NOx/SOx, ammonia, water meters, aux-boiler meters,
tank levels, humidity, VOMC, activities, MVArh readings, fuel totalizers (estimated
from billing flows when left empty) and the Tanks log row. The browser saves each
day's readings, so the next day's "previous" readings, total running hours, YTD
export and days without LTI are filled in automatically.

## Run on a computer
```bash
python ipp4_report.py EnergyCharge.xlsx --day 2026-12-11 --inputs readings.json
```
`readings.json` uses the same keys as `DEFAULTS` in `ipp4_report.py`.

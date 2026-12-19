"""Fill the AM Solar daily report from the billing exports.

Inputs:
  exported  - ExportedEnergy-*.xlsx (billing export workbook)
  imported  - ImportedEnergy-*.xlsx (billing import workbook)
  template  - any previous Daily_Report_*.xlsx (used as the layout)
  day       - optional report date; default = last complete day in the export file

Works both from the command line and inside the browser (Pyodide).
"""
import datetime as dt
import io
import statistics
import warnings

import openpyxl

warnings.filterwarnings("ignore")

NUM = (int, float)


def _num(v):
    return isinstance(v, NUM) and not isinstance(v, bool)


def _rows(ws, first_row):
    """Rows whose first cell is a timestamp, keyed by timestamp."""
    out = {}
    for r in ws.iter_rows(min_row=first_row, values_only=True):
        if r and isinstance(r[0], dt.datetime):
            out[r[0]] = r
    return out


def _col(rows, idx):
    return [r[idx] for r in rows if _num(r[idx])]


def _max(v):
    return max(v) if v else None


def _avg(v):
    return statistics.mean(v) if v else None


def _round(v, n):
    return round(v, n) if _num(v) else v


def _ds_row(ws, day):
    """Row of a Daily_summary sheet for a given day number (column A)."""
    for r in ws.iter_rows(min_row=6, values_only=True):
        if r[0] == day:
            return r
    raise ValueError(f"Day {day} not found in Daily_summary")


def _require_cached(value, what):
    if not _num(value):
        raise ValueError(
            f"{what} has no calculated value ({value!r}). "
            "Open the billing file in Excel, save it, and upload again."
        )
    return value


def fill(exported, imported, template, day=None, notes=None):
    """All file arguments may be paths or bytes. Returns (xlsx_bytes, summary dict)."""
    def load(f):
        src = io.BytesIO(f) if isinstance(f, (bytes, bytearray)) else f
        return openpyxl.load_workbook(src, data_only=True)

    ex = load(exported)
    im = load(imported)

    calc = _rows(ex["Calculations"], 6)
    inv = _rows(ex["Report"], 6)
    if not calc:
        raise ValueError("ExportedEnergy file: 'Calculations' sheet has no timestamps")

    # ---- pick the report day ------------------------------------------------
    if day is None:
        days = sorted({t.date() for t in calc})
        full = [d for d in days if sum(1 for t in calc if t.date() == d) >= 144]
        if not full:
            raise ValueError("No complete day (144 x 10-min rows) found in the export file")
        day = full[-1]
    if isinstance(day, str):
        day = dt.date.fromisoformat(day)
    start = dt.datetime.combine(day, dt.time())
    nxt = start + dt.timedelta(days=1)

    d_calc = [calc[t] for t in sorted(calc) if t.date() == day]
    d_inv = [inv[t] for t in sorted(inv) if t.date() == day]
    if len(d_calc) < 100:
        raise ValueError(f"Only {len(d_calc)} rows for {day} in the export file")

    # Calculations columns (0-based)
    MOD = (3, 4, 5)        # D,E,F module temperature 1..3
    TILT = (7, 8, 9)       # H,I,J irradiance plane of array (meteo 1..3)
    HORZ = (10, 11, 12)    # K,L,M irradiance horizontal (meteo 1..3)
    N_IRR = 13             # N  irradiance used for invoice
    AEO = 32               # AG actual energy output kWh
    M1, M2 = 34, 36        # AI, AK main export meters (MWh, cumulative)

    # Report sheet columns (0-based)
    SOIL = (25, 26)        # Z, AA
    AIR = (27, 28, 29)     # AB, AC, AD
    INV_A = list(range(1, 25, 2))   # B, D, F ... X
    INV_B = list(range(2, 25, 2))   # C, E, G ... Y

    # ---- daily summaries (Excel-calculated) ---------------------------------
    ds_ex = _ds_row(ex["Daily_summary"], day.day)
    ds_im = _ds_row(im["Daily_summary"], day.day)
    exp1 = _require_cached(ds_ex[1], "Exported Daily_summary meter 1") / 1000
    exp2 = _require_cached(ds_ex[2], "Exported Daily_summary meter 2") / 1000
    deemed = (ds_ex[4] if _num(ds_ex[4]) else 0) / 1000
    avail = ds_ex[8]
    prm = ds_ex[15]
    imp1 = _require_cached(ds_im[1], "Imported Daily_summary meter 1") / 1000
    imp2 = _require_cached(ds_im[2], "Imported Daily_summary meter 2") / 1000

    # ---- meter totals ----------------------------------------------------------
    r0 = calc.get(start)
    if not r0 or not _num(r0[M1]) or not _num(r0[M2]):
        raise ValueError(f"Export meter reading at {start} is missing")
    acc1 = r0[M1] + exp1
    acc2 = r0[M2] + exp2
    month_start = dt.datetime(day.year, day.month, 1)
    rm = calc.get(month_start)
    if not rm or not _num(rm[M1]) or not _num(rm[M2]):
        raise ValueError(f"Export meter reading at {month_start} (month start) is missing")
    month_acc = (acc1 + acc2) - (rm[M1] + rm[M2])

    # ---- inverter daily energy ---------------------------------------------
    # Each inverter has a daily counter that resets shortly after midnight.
    # Some counters have already started dropping in the 00:00 reading, so
    # take the highest reading of the day (00:00 of the day itself is the
    # previous day's total, so it is skipped) together with next-day 00:00.
    inv_end = inv.get(nxt)
    def inv_val(i):
        v = [r[i] for r in d_inv if r[0] != start and _num(r[i])]
        if inv_end and _num(inv_end[i]):
            v.append(inv_end[i])
        return (max(v) / 1000) if v else 0
    inv1 = [inv_val(i) for i in INV_A]
    inv2 = [inv_val(i) for i in INV_B]

    # ---- soiling: last valid reading of the day -----------------------------
    def last(rows, i):
        v = _col(rows, i)
        return v[-1] if v else None
    sr1, sr2 = last(d_inv, SOIL[0]), last(d_inv, SOIL[1])

    # ---- write the report -----------------------------------------------------
    tpl_src = io.BytesIO(template) if isinstance(template, (bytes, bytearray)) else template
    wb = openpyxl.load_workbook(tpl_src)
    ws = wb["Report"]
    dstr = day.strftime("%d-%m-%Y")
    ws["B1"] = f"AM Solar Daily Report \n{dstr}"

    for k, col in enumerate("KLM"):
        ws[f"{col}9"] = _round(_max(_col(d_calc, HORZ[k])), 1)
        ws[f"{col}10"] = _round(_avg(_col(d_calc, HORZ[k])), 1)
        ws[f"{col}11"] = _round(_max(_col(d_calc, TILT[k])), 1)
        ws[f"{col}12"] = _round(_avg(_col(d_calc, TILT[k])), 1)
        ws[f"{col}13"] = _round(_max(_col(d_inv, AIR[k])), 1)
        ws[f"{col}14"] = _round(_avg(_col(d_inv, AIR[k])), 1)
        mt = _col(d_calc, MOD[k])
        ws[f"{col}15"] = _round(_max(mt), 2)
        ws[f"{col}16"] = _round(min(mt) if mt else None, 2)
        ws[f"{col}17"] = _round(_avg(mt), 2)
    ws["K18"] = _round(sr1, 2)
    ws["K19"] = _round(sr2, 2)
    ws["K20"] = _round(100 - sr1, 2) if _num(sr1) else "-"
    ws["K21"] = _round(100 - sr2, 2) if _num(sr2) else "-"
    ws["K22"] = avail
    ws["K23"] = prm

    ws["D11"], ws["E11"] = round(imp1, 3), round(imp2, 3)
    ws["D13"], ws["E13"] = round(exp1, 3), round(exp2, 3)
    ws["D14"], ws["E14"] = round(acc1, 3), round(acc2, 3)
    ws["F15"] = round(deemed, 3)
    if deemed == 0:
        ws["D15"], ws["E15"] = 0, 0
    ws["F16"] = round(month_acc, 3)
    for n in range(12):
        ws[f"C{20 + n}"] = round(inv1[n], 3)
        ws[f"F{20 + n}"] = round(inv2[n], 3)
    if notes is not None:
        lines = [l for l in notes.splitlines()][:4]
        for k in range(4):
            ws[f"O{29 + k}"] = lines[k] if k < len(lines) else None

    # ---- 'Energy vs Irr' (10-min, 144 rows) ---------------------------------
    ev = wb["Energy vs Irr"]
    times = [start + dt.timedelta(minutes=10 * k) for k in range(144)]
    irr_avg, energy, n_irr = [], [], []
    for t in times:
        r = calc.get(t)
        prev = calc.get(t - dt.timedelta(minutes=10))
        tv = [r[i] for i in TILT if _num(r[i])] if r else []
        irr_avg.append(round(sum(tv) / len(tv), 1) if tv else 0)
        n_irr.append(r[N_IRR] if r and _num(r[N_IRR]) else 0)
        energy.append(prev[AEO] / 1000 if prev and _num(prev[AEO]) else 0)
    total = exp1 + exp2
    ev["A2"] = f"AM Solar - {dstr} | energy source: export meters"
    ev["A3"] = (f"Total exported {total:.3f} MWh | peak tilted irradiation "
                f"{max(n_irr):.1f} W/m² | 144 samples")
    for k, t in enumerate(times):
        ev.cell(6 + k, 1, t).number_format = "hh:mm"
        ev.cell(6 + k, 2, irr_avg[k]).number_format = "0.0"
        ev.cell(6 + k, 3, energy[k]).number_format = "0.0000"

    # ---- 'Irr & Energy' (1-min grid 05:00-19:59, linear interpolation) -----
    ie = wb["Irr & Energy"]
    ie["A1"] = (f"Auto from ExportedEnergy Calculations | {day.isoformat()} | "
                "91 x 10-min samples expanded to 1-min chart grid")
    base = 30  # index of 05:00 in the 10-min list
    for m in range(900):
        k, f = divmod(m, 10)
        i0, i1 = base + k, min(base + k + 1, 143)
        w = f / 10
        irr = n_irr[i0] + (n_irr[i1] - n_irr[i0]) * w
        pw = (energy[i0] + (energy[i1] - energy[i0]) * w) * 6
        ie.cell(2 + m, 4, start + dt.timedelta(minutes=300 + m)).number_format = "yyyy\\-mm\\-dd\\ hh:mm"
        ie.cell(2 + m, 8, irr).number_format = "0.0"
        ie.cell(2 + m, 9, pw).number_format = "0.0000"

    wb.calculation.fullCalcOnLoad = True
    out = io.BytesIO()
    wb.save(out)

    summary = {
        "day": dstr,
        "exported_mwh": round(total, 3),
        "imported_mwh": round(imp1 + imp2, 3),
        "generated_mwh": round(sum(inv1) + sum(inv2), 3),
        "month_exported_mwh": round(month_acc, 3),
        "prm": prm,
        "availability": avail,
        "filename": f"Daily_Report_{dstr}.xlsx",
    }
    return out.getvalue(), summary


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument("exported")
    p.add_argument("imported")
    p.add_argument("template")
    p.add_argument("-o", "--out")
    p.add_argument("--day")
    a = p.parse_args()
    data, s = fill(a.exported, a.imported, a.template, a.day)
    path = a.out or s["filename"]
    with open(path, "wb") as fh:
        fh.write(data)
    print(s)
    print("written", path)

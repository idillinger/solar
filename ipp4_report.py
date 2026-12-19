"""Fill the AES Levant IPP4 and NEPCO daily reports.

Inputs:
  energy    - EnergyCharge billing workbook (PPA_..._EnergyCharge-*.xlsx)
  ipp4_tpl  - IPP4 daily report template (templates/ipp4.xlsx)
  nepco_tpl - NEPCO daily report template (templates/nepco.xlsx)
  inputs    - dict of readings typed on the page (see DEFAULTS for the shape)

Energy, fuel, gas and temperature values come from the billing workbook.
Readings that are not in any billing file (water meters, NOx/SOx, tank levels,
totalizers, ...) come from `inputs`.

The reports are filled by editing the worksheet XML directly, so charts,
pictures and formatting in the templates are kept exactly as they are.
Works from the command line and inside the browser (Pyodide).
"""
import datetime as dt
import io
import json
import re
import zipfile
from xml.sax.saxutils import escape

import openpyxl

ENGINES = 16
ENGINE_MW = 15.6

# --------------------------------------------------------------------------
# Default inputs. The carried-over values are taken from the templates
# (IPP4 report of 11-Dec-2026, NEPCO report of 24-Nov-2026).
# --------------------------------------------------------------------------
DEFAULTS = {
    "day": None,
    "dc_mw": 240.892,
    "eng": {"maint": [0] * ENGINES, "fault": [0] * ENGINES,
            "nox": [None] * ENGINES, "sox": [None] * ENGINES, "nh3": [None] * ENGINES},
    "water_prev": [131898, 75182, 66096, 25396],
    "water_new": [None] * 4,
    "ro_reject": 0,
    "boiler_gas_prev": [217102, 47406.9],
    "boiler_gas_new": [None] * 2,
    "boiler_lfo_prev": [7994.82, 382.44],
    "boiler_lfo_new": [None] * 2,
    "lfo_aux_kg": 4000,
    "humidity": None,
    "hfo_tank_service": 3,
    "hfo_tank_filling": 4,
    "sludge_pct": None,
    "nh3_tank_pct": None,
    "hfo_tank_pct": [None] * 4,
    "lfo_tank_pct": [None] * 2,
    "vomc_kusd": None,
    "activities": "",
    "base": {
        "date": "2026-12-11",
        "run_hours": [32615.69685851301, 31189.69685851301, 31867.74016443972,
                      37877.740164439725, 37938.69685851301, 30274.69685851301,
                      30754.74206250744, 35164.699072925345, 37290,
                      30131.74206250744, 29384.74206250744, 31428.656083343252,
                      34754.699072925345, 28487.914020835815, 28778.656083343252,
                      28036.914020835815],
        # estimated from the template's YTD capacity factor 0.2713 (4 decimals)
        "ytd_export_mwh": 541129,
        "lti_days": 920,
    },
    "nepco": {
        "mvar_prev": [65688, 94602, 57399, 57277],
        "mvar_new": [None] * 4,
        "tot_prev": [28870000, 365494000, 144484000, 104359000,
                     144533000, 9106000, 233628000, 240768000],
        "tot_new": [None] * 8,
        "tanks": {
            "hfo_pct": [None] * 4, "hfo_temp": [None] * 4, "hfo_trucks": 0,
            "lfo_pct": [None] * 2, "lfo_temp": None, "lfo_kg": 0, "lfo_trucks": 0,
            "nebras_hfo_kg": 0, "nepco_hfo_kg": 0,
        },
        "history": [],
    },
}


def _merge(base, over):
    """Deep-merge `over` into a copy of `base` (None in lists = keep default)."""
    if isinstance(base, dict):
        out = dict(base)
        for k, v in (over or {}).items():
            out[k] = _merge(base[k], v) if k in base else v
        return out
    if isinstance(base, list) and isinstance(over, list):
        return [over[i] if i < len(over) else base[i] for i in range(max(len(base), len(over)))]
    return base if over is None else over


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _f(v):
    """Number from a form value ('' / None -> None)."""
    if v is None or v == "":
        return None
    if _num(v):
        return v
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        raise ValueError(f"Not a number: {v!r}")


def _col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1  # 0-based


def _letters(idx):
    idx += 1
    s = ""
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def _half_up(x):
    return int(x + 0.5) if x >= 0 else -int(-x + 0.5)


# --------------------------------------------------------------------------
# Billing workbook
# --------------------------------------------------------------------------
def _fix_xlsx(data):
    """Drop customWorkbookViews: some billing files carry an invalid guid there."""
    zin = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for it in zin.infolist():
            d = zin.read(it.filename)
            if it.filename == "xl/workbook.xml":
                d = re.sub(rb"<customWorkbookViews>.*?</customWorkbookViews>", b"", d, flags=re.S)
            z.writestr(it, d)
    return out.getvalue()


class Series:
    """Half-hourly rows of one billing sheet, keyed by the timestamp in column B."""

    def __init__(self, ws):
        self.rows = {}
        for r in ws.iter_rows(min_row=5, values_only=True):
            if r and len(r) > 1 and isinstance(r[1], dt.datetime):
                self.rows[r[1]] = r
        self.times = sorted(self.rows)

    def at(self, t, col):
        r = self.rows.get(t)
        if r is None or _col(col) >= len(r):
            return None
        v = r[_col(col)]
        return v if _num(v) else None

    def day_rows(self, day):
        start = dt.datetime.combine(day, dt.time())
        return [start + dt.timedelta(minutes=30 * k) for k in range(48)]

    def day_sum(self, day, col, warn=None, what=""):
        total, bad = 0.0, 0
        for t in self.day_rows(day):
            v = self.at(t, col)
            if v is None:
                bad += 1
            else:
                total += v
        if bad and warn is not None:
            warn.add(f"{what or col}: {bad} of 48 half-hours on {day} have no value in the billing file")
        return total

    def last_at_or_before(self, t, col):
        for tt in reversed(self.times):
            if tt <= t:
                v = self.at(tt, col)
                if v is not None:
                    return v, tt
        return None, None


class Billing:
    def __init__(self, data):
        if isinstance(data, (bytes, bytearray)):
            src = io.BytesIO(_fix_xlsx(bytes(data)))
        else:
            with open(data, "rb") as fh:
                src = io.BytesIO(_fix_xlsx(fh.read()))
        wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
        for name in ("InputCalculation", "Inputforinformation", "Dailyreportsum"):
            if name not in wb.sheetnames:
                raise ValueError(f"This is not the EnergyCharge billing file: sheet '{name}' is missing")
        self.calc = Series(wb["InputCalculation"])
        self.info = Series(wb["Inputforinformation"])
        self.daysum = {}
        for r in wb["Dailyreportsum"].iter_rows(min_row=3, values_only=True):
            if r and isinstance(r[0], str) and r[0].startswith("Day "):
                self.daysum[int(r[0][4:])] = r
        wb.close()
        if not self.calc.times:
            raise ValueError("The billing file has no half-hourly data")

    def complete_days(self):
        """Days whose 48 half-hours and next-day 00:00 row are all in the file."""
        days = sorted({t.date() for t in self.calc.times})
        have = set(self.calc.times)
        out = []
        for d in days:
            rows = self.calc.day_rows(d)
            nxt = dt.datetime.combine(d + dt.timedelta(days=1), dt.time())
            if all(t in have for t in rows) and nxt in have:
                out.append(d)
        return out

    def in_file(self, day):
        return all(t in self.calc.rows for t in self.calc.day_rows(day))

    # ---- daily figures --------------------------------------------------
    def gen_engines(self, day, warn):
        cols = [_letters(_col("T") + e) for e in range(ENGINES)]
        return [self.info.day_sum(day, c, warn, "Generated energy") for c in cols]

    def run_hours(self, day, warn):
        out = []
        for e in range(ENGINES):
            h = 0.0
            for block in ("AP", "BG", "BX"):
                h += self.calc.day_sum(day, _letters(_col(block) + e), warn, "Engine running status")
            out.append(h / 2)
        return out

    def export_mwh(self, day, warn):
        return sum(self.calc.day_sum(day, c, warn, "Exported energy") for c in ("X", "Y", "Z", "AA")) / 2

    def aux_mwh(self, day, warn):
        return self.info.day_sum(day, "CE", warn, "Aux consumption") / 1000

    def import_mwh(self, day, warn):
        return self.info.day_sum(day, "CP", warn, "Imported energy")

    def counter_diff(self, series, col, t0, t1, warn, what):
        a, b = series.at(t0, col), series.at(t1, col)
        if a is not None and b is not None:
            return b - a
        a2, ta = (a, t0) if a is not None else series.last_at_or_before(t0, col)
        b2, tb = (b, t1) if b is not None else series.last_at_or_before(t1, col)
        if a2 is None or b2 is None:
            warn.add(f"{what}: no meter reading near {t0:%d-%b %H:%M} / {t1:%d-%b %H:%M}")
            return None
        warn.add(f"{what}: reading missing at {t0 if a is None else t1:%d-%b %H:%M}, "
                 f"used the last reading before it ({(ta if a is None else tb):%d-%b %H:%M})")
        return b2 - a2


# --------------------------------------------------------------------------
# Minimal xlsx cell editor: changes only the cells it is told to, keeps the
# rest of the package (charts, pictures, styles) byte for byte.
# --------------------------------------------------------------------------
_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_ROW_RE = re.compile(r"<row\b[^>]*?(?:/>|>.*?</row>)", re.S)
_CELL_RE = re.compile(r"<c\b[^>]*?(?:/>|>.*?</c>)", re.S)


def _attr(tag, name):
    m = re.search(r'\b%s="([^"]*)"' % name, tag)
    return m.group(1) if m else None


def _ref_split(ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    return m.group(1), int(m.group(2))


def serial(value):
    if isinstance(value, dt.datetime):
        d = value - dt.datetime(1899, 12, 30)
        return d.days + d.seconds / 86400
    if isinstance(value, dt.date):
        return (value - dt.date(1899, 12, 30)).days
    raise TypeError(value)


class Sheet:
    strip_cache = False  # drop cached results of formulas so every viewer recalculates

    def __init__(self, xml):
        m = re.search(r"<sheetData\s*/>|<sheetData>(.*?)</sheetData>", xml, re.S)
        self.head, self.tail = xml[:m.start()], xml[m.end():]
        body = m.group(1) or ""
        self.rows = {}
        for rm in _ROW_RE.finditer(body):
            self.rows[int(_attr(rm.group(0)[:rm.group(0).index(">")], "r"))] = rm.group(0)
        self.parsed = {}

    def _row(self, n):
        if n not in self.parsed:
            src = self.rows.get(n)
            if src is None:
                self.parsed[n] = [f'<row r="{n}">', {}]
            else:
                end = src.index(">") + 1
                open_tag = src[:end]
                if open_tag.endswith("/>"):
                    open_tag = open_tag[:-2] + ">"
                    cells = ""
                else:
                    cells = src[end:-len("</row>")]
                d = {}
                for cm in _CELL_RE.finditer(cells):
                    d[_attr(cm.group(0)[:cm.group(0).index(">")], "r")] = cm.group(0)
                open_tag = re.sub(r'\sspans="[^"]*"', "", open_tag)
                self.parsed[n] = [open_tag, d]
        return self.parsed[n]

    def style(self, ref):
        _, n = _ref_split(ref)
        old = self._row(n)[1].get(ref)
        return _attr(old[:old.index(">")], "s") if old else None

    def get(self, ref):
        _, n = _ref_split(ref)
        return self._row(n)[1].get(ref)

    def set(self, ref, value, style=None):
        col, n = _ref_split(ref)
        row = self._row(n)
        old = row[1].get(ref)
        if old and 't="shared"' in old and re.search(r'<f[^>]*\bref="[^"]*:', old):
            raise ValueError(f"{ref} holds a shared formula used by other cells")
        s = style if style is not None else (_attr(old[:old.index(">")], "s") if old else None)
        sa = f' s="{s}"' if s is not None else ""
        if value is None:
            cell = f'<c r="{ref}"{sa}/>'
        elif isinstance(value, str) and value.startswith("="):
            cell = f'<c r="{ref}"{sa}><f>{escape(value[1:])}</f></c>'
        elif isinstance(value, str):
            value = _XML_BAD.sub("", value)
            cell = (f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">'
                    f"{escape(value)}</t></is></c>")
        elif isinstance(value, (dt.date, dt.datetime)):
            cell = f'<c r="{ref}"{sa}><v>{serial(value)!r}</v></c>'
        elif isinstance(value, bool):
            cell = f'<c r="{ref}"{sa} t="b"><v>{int(value)}</v></c>'
        else:
            cell = f'<c r="{ref}"{sa}><v>{float(value)!r}</v></c>'
        row[1][ref] = cell

    def add_row(self, n, open_tag):
        self.parsed[n] = [re.sub(r'\br="\d+"', f'r="{n}"', open_tag, count=1), {}]

    def max_row(self):
        return max(list(self.rows) + list(self.parsed))

    def xml(self):
        nums = sorted(set(self.rows) | set(self.parsed))
        parts = []
        for n in nums:
            if n in self.parsed:
                open_tag, cells = self.parsed[n]
                ordered = sorted(cells.items(), key=lambda kv: _col(_ref_split(kv[0])[0]))
                parts.append(open_tag + "".join(c for _, c in ordered) + "</row>")
            else:
                parts.append(self.rows[n])
        body = "".join(parts)
        if self.strip_cache:
            body = re.sub(r"(<c\b[^>]*?)\st=\"(?:str|e|b|n)\"([^>]*>)(?=<f)", r"\1\2", body)
            body = re.sub(r"(<f\b[^>]*?(?:/>|>.*?</f>))<v>[^<]*</v>", r"\1", body, flags=re.S)
        return self.head + "<sheetData>" + body + "</sheetData>" + self.tail


class Book:
    def __init__(self, data):
        zin = zipfile.ZipFile(io.BytesIO(data))
        self.items = [(it, zin.read(it.filename)) for it in zin.infolist()]
        self.sheets = {}
        wb = self.part("xl/workbook.xml").decode("utf8")
        rels = self.part("xl/_rels/workbook.xml.rels").decode("utf8")
        self.paths = {}
        for m in re.finditer(r'<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]*)"', wb):
            target = re.search(r'Id="%s"[^>]*?Target="([^"]*)"|Target="([^"]*)"[^>]*?Id="%s"'
                               % (m.group(2), m.group(2)), rels)
            t = target.group(1) or target.group(2)
            self.paths[m.group(1).replace("&amp;", "&")] = "xl/" + t.lstrip("/").replace("xl/", "", 1)

    def part(self, name):
        for it, d in self.items:
            if it.filename == name:
                return d
        raise KeyError(name)

    def sheet(self, name):
        if name not in self.sheets:
            self.sheets[name] = Sheet(self.part(self.paths[name]).decode("utf8"))
        return self.sheets[name]

    def save(self):
        out = io.BytesIO()
        changed = {self.paths[n]: s.xml().encode("utf8") for n, s in self.sheets.items()}
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for it, d in self.items:
                if it.filename in changed:
                    d = changed[it.filename]
                elif it.filename == "xl/workbook.xml":
                    d = re.sub(rb"<calcPr\b[^>]*/>", lambda m: re.sub(
                        rb'\s*fullCalcOnLoad="[^"]*"', b"", m.group(0))[:-2] + b' fullCalcOnLoad="1"/>', d)
                z.writestr(it, d)
        return out.getvalue()


# --------------------------------------------------------------------------
# Report filling
# --------------------------------------------------------------------------
def _days_between(a, b):
    """Days d with a < d <= b (or b < d <= a with sign -1)."""
    if b >= a:
        return [a + dt.timedelta(days=k) for k in range(1, (b - a).days + 1)], 1
    return [b + dt.timedelta(days=k) for k in range(1, (a - b).days + 1)], -1


def fill(energy, ipp4_tpl, nepco_tpl, inputs=None):
    """Returns (ipp4_xlsx_bytes, nepco_xlsx_bytes, summary dict)."""
    if isinstance(inputs, str):
        inputs = json.loads(inputs)
    inp = _merge(DEFAULTS, inputs or {})
    warn = set()
    notes = []
    bill = Billing(energy)

    days = bill.complete_days()
    if inp["day"]:
        day = dt.date.fromisoformat(inp["day"])
        if not bill.in_file(day):
            raise ValueError(f"{day:%d-%b-%Y} is not in the billing file "
                             f"(it covers {bill.calc.times[0]:%d-%b} to {bill.calc.times[-1]:%d-%b-%Y})")
    else:
        if not days:
            raise ValueError("No complete day found in the billing file")
        day = days[-1]
    start = dt.datetime.combine(day, dt.time())
    nxt = start + dt.timedelta(days=1)
    dc = _f(inp["dc_mw"]) or 240.892

    # ---- billing figures -------------------------------------------------
    gen = bill.gen_engines(day, warn)
    runh = bill.run_hours(day, warn)
    export = bill.export_mwh(day, warn)
    aux = bill.aux_mwh(day, warn)
    imp = bill.import_mwh(day, warn)
    ds = bill.daysum.get(day.day)
    actual_hr = ds[6] if ds and _num(ds[6]) else None
    ghr = ds[7] if ds and _num(ds[7]) else None
    mtd = [bill.daysum[d][2] for d in range(1, day.day + 1) if d in bill.daysum and _num(bill.daysum[d][2])]
    mtd_cf = sum(mtd) / (len(mtd) * 24 * dc) if mtd else None

    ng_sm3 = bill.info.at(nxt, "IC")
    if ng_sm3 is None:
        ng_sm3 = bill.counter_diff(bill.info, "HS", start, nxt, warn, "Gas volume")
    ng_gj = bill.counter_diff(bill.info, "HT", start, nxt, warn, "Gas energy")
    lfo_kg = bill.calc.day_sum(day, "FA", warn, "LFO consumption")
    pilot_kg = bill.calc.day_sum(day, "FB", warn, "Pilot fuel")
    snap = start - dt.timedelta(minutes=30)
    gas_props = []
    for c in ("HQ", "HO", "IK"):
        v = bill.info.at(snap, c)
        if v is None:
            v = bill.info.at(start, c)
            if v is not None:
                warn.add("Gas LHV/HHV/methane: no reading at 23:30 the day before, used 00:00 of the report day")
        gas_props.append(v)
    lhv, hhv, ch4 = gas_props
    amb_rows = [snap + dt.timedelta(minutes=30 * k) for k in range(48)]
    amb = [bill.calc.at(t, "DO") for t in amb_rows]
    amb = [v for v in amb if v is not None]
    amb_avg = sum(amb) / len(amb) if amb else None

    # per-engine LFO (counter over the previous day, as in the plant's report)
    prev0 = start - dt.timedelta(days=1)
    lfo_eng = []
    for e in range(ENGINES):
        c = _letters(_col("CR") + e)
        a, b = bill.info.at(prev0, c), bill.info.at(start, c)
        if a is not None and b is not None:
            lfo_eng.append(b - a)
        elif bill.in_file(day - dt.timedelta(days=1)):
            lfo_eng.append(bill.info.day_sum(day - dt.timedelta(days=1), _letters(_col("DI") + e)))
        else:
            lfo_eng.append(None)
    if any(v is None for v in lfo_eng):
        warn.add("LFO per engine (row 24): the previous day is not in this billing file")

    hourly = []
    for h in range(25):
        t = start + dt.timedelta(hours=h)
        hourly.append(sum(v for v in (bill.info.at(t - dt.timedelta(minutes=30), "AJ"),
                                      bill.info.at(t, "AJ")) if v is not None))

    # ---- carried-over values ---------------------------------------------
    base = inp["base"]
    if not base.get("date"):
        raise ValueError("Enter the date under 'Carried from the last report' (Values at end of)")
    bdate = dt.date.fromisoformat(base["date"])
    span, sign = _days_between(bdate, day)
    if sign < 0 and any(d.month == 1 and d.day == 1 for d in span):
        raise ValueError("The carried values are from a later year than the report date. "
                         "Enter the values at the end of a day in the report's year.")
    missing = [d for d in span if not bill.in_file(d)]
    if missing:
        raise ValueError(
            f"Running hours and YTD export are carried from {bdate:%d-%b-%Y}, but "
            f"{missing[0]:%d-%b-%Y} is not in this billing file. Update the "
            f"'Carried from the last report' values to a day inside the file.")
    run_total, ytd = [], _f(base["ytd_export_mwh"])
    for e in range(ENGINES):
        v = _f(base["run_hours"][e])
        run_total.append(None if v is None else v)
    for d in span:
        if d == day:
            rh, ex = runh, export
        else:
            w2 = set()
            rh, ex = bill.run_hours(d, w2), bill.export_mwh(d, w2)
        for e in range(ENGINES):
            if run_total[e] is not None:
                run_total[e] += sign * rh[e]
        if ytd is not None:
            if sign > 0 and d.month == 1 and d.day == 1:
                ytd = 0.0  # new year: YTD starts again
            ytd += sign * ex
    lti = _f(base["lti_days"])
    if lti is not None:
        lti += (day - bdate).days
    doy = day.timetuple().tm_yday
    ytd_cf = ytd / (doy * 24 * dc) if ytd is not None else None
    if ytd is None:
        warn.add("Plant YTD capacity factor left empty: 'YTD exported energy' is not set")

    # ---- IPP4 report -----------------------------------------------------
    book = Book(ipp4_tpl)
    sh = book.sheet("Sheet1")
    sh.strip_cache = True
    E = [_letters(_col("E") + e) for e in range(ENGINES)]
    eng = inp["eng"]
    sh.set("C2", start)
    sh.set("H2", start)
    for e, c in enumerate(E):
        sh.set(f"{c}6", run_total[e])
        sh.set(f"{c}7", _f(eng["maint"][e]) or 0)
        sh.set(f"{c}8", f"=24-{c}7-{c}10")
        sh.set(f"{c}9", round(gen[e], 3))
        sh.set(f"{c}10", runh[e])
        sh.set(f"{c}18", _f(eng["fault"][e]) or 0)
        sh.set(f"{c}19", f"=(24-{c}7)/24*100")
        sh.set(f"{c}20", f"={c}9/(24*{ENGINE_MW})*100")
        sh.set(f"{c}24", None if lfo_eng[e] is None else round(lfo_eng[e], 3))
        sh.set(f"{c}26", _f(eng["nox"][e]))
        sh.set(f"{c}27", _f(eng["sox"][e]))
        sh.set(f"{c}29", _f(eng["nh3"][e]))
        sh.set(f"M{48 + e}", runh[e])
    sh.set("U7", "=SUM(E7:T7)")
    sh.set("U9", "=SUM(E9:T9)")
    sh.set("U10", "=SUM(E10:T10)")
    sh.set("U18", "=SUM(E18:T18)")
    sh.set("U19", f"=1-U7/({ENGINES}*24)")
    sh.set("U20", f"=I16/(24*{dc})")
    sh.set("U23", ng_sm3)
    sh.set("U24", "=SUM(E24:T24)")
    sh.set("U29", "=SUM(E29:T29)")
    sh.set("D16", "=E16/U9*100")
    sh.set("E16", round(aux, 3))
    sh.set("I16", round(export, 3))
    sh.set("M16", round(imp, 3))
    sh.set("Q16", None if actual_hr is None else round(actual_hr))
    sh.set("S16", None if ghr is None else round(ghr))
    sh.set("U16", "=Q16-S16")
    sh.set("W5", None if ytd_cf is None else round(ytd_cf, 4))
    sh.set("W6", mtd_cf)
    sh.set("W7", "=U20")
    sh.set("W8", "=U19")
    sh.set("W9", "=U9")
    sh.set("W10", "=I16")
    sh.set("W11", "=E16")
    sh.set("W12", "=M16")
    sh.set("W13", ng_sm3)
    sh.set("W14", round((lfo_kg + pilot_kg) / 1000, 3))
    sh.set("W15", _f(inp["vomc_kusd"]))
    sh.set("W16", "=Q16")
    sh.set("W17", "=S16")
    sh.set("W18", "=U16")
    sh.set("W19", lti)
    # utility water
    for k in range(4):
        r = 33 + k
        sh.set(f"E{r}", _f(inp["water_prev"][k]))
        sh.set(f"G{r}", _f(inp["water_new"][k]))
        sh.set(f"I{r}", f'=IF(G{r}="","",G{r}-E{r})')
    sh.set("I37", _f(inp["ro_reject"]))
    # gas properties, LFO details
    sh.set("M32", None if lhv is None else round(lhv, 3))
    sh.set("M34", None if hhv is None else round(hhv, 3))
    sh.set("M36", None if ch4 is None else round(ch4, 3))
    lfo_aux = _f(inp["lfo_aux_kg"]) or 0
    sh.set("S32", int(pilot_kg))
    sh.set("S34", lfo_aux)
    if lfo_aux > lfo_kg:
        warn.add(f"LFO aux consumption ({lfo_aux:g} kg) is more than the billing LFO total "
                 f"({lfo_kg:.0f} kg): LFO engine consumption set to 0")
    sh.set("S36", max(0, round(lfo_kg - lfo_aux)))
    # aux boilers
    for k in range(2):
        r = 40 + k
        sh.set(f"E{r}", _f(inp["boiler_gas_prev"][k]))
        sh.set(f"G{r}", _f(inp["boiler_gas_new"][k]))
        sh.set(f"I{r}", f'=IF(G{r}="","",G{r}-E{r})')
        sh.set(f"L{r}", _f(inp["boiler_lfo_prev"][k]))
        sh.set(f"N{r}", _f(inp["boiler_lfo_new"][k]))
        sh.set(f"P{r}", f'=IF(N{r}="","",N{r}-L{r})')
    # weather and tanks
    sh.set("D43", amb_avg)
    sh.set("D44", _f(inp["humidity"]))
    sh.set("G43", _f(inp["hfo_tank_service"]))
    sh.set("G44", _f(inp["hfo_tank_filling"]))
    sh.set("J43", _f(inp["sludge_pct"]))
    sh.set("J44", _f(inp["nh3_tank_pct"]))
    for ref, v in zip(("M43", "M44", "P43", "P44"), inp["hfo_tank_pct"]):
        sh.set(ref, _f(v))
    sh.set("S43", _f(inp["lfo_tank_pct"][0]))
    sh.set("S44", _f(inp["lfo_tank_pct"][1]))
    # hourly profile
    for h in range(25):
        sh.set(f"C{46 + h}", start + dt.timedelta(hours=h))
        sh.set(f"D{46 + h}", round(hourly[h], 3))
    # activities
    lines = [l.strip() for l in (inp["activities"] or "").splitlines() if l.strip()][:10]
    for k in range(10):
        sh.set(f"E{79 + k}", lines[k] if k < len(lines) else None)
    ipp4_bytes = book.save()

    # ---- NEPCO report ----------------------------------------------------
    nb = Book(nepco_tpl)
    ns = nb.sheet("Fuel and Energy PEAKING PLANT")
    ns.strip_cache = True
    ns.set("L5", f"Date: {day:%d/%m/%Y}")
    nep = inp["nepco"]
    no_mvar = []
    for k, (main, check) in enumerate((("D", "E"), ("I", "J"), ("N", "O"), ("S", "T"))):
        r = 11 + 2 * k
        vals = []
        for t in (start, nxt):
            v = bill.calc.at(t, main)
            if v is None:
                v = bill.calc.at(t, check)
            if v is None:
                v, tt = bill.calc.last_at_or_before(t, main)
                warn.add(f"NEPCO transformer {k + 1} meter: no reading at {t:%d-%b %H:%M}"
                         + (f", used {tt:%d-%b %H:%M}" if tt else ""))
            vals.append(None if v is None else _half_up(v))
        ns.set(f"C{r}", vals[0])
        ns.set(f"G{r}", vals[1])
        ns.set(f"C{r + 1}", _f(nep["mvar_prev"][k]))
        mv = _f(nep["mvar_new"][k])
        ns.set(f"G{r + 1}", mv if mv is not None else _f(nep["mvar_prev"][k]))
        if mv is None:
            no_mvar.append(f"AET 90{k + 1}")
    if no_mvar:
        notes.append("NEPCO MVArh not entered for " + ", ".join(no_mvar) + ": previous reading copied (day total 0)")
    tot_rows = (21, 22, 25, 26, 27, 28, 29, 30)
    tot_cols = ("EH", "EI", "EJ", "EK", "EN", "EO", "EQ", "EP")
    tot_end, est = [], []
    for k, (r, c) in enumerate(zip(tot_rows, tot_cols)):
        prev = _f(nep["tot_prev"][k])
        new = _f(nep["tot_new"][k])
        if new is None and prev is not None:
            new = prev + _half_up(bill.calc.day_sum(day, c) / 2)
            est.append(str(r))
        ns.set(f"C{r}", prev)
        ns.set(f"G{r}", new)
        tot_end.append(new)
    if est:
        notes.append("NEPCO fuel totalizers not entered (rows " + ", ".join(est)
                     + "): end readings estimated from the billing flow meters")
    ns.set("C34", None if ng_gj is None else round(ng_gj, 1))
    ns.set("C36", ng_sm3 if ng_sm3 is not None else None)

    # Tanks log: append rows after the template's last day
    ts = nb.sheet("Tanks")
    last = ts.max_row()
    tpl_open = ts.rows[last][:ts.rows[last].index(">") + 1]
    styles = {}
    for cm in _CELL_RE.finditer(ts.rows[last]):
        tag = cm.group(0)[:cm.group(0).index(">")]
        styles[_ref_split(_attr(tag, "r"))[0]] = _attr(tag, "s")
    last_cell = ts.get(f"A{last}")
    last_serial = float(re.search(r"<v>([^<]*)</v>", last_cell).group(1)) if last_cell else 0
    last_date = dt.date(1899, 12, 30) + dt.timedelta(days=int(last_serial))
    t = nep["tanks"]
    today_row = {
        "date": day.isoformat(),
        "hfo_pct": t["hfo_pct"], "hfo_temp": t["hfo_temp"], "hfo_trucks": t["hfo_trucks"],
        "lfo_pct": t["lfo_pct"], "lfo_temp": t["lfo_temp"], "lfo_kg": t["lfo_kg"],
        "lfo_trucks": t["lfo_trucks"], "nebras_hfo_kg": t["nebras_hfo_kg"],
        "nepco_hfo_kg": t["nepco_hfo_kg"],
    }
    hist = {h["date"]: h for h in nep.get("history") or [] if isinstance(h, dict) and h.get("date")}
    hist[today_row["date"]] = today_row
    rows = [hist[k] for k in sorted(hist) if dt.date.fromisoformat(k) > last_date
            and dt.date.fromisoformat(k) <= day]
    if day <= last_date:
        warn.add(f"Tanks log already ends on {last_date:%d-%b-%Y}; no row added")
    r = last
    for h in rows:
        r += 1
        ts.add_row(r, tpl_open)
        st = lambda c: styles.get(c)
        hp, ht, lp = h["hfo_pct"], h["hfo_temp"], h["lfo_pct"]
        ts.set(f"A{r}", dt.date.fromisoformat(h["date"]), st("A"))
        for (lv, lm, q, tc), k in zip((("B", "C", "D", "E"), ("F", "G", "H", "I"),
                                       ("J", "K", "L", "M"), ("N", "O", "P", "Q")), range(4)):
            ts.set(f"{lv}{r}", _f(hp[k]), st(lv))
            ts.set(f"{lm}{r}", f"=13.888*0.01*{lv}{r}", st(lm))
            ts.set(f"{q}{r}", f"=15.15*15.15*3.14*{lm}{r}", st(q))
            ts.set(f"{tc}{r}", _f(ht[k]), st(tc))
        ts.set(f"R{r}", _f(h["hfo_trucks"]) or 0, st("R"))
        ts.set(f"S{r}", f"=IF(R{r}=0,0,AD{r}/R{r})", st("S"))
        for (lv, lm, q, tc), k in zip((("T", "U", "V", "W"), ("X", "Y", "Z", "AA")), range(2)):
            ts.set(f"{lv}{r}", _f(lp[k]), st(lv))
            ts.set(f"{lm}{r}", f"=13.888*0.01*{lv}{r}", st(lm))
            ts.set(f"{q}{r}", f"=13.15*13.15*3.14*{lm}{r}", st(q))
            ts.set(f"{tc}{r}", _f(h["lfo_temp"]), st(tc))
        ts.set(f"AB{r}", _f(h["lfo_kg"]) or 0, st("AB"))
        ts.set(f"AC{r}", _f(h["lfo_trucks"]) or 0, st("AC"))
        ts.set(f"AD{r}", _f(h["nebras_hfo_kg"]) or 0, st("AD"))
        ts.set(f"AE{r}", _f(h["nepco_hfo_kg"]) or 0, st("AE"))
        ts.set(f"AF{r}", 0, st("AF"))
        ts.set(f"AG{r}", 0, st("AG"))
    if r != last:
        ts.head = re.sub(r'<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"/>',
                         lambda m: f'<dimension ref="{m.group(1)}:{m.group(2)}{r}"/>', ts.head)
    nepco_bytes = nb.save()

    # ---- summary and values to carry to the next report ------------------
    keep_hist = sorted(hist.values(), key=lambda h: h["date"])[-400:]
    carry = {
        "base": {"date": day.isoformat(),
                 "run_hours": [None if v is None else round(v, 4) for v in run_total],
                 "ytd_export_mwh": None if ytd is None else round(ytd, 3), "lti_days": lti},
        "water_prev": [_f(v) if _f(v) is not None else _f(p) for v, p in zip(inp["water_new"], inp["water_prev"])],
        "boiler_gas_prev": [_f(v) if _f(v) is not None else _f(p) for v, p in zip(inp["boiler_gas_new"], inp["boiler_gas_prev"])],
        "boiler_lfo_prev": [_f(v) if _f(v) is not None else _f(p) for v, p in zip(inp["boiler_lfo_new"], inp["boiler_lfo_prev"])],
        "hfo_tank_service": inp["hfo_tank_service"], "hfo_tank_filling": inp["hfo_tank_filling"],
        "lfo_aux_kg": inp["lfo_aux_kg"], "dc_mw": dc,
        "nepco": {
            "mvar_prev": [_f(v) if _f(v) is not None else _f(p) for v, p in zip(nep["mvar_new"], nep["mvar_prev"])],
            "tot_prev": tot_end,
            "history": keep_hist,
        },
    }
    summary = {
        "day": day.strftime("%d-%m-%Y"),
        "day_iso": day.isoformat(),
        "gross_mwh": round(sum(gen), 3),
        "export_mwh": round(export, 3),
        "aux_mwh": round(aux, 3),
        "import_mwh": round(imp, 3),
        "run_hours": round(sum(runh), 2),
        "ng_sm3": ng_sm3,
        "lfo_t": round((lfo_kg + pilot_kg) / 1000, 3),
        "warnings": sorted(warn) + notes,
        "ipp4_filename": f"IPP4_daily_report_{day:%d-%b-%Y}.xlsx",
        "nepco_filename": f"NEPCO_daily_report_{day:%d-%m-%Y}.xlsx",
        "carry": carry,
        "days_in_file": [d.isoformat() for d in days],
    }
    return ipp4_bytes, nepco_bytes, summary


def defaults_json():
    return json.dumps(DEFAULTS)


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    p.add_argument("energy", help="EnergyCharge billing workbook")
    p.add_argument("--day", help="report date YYYY-MM-DD (default: last complete day)")
    p.add_argument("--inputs", help="JSON file with the typed readings")
    p.add_argument("--templates", default="templates")
    a = p.parse_args()
    inputs = json.load(open(a.inputs)) if a.inputs else {}
    if a.day:
        inputs["day"] = a.day
    t = a.templates.rstrip("/")
    i_b, n_b, s = fill(a.energy, open(f"{t}/ipp4.xlsx", "rb").read(),
                       open(f"{t}/nepco.xlsx", "rb").read(), inputs)
    open(s["ipp4_filename"], "wb").write(i_b)
    open(s["nepco_filename"], "wb").write(n_b)
    s.pop("carry")
    print(json.dumps(s, indent=1, default=str))

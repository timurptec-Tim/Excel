"""Independent reading of an RLIC status workbook (plain Python, written from the rules in the README, not from the VBA).
read(path, unit) -> {well key: {date: [rate, IWHP psig, choke]}} with None for a blank; plus counts of the rows that must be refused.
"""
import datetime as dt, re, openpyxl


def key(s):
    m = re.fullmatch(r"([A-Z]*)0*(\d+)([A-Z0-9]*)", re.sub(r"[^A-Z0-9]", "", str(s).upper()))
    return None if not m else ("" if m[1] in ("RLIC", "XX") else m[1]) + m[2] + m[3]


def number(v, iwhp, unit):
    if v is None or isinstance(v, (bool, dt.date)): return None
    if isinstance(v, str):
        t = v.replace("\xa0", " ").strip().lower()
        if iwhp:
            m = re.fullmatch(r"(.*?)\s*(psia|psig|psi)", t)
            if m: t = m[1]; unit = m[2] if m[2] != "psi" else unit
        elif t.endswith("%"): t = t[:-1].strip()
        if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+(\.\d*)?", t): t = t.replace(",", "")
        if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?", t): return None
        v = float(t)
    return v - 14.696 if iwhp and unit == "psia" else float(v)


def day(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, (int, float)) and not isinstance(v, bool): return (dt.datetime(1899, 12, 30) + dt.timedelta(v)).date()
    if isinstance(v, str):
        for f in ("%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d.%m.%Y", "%d %b %Y", "%m/%d/%Y"):
            try: return dt.datetime.strptime(v.strip(), f).date()
            except ValueError: pass
    return None


def read(path, unit="psig", wells=None, today=None):
    today, out = today or dt.date.today(), {}
    n = dict(no_well=0, bad_date=0, future=0, other=0, conflict=0, unread=0, rows=0)
    for ws in openpyxl.load_workbook(path, data_only=True).worksheets:
        R = list(ws.iter_rows(values_only=True)); H = R[1] if len(R) > 1 else ()
        for s in [i for i, h in enumerate(H) if str(h).strip().upper() == "WELL"]:
            col = {}
            for j in range(s + 1, len(H)):
                h = str(H[j] or "").strip().upper()
                if h in ("", "WELL"): break
                for k in ("DATE", "RATE", "IWHP", "CHOKE"):
                    if h.startswith(k): col.setdefault(k, j)
            for r in R[2:]:
                if r[s] is None:
                    n["no_well"] += r[col["DATE"]] is not None; continue
                w, d = key(r[s]), day(r[col["DATE"]])
                if wells is not None and w not in wells: n["other"] += 1; continue
                if d is None: n["bad_date"] += 1; continue
                if d > today: n["future"] += 1; continue
                n["rows"] += 1; rec = out.setdefault(w, {}).setdefault(d, [None, None, None])
                for i, k in enumerate(("RATE", "IWHP", "CHOKE")):
                    if k not in col: continue
                    raw = r[col[k]]; x = number(raw, k == "IWHP", unit)
                    if x is not None and x < (-14.7 if k == "IWHP" else 0): x = None      # impossible negative value
                    if x is None: n["unread"] += raw is not None and str(raw).strip() != ""; continue
                    if rec[i] is not None and abs(rec[i] - x) > 1e-9: n["conflict"] += 1
                    rec[i] = x
    return out, n

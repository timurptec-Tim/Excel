"""Fill a COPY with other compositions, temperatures, limits, PROSPER numbers and step-rate tests, let LibreOffice calculate it, and compare the
CO2-well sheets with an independent model in plain Python.
Usage: python3 tests/check_acidgas.py <workbook.xlsx> <filled copy to write.xlsx> [scenario 1|2|3]

Independent means: cubic equation by bisection-safe Newton with every root examined, derivatives by finite differences instead of formulas, 120 small depth steps instead of 2,
rates by bisection, the reservoir integral with 1 psi steps, the phase check with 60 passes. With CoolProp installed (optional) the pure-component densities are compared with the reference equations too.
"""
import sys, math, os, re, subprocess, statistics as st, datetime as dt
import openpyxl

SRC, OUT = sys.argv[1:3]
SC = int(sys.argv[3]) if len(sys.argv) > 3 else 1
R, G2 = 10.7316, math.sqrt(2)
wb, val = openpyxl.load_workbook(SRC), openpyxl.load_workbook(SRC, data_only=True)
# ---- scenarios: what the user might type
SCEN = {1: {},
        2: {"XX-3": dict(CO2=70, H2S=27, GAS_SG=1.4195, WHT=88, PRES=2350, TRES=195, TBG_ID=3.958, TBG_ROUGH=.0018, MD_PERF=8100, TVD_PERF=7000), "XX-4": dict(CO2=40, H2S=55, GAS_SG=1.284, WHT=105, PRES=1500, TRES=170, FRIC_MULT=1.1)},
        3: {"XX-3": dict(CO2=96, H2S=0, GAS_SG=1.4865, WHT=75, PRES=2300, TBG_ID=3.476), "XX-4": dict(CO2=60, H2S=30, GAS_SG=1.55, WHT=84, PRES=4200)}}[SC]
LIM = {1: {"XX-3": (.385, None, None), "XX-4": (.65, 1400, None)}, 2: {"XX-3": (.70, None, 25), "XX-4": (.45, 1500, None)}, 3: {"XX-3": (.52, 1100, None), "XX-4": (.75, None, None)}}[SC]
PROS = {1: {"XX-3": (25.1, 2310.0), "XX-4": (20.0, 2900.0)}, 2: {"XX-3": (22.0, 3100.0)}, 3: {}}[SC]
ks = [c.value for c in val["Wells"][5]]
WR = {r[1].value: r[0].row for r in val["Wells"].iter_rows(min_row=6, max_row=20)}
GAS = ["XX-3", "XX-4"]
W = {w: {k: val["Wells"].cell(WR[w], i + 1).value for i, k in enumerate(ks)} for w in GAS}
for w, d in SCEN.items():
    for k, v in d.items():
        W[w][k] = v; wb["Wells"].cell(WR[w], ks.index(k) + 1).value = v
key = lambda ws, k0: (lambda top: (top, [c.value for c in ws[top]]))(next(c.row for c in ws["A"] if c.value == k0))
ot, ok_ = key(val["Operating_Limits"], "OL_WELL")
OR = {r[0].value: r[0].row for r in val["Operating_Limits"].iter_rows(min_row=ot + 1, max_row=ot + 15)}
for w, (fg, hm, qm) in LIM.items():
    for k, v in (("OL_FG", fg), ("OL_HMAX", hm), ("OL_QMAX", qm)): wb["Operating_Limits"].cell(OR[w], ok_.index(k) + 1).value = v
pr = wb["Prosper_Results"]
for w, (q, b) in PROS.items():
    row = next(r[0].row for r in pr.iter_rows(min_row=5, max_row=30) if r[0].value in (w, None) or str(r[0].value).startswith("=")); row = [r[0].row for r in val["Prosper_Results"].iter_rows(min_row=1, max_row=30) if r[0].value == w] or [row]
    pr.cell(row[0], 1).value, pr.cell(row[0], 5).value, pr.cell(row[0], 6).value = w, q, b
    pr.cell(row[0], 18).value = f'=INDEX(Calibration!$AE$6:$AE$20,MATCH("{w}",Calibration!$A$6:$A$20,0))'        # RES_SIG: the results belong to today's inputs
assert [c.value for c in val["Calibration"][5]][30] == "CAL_SIG_NOW" and val["Prosper_Results"]["R4"].value == "RES_SIG"
IW = [1125, 1175, 1210, 1260, 1310, 1420, 1530, 1600]
eos = wb["Acid_Gas_EOS"]
lab = {str(r[0].value): r[0].row for r in val["Acid_Gas_EOS"].iter_rows(max_col=1) if r[0].value not in (None, "")}
riw = lab["IWHP (psig), type your own"] + 1
for i, h in enumerate(IW): eos.cell(riw + i, 1).value = h
wb["Acid_Gas_EOS"].cell(lab["Well shown in the depth profile"], 2).value = "XX-4"
TS = 80
# ---- independent equation of state (constants read from table 7 of the sheet)
rc = lab["Component"] + 1
C = [{k: val["Acid_Gas_EOS"].cell(rc + i, c).value for k, c in dict(Tc=4, Pc=5, w=6, M=7, Vc=8, c1=9).items()} for i in range(4)]
for c in C: c["Tc"] += 459.67
KIJ = [[0, .0974, .105, .130], [.0974, 0, .080, .0833], [.105, .080, 0, .003], [.130, .0833, .003, 0]]
CP = [(-3.3374e-06, 0.0096584, 4.6488), (1.6083e-06, -0.00016944, 7.7751), (6.795e-06, -0.0021859, 7.7474), (2.9402e-06, 0.01314, 4.6388)]


class Gas:
    def __init__(s, co2, h2s, c1, c2):
        s.z = [x / 100 for x in (co2, h2s, c1, c2)]; s.M = sum(z * c["M"] for z, c in zip(s.z, C)); s.memo = {}
        t = [z * c["Vc"] ** (2 / 3) for z, c in zip(s.z, C)]; S = sum(t)
        s.Tcm = sum(x * c["Tc"] for x, c in zip(t, C)) / S; s.Vcm = sum(x * c["Vc"] for x, c in zip(t, C)) / S; s.Pcm = (.2905 - .085 * sum(z * c["w"] for z, c in zip(s.z, C))) * R * s.Tcm / s.Vcm; s.c1 = sum(z * c["c1"] for z, c in zip(s.z, C))
        s.b = sum(z * .077796 * R * c["Tc"] / c["Pc"] for z, c in zip(s.z, C))
    def ai(s, T): return [.457235 * (R * c["Tc"]) ** 2 / c["Pc"] * (1 + (.37464 + 1.54226 * c["w"] - .26992 * c["w"] ** 2) * (1 - math.sqrt(T / c["Tc"]))) ** 2 for c in C]
    def a(s, T): a = s.ai(T); return sum(s.z[i] * s.z[j] * math.sqrt(a[i] * a[j]) * (1 - KIJ[i][j]) for i in range(4) for j in range(4))
    def Z(s, P, T, a=None, b=None):
        a, b = (s.a(T), s.b) if a is None else (a, b); A, B = a * P / (R * T) ** 2, b * P / (R * T); f = lambda Z: Z ** 3 - (1 - B) * Z * Z + (A - 3 * B * B - 2 * B) * Z - (A * B - B * B - B ** 3)
        N, top, roots = 70, 1.3 + 3 * B, []; xs = [B * (1 + 1e-9) + (top - B) * (k / N) ** 2 for k in range(N + 1)]; fs = [f(x) for x in xs]
        for k in range(N):
            if fs[k] == 0 or fs[k] * fs[k + 1] < 0:
                lo, hi, sg = xs[k], xs[k + 1], fs[k + 1] > 0
                for _ in range(40): m = (lo + hi) / 2; lo, hi = (lo, m) if (f(m) > 0) == sg else (m, hi)
                roots.append((lo + hi) / 2)
        gibbs = lambda Z: Z - 1 - math.log(Z - B) - A / (2 * G2 * B) * math.log((Z + (1 + G2) * B) / (Z + (1 - G2) * B))
        return min(roots, key=gibbs), A, B
    def rho(s, P, T):
        v = s.Z(P, T)[0] * R * T / P; a, b = s.a(T), s.b; p = lambda v: R * T / (v - b) - a / (v * v + 2 * b * v - b * b); h = v * 1e-5
        d = -v * v * (p(v + h) - p(v - h)) / (2 * h) / (R * s.Tcm); K = R * s.Tcm / s.Pcm
        return s.M / (v + K * (s.c1 - (.004 + s.c1) * math.exp(-2 * d)) - K * (.3074 - s.Pcm * s.Vcm / (R * s.Tcm)) * .35 / (.35 + d))
    def mu(s, r, T):
        f = lambda c: c["M"] ** .5 * (c["Pc"] / 14.696) ** (2 / 3) / (c["Tc"] / 1.8) ** (1 / 6)
        def low(c, t): x = t / c["Tc"]; return (34e-5 * x ** .94 if x <= 1.5 else 17.78e-5 * (4.58 * x - 1.67) ** .625) * f(c)
        lw = lambda t: sum(z * math.sqrt(c["M"]) * low(c, t) for z, c in zip(s.z, C)) / sum(z * math.sqrt(c["M"]) for z, c in zip(s.z, C))
        m0 = lw(520) + (lw(640) - lw(520)) * (T - 520) / 120; x = r / s.M * sum(z * c["Vc"] for z, c in zip(s.z, C))
        xi = (sum(z * c["Tc"] for z, c in zip(s.z, C)) / 1.8) ** (1 / 6) / (math.sqrt(s.M) * (sum(z * c["Pc"] for z, c in zip(s.z, C)) / 14.696) ** (2 / 3))
        return m0 + ((.1023 + .023364 * x + .058533 * x * x - .040758 * x ** 3 + .0093324 * x ** 4) ** 4 - 1e-4) / xi
    def h(s, P, T):                                          # enthalpy, Btu/lb
        Z, A, B = s.Z(P, T); d = .02; a, da = s.a(T), (s.a(T + d) - s.a(T - d)) / (2 * d)
        res = R * T * (Z - 1) + (T * da - a) / (2 * G2 * s.b) * math.log((Z + (1 + G2) * B) / (Z + (1 - G2) * B)); q = [sum(z * c[k] for z, c in zip(s.z, CP)) for k in range(3)]
        return (res / 5.40395 + q[0] * T ** 3 / 3 + q[1] * T * T / 2 + q[2] * T) / s.M
    def split(s, P, T, n=60):                                # phase stability, successive substitution
        ai = s.ai(T); bi = [.077796 * R * c["Tc"] / c["Pc"] for c in C]; z = [max(x, 1e-12) for x in s.z]
        def lnphi(y):
            S = [sum(y[j] * math.sqrt(ai[i] * ai[j]) * (1 - KIJ[i][j]) for j in range(4)) for i in range(4)]; a = sum(y[i] * S[i] for i in range(4)); b = sum(y[i] * bi[i] for i in range(4)); Z, A, B = s.Z(P, T, a, b)
            L = math.log((Z + (1 + G2) * B) / (Z + (1 - G2) * B)); return [bi[i] / b * (Z - 1) - math.log(Z - B) - A / (2 * G2 * B) * (2 * S[i] / a - bi[i] / b) * L for i in range(4)]
        d = [math.log(x) + f for x, f in zip(z, lnphi(z))]; K = [c["Pc"] / P * math.exp(5.373 * (1 + c["w"]) * (1 - c["Tc"] / T)) for c in C]; top = 0
        for Y in ([x * k for x, k in zip(z, K)], [x / k for x, k in zip(z, K)]):
            for _ in range(n):
                S = sum(Y); N = [math.exp(a - b) for a, b in zip(d, lnphi([y / S for y in Y]))]; move = max(abs(a - b) for a, b in zip(N, Y)); Y = N
                if move < 1e-9: break
            top = max(top, sum(Y))
        return top > 1 + 1e-5


def well(g, X, q, whp, wht, n=40, frac=1.0):
    """Pressure and enthalpy marched down in n steps (midpoint, temperature found from the enthalpy)."""
    w = q * 1e6 / 379.482 * g.M / 86400; D = X["TBG_ID"] / 12; G = w / (math.pi / 4 * D * D); ratio = X["MD_PERF"] / X["TVD_PERF"]; dz = X["TVD_PERF"] * frac / n
    rt = 1 / (D / 2 * 1.17 * 8) + max(.1, math.log(2 * math.sqrt(.04 * 1095 * 24) / X["RW"]) - .29) / 1.4
    P, T = whp + 14.7, wht + 459.67; H = g.h(P, T); head = 0
    def slope(P, T): r = g.rho(P, T); f = .25 / math.log10(X["TBG_ROUGH"] / (3.7 * X["TBG_ID"]) + 5.74 / (1488 * G * D / g.mu(r, T)) ** .9) ** 2; return r / 144, X["FRIC_MULT"] * f * ratio / D * G * G / (2 * 32.174 * r) / 144
    for i in range(n):
        Te = TS + (X["TRES"] - TS) * frac * (i + .5) / n + 459.67; a, b = slope(P, T); P2, T2 = P + (a - b) * dz, T
        for _ in range(3):
            goal = H + dz / 778.17 + 2 * math.pi * (Te - (T + T2) / 2) / rt / 3600 * ratio * dz / w
            for _ in range(3): T2 = max(420, min(1100, T2)); e = g.h(P2, T2); T2 += max(-10, min(10, (goal - e) / ((g.h(P2, T2 + .2) - e) / .2)))
            a, b = slope(max(250, (P + P2) / 2), (T + T2) / 2); P2 = max(250, P + (a - b) * dz)
        if P2 <= 260 or not 420 < T2 < 1100: return 0.0, 0.0, 0.0       # friction eats all the pressure: this rate is not possible
        P, T, H = P2, T2, goal; head += a * dz
    return P - 14.7, T - 459.67, head


class Res:                                                   # reservoir: integral of density / viscosity
    def __init__(s, g, X):
        T = X["TRES"] + 459.67; s.p = [200 + 25 * i for i in range(330)]; m = [(lambda r: r / g.mu(r, T))(g.rho(p, T)) for p in s.p]; x = X["PRES"] + 14.7; r = g.rho(x, T); m0 = r / g.mu(r, T); s.c = [0.0]
        for a, b in zip(m, m[1:]): s.c.append(s.c[-1] + (a + b) / 2 * 25 / m0)
        s.r = s.at(X["PRES"])
    def at(s, p): p += 14.7; i = max(0, min(len(s.p) - 2, int((p - 200) / 25))); return s.c[i] + (s.c[i + 1] - s.c[i]) * (p - s.p[i]) / 25
    def back(s, y): i = max(0, min(len(s.p) - 2, sum(c < y for c in s.c) - 1)); return s.p[i] + 25 * (y - s.c[i]) / (s.c[i + 1] - s.c[i]) - 14.7


def root(f, lo, hi, n=26):                                   # f falls from + to -
    a, b = f(lo), f(hi)
    for k in range(n):
        m = (lo + hi) / 2 if k % 3 == 2 or a == b else min(max(lo + (hi - lo) * a / (a - b), lo + .02 * (hi - lo)), hi - .02 * (hi - lo)); v = f(m)
        if v > 0: lo, a = m, v
        else: hi, b = m, v
        if abs(v) < .02: return m
    return (lo + hi) / 2


# ---- composition, step-rate tests, expected values
sys.setrecursionlimit(10000)
caw = val["Calibration"]; ck = [c.value for c in caw[5]]; TQ = {w: (caw.cell(WR[w], ck.index("TEST_RATE") + 1).value, caw.cell(WR[w], ck.index("TEST_WHP") + 1).value) for w in GAS}
def comp(X):
    rest = 100 - X["CO2"] - X["H2S"]; m = (28.9647 * 100 * X["GAS_SG"] - X["CO2"] * C[0]["M"] - X["H2S"] * C[1]["M"]) / rest if rest > 0 else 0; c2 = rest * max(0, min(1, (m - C[2]["M"]) / (C[3]["M"] - C[2]["M"]))) if rest > 0 else 0
    z = (X["CO2"], X["H2S"], max(0, rest - c2), c2); return z, abs(sum(a * c["M"] for a, c in zip(z, C)) / 2896.47 - X["GAS_SG"]) < .01
gd = wb["AG_SRIT_Data"]
for r in range(6, 30):
    for c in range(1, 9): gd.cell(r, c).value = None
E, STEPS, r = {}, [], 6
for w in GAS:
    X = W[w]; z, fits = comp(X); g = Gas(*z); q, h = TQ[w]; t = X["WHT"]; b, bt, hd = well(g, X, q, h, t); e = E[w] = dict(z=z, fits=fits, g=g, bhp=b, bht=bt, head=hd, two=g.split(h + 14.7, t + 459.67)); e["res"] = Res(g, X)
    e["ii"] = q / (e["res"].at(b) - e["res"].r) if b > X["PRES"] else None
    # step-rate tests: two per well, low and high rates, made with this model (true II and reservoir pressure are known), readings rounded as in the field
    for k, (lo, day, tt) in enumerate(((.7, dt.datetime(2025, 3, 3), t), (1.15, dt.datetime(2025, 9, 9), t - 3))):
        for i in range(5):
            qq = round(q * (lo + .1 * i), 2); hh = 1200 + 45 * i
            if e["ii"]: goal = e["res"].back(e["res"].r + qq / e["ii"]); hh = round(root(lambda x: goal - well(g, X, qq, x, tt + .4 * i, 10)[0], 700, 3000, 14), 0)
            row = (w, day, i + 1, qq, hh, tt + .4 * i, "N" if (w, k, i) == ("XX-4", 1, 4) else "Y", None)
            for c, v in enumerate(row): gd.cell(r, c + 1).value = v
            STEPS.append((r, w, day, k, qq, hh, tt + .4 * i, row[6])); r += 1
wb.save(OUT)
tmp = OUT + ".d"; os.makedirs(tmp, exist_ok=True)
job = subprocess.Popen(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{tmp}/prof", "--convert-to", "xlsx", "--outdir", tmp, OUT], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
# the slow independent part runs while LibreOffice calculates
for w in GAS:
    X, e = W[w], E[w]; g, (q, h), t = e["g"], TQ[w], X["WHT"]; e["dt"] = {d: well(g, X, q, h, t + d, 24)[0] for d in (-20, -10, 10, 20)}
    if e["ii"]:
        need = e["need"] = lambda x: e["res"].back(e["res"].r + x / e["ii"])
        def solve(hh, tt=t):
            f, lo, hi = (lambda x: well(g, X, x, hh, tt, 20)[0] - need(x)), .3, q
            while f(hi) > 0: lo, hi = hi, hi * 1.2
            return root(f, lo, hi)
        e["iw"] = {hh: solve(hh) for hh in IW[::3] + [IW[-1]]}; e["qt"] = {d: solve(h, t + d) for d in (-10, 10)}
        fg, hm, qm = LIM[w]; hm = hm or 1600; glim = fg * X["TVD_PERF"] - 114.7; qf = e["ii"] * max(0, e["res"].at(glim) - e["res"].r); qh = solve(hm); qa, by = min((qf, "fracture"), (qh, "maximum IWHP"), (qm or 1e9, "maximum rate"))
        e["ol"] = dict(glim=glim, qf=qf, qh=qh, qa=qa, by=by, hm=hm, qm=qm, ga=need(qa) if qa > 0 else None, ha=hm if by == "maximum IWHP" else root(lambda hh: need(qa) - well(g, X, qa, hh, t, 20)[0], 500, 4000) if qa > 0 else None)
    if w in PROS: e["eb"] = well(g, X, PROS[w][0], h, t, 24)[0]
    z = e["z"]; up = Gas(z[0] - 5, z[1] + 5, z[2], z[3]); e["h2s"] = well(up, X, q, h, t, 24)[0]
SB = {s[0]: well(E[s[1]]["g"], W[s[1]], *s[4:7], 16)[0] for s in STEPS}
job.wait(timeout=300)
v = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)
EV, bad, n, worst = v["Acid_Gas_EOS"], [], 0, {}
def near(what, got, exp, tol=0, group=None):
    global n; n += 1
    ok = got in (None, "") if exp is None else abs(got - exp) <= tol if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    if group and isinstance(got, (int, float)) and isinstance(exp, (int, float)): worst[group] = max(worst.get(group, 0), abs(got - exp))
    if not ok: bad.append((what, got, exp))
def words(what, got, exp, tol=1.01):                                          # a sentence: same words, numbers within the tolerance of the model
    global n; n += 1; num = r"[+-]?\d[\d,]*\.?\d*"; f = lambda t: ([float(x.replace(",", "")) for x in re.findall(num, t)], re.sub(num, "#", t)); (a, x), (b, y) = f(str(got)), f(exp)
    if x != y or any(abs(i - j) > tol for i, j in zip(a, b)): bad.append((what, got, exp))
row = lambda t: next(r for k, r in lab.items() if k.startswith(t))
OL = {r[0]: dict(zip(ok_, r)) for r in v["Operating_Limits"].iter_rows(min_row=ot + 1, max_row=ot + 15, values_only=True)}
for i, w in enumerate(GAS):
    X, e, c = W[w], E[w], 2 + i; g, (q, h), t = e["g"], TQ[w], X["WHT"]; at = lambda name: EV.cell(row(name), c).value
    crit = abs(e["dt"][-10] - e["dt"][10]) / 20                                      # psi per degF: the closer to the critical point, the coarser the two-step result may be
    tol = 4 + .06 * crit
    for k, nm in enumerate(("CO2", "H2S", "CH4", "C2H6")): near(f"{w} {nm}", EV.cell(rc + k, c).value, e["z"][k], 1e-6)
    near(f"{w} gravity", at("Gas gravity") == "fits", e["fits"]); near(f"{w} density at wellhead", at("Density at the wellhead"), g.rho(h + 14.7, t + 459.67), 2e-3, "wellhead density lb/ft3")
    near(f"{w} BHP", at("BHP (psig)"), e["bhp"], tol, "BHP psi"); near(f"{w} BHT", at("Bottomhole temp"), e["bht"], .5, "BHT degF"); near(f"{w} head", at("Head of"), e["head"], tol); near(f"{w} friction", at("Friction (psi)"), h + e["head"] - e["bhp"], tol)
    near(f"{w} density at depth", at("Density at mid"), g.rho(e["bhp"] + 14.7, e["bht"] + 459.67), .1); near(f"{w} phase", at("Phase at"), "TWO PHASES" if e["two"] else "one phase")
    near(f"{w} sensitivity", at("1 degF warmer"), (e["dt"][-10] - e["dt"][10]) / 20, .4)
    for d, b in e["dt"].items(): near(f"{w} BHP at {d:+d} F", EV.cell(row("Wellhead temperature against") + 1 + [-20, -10, 0, 10, 20].index(d), c).value, b, tol + 6, "BHP at other temperatures psi")
    near(f"{w} H2S up", EV.cell(row("Change (CO2") + 1, c).value, e["h2s"], tol + 3)
    # true top of the two-phase range, 60 passes: the sheet must be on the safe side and not more than 110 psi above
    tp = max((p for T in range(66, 132, 3) for p in range(700, 1500, 20) if g.split(p + 14.7, T + 459.67, 25)), default=None) if SC < 3 or w == "XX-4" else max((p for T in range(60, 100, 2) for p in range(850, 1200, 20) if g.split(p + 14.7, T + 459.67, 25)), default=None)
    top = at("One phase at any"); near(f"{w} one phase above ({top} against {tp})", (tp is None and top == "none seen") or (isinstance(top, (int, float)) and tp is not None and tp <= top <= tp + 110), True)
    stat = "TWO PHASES" if e["two"] else "NO INJECTIVITY" if not e["ii"] else "SENSITIVE" if crit > 20 else "OK" if e["fits"] else "CHECK COMPOSITION"; near(f"{w} status", at("Status"), stat); near(f"{w} advice given", bool(EV.cell(lab["1.  Test point"] + 1 + i, 2).value), True)
    # what repeats an input, and everything that follows from two shown numbers
    G = lambda r, k=0: EV.cell(r, c + 2 * k).value; sh = at("BHP (psig)"); D_ = X["TBG_ID"] / 12; r0 = g.rho(h + 14.7, t + 459.67)
    for nm, x in (("Rate (MMscf/d)", q), ("IWHP (psig)", h), ("Wellhead temperature (degF)", t), ("Reservoir pressure", X["PRES"]), ("CO2 (mol%)", X["CO2"]), ("H2S (mol%)", X["H2S"]), ("BHP above", sh - X["PRES"])): near(f"{w} {nm}", at(nm), x, 1e-6)
    for k, nm in ((2, "CH4 (mol%)"), (3, "C2H6 (mol%)")): near(f"{w} {nm}", at(nm), e["z"][k], 1e-6)
    near(f"{w} velocity", at("Velocity"), q * 1e6 / 379.482 * g.M / 86400 / r0 / (math.pi / 4 * D_ * D_), .03); near(f"{w} erosional velocity", at("Erosional"), 100 / math.sqrt(r0), .01)
    near(f"{w} PROSPER minus this sheet", at("PROSPER minus"), PROS[w][1] - at("BHP of this sheet") if w in PROS else None, 1e-6)
    words(f"{w} in words", EV.cell(lab["1.  Test point"] + 1 + i, 2).value, f"1 degF at the wellhead moves the BHP by {at('1 degF warmer'):.0f} psi" + str(EV.cell(lab["1.  Test point"] + 1 + i, 2).value).partition(" psi")[2] if at("Status") == "SENSITIVE" else str(EV.cell(lab["1.  Test point"] + 1 + i, 2).value))
    for r in (riw - 1, row("Wellhead temperature against"), row("Change (CO2"), rc - 1): near(f"{w} heading row {r}", str(G(r)).split(" (")[0], w)
    for k in range(8):                                                             # table 2, each row: BHP, difference and temperature effect belong to its rate
        qk = G(riw + k)
        if not isinstance(qk, (int, float)): continue
        near(f"{w} row {k} BHP", G(riw + k, 1), e["res"].back(e["res"].r + qk / at("II (MMscf/d per psi)")), 6 + tol); near(f"{w} row {k} against today", G(riw + k, 2), qk - q, 1e-6)
        one = well(g, X, qk, IW[k], t, 20)[0] - well(g, X, qk, IW[k], t + 1, 20)[0]; near(f"{w} row {k} 1 degF", G(riw + k, 3), one, 1 + .06 * one, "1 degF psi"); near(f"{w} chart rate {k}", (EV.cell(5 + k, 30).value, EV.cell(5 + k, 31 + i).value), (IW[k], qk))
    for k, d in enumerate((-20, -10, 0, 10, 20)):
        r = row("Wellhead temperature against") + 1 + k; qk = G(r, 1); near(f"{w} chart temperature {k}", (EV.cell(5 + k, 36).value, EV.cell(5 + k, 37 + i).value), (t + d if i == 0 else EV.cell(5 + k, 36).value, qk if isinstance(qk, (int, float)) else "#N/A"))
        if isinstance(qk, (int, float)): near(f"{w} rate change at {d:+d} F", G(r, 2), qk - q, 1e-6)
    near(f"{w} chart today", (EV.cell(5 + i, 33).value, EV.cell(5 + i, 34 + i).value), (h, q)); near(f"{w} chart names", [EV.cell(4, 31 + i).value, EV.cell(4, 34 + i).value, str(EV.cell(4, 37 + i).value).strip()], [w, w + " today", w])
    for k, (dh, dl) in enumerate(((5, 0), (-5, 0), (0, 5), (0, -5))):                # table 4: light ends keep the ratio of CH4 to C2H6
        a_, b_, m_, l_ = e["z"]; u = Gas(a_ - dh - dl, b_ + dh, m_ + (dl * m_ / (m_ + l_) if m_ + l_ > 0 else 0), l_ + (dl * l_ / (m_ + l_) if m_ + l_ > 0 else 0)); r = row("Change (CO2") + 1 + k; x = None if min(u.z) < -1e-9 else well(u, X, q, h, t, 24)[0]
        if x: near(f"{w} composition {k}", G(r), x, tol + 6, "BHP, other composition psi"); near(f"{w} composition {k} against today", G(r, 1), G(r) - sh, 1e-6)
        near(f"composition {k} name", EV.cell(r, 1).value, f"{('H2S', 'Light ends')[k // 2]} {('higher', 'lower')[k % 2]} by 5 mol%")
    mt = next(r for r in range(90, 125) if str(EV.cell(r, 1).value).startswith(f"{w}: IWHP (psig) down")); near(f"{w} phase map size", ([EV.cell(mt, 2 + j).value for j in range(6)], [EV.cell(mt + 1 + j, 1).value for j in range(10)]), ([70 + 10 * j for j in range(6)], [850 + 50 * j for j in range(10)]))
    for a in range(10):                                                            # table 6: two phases may be shown up to 30 psi early, never missed
        for b in range(6):
            p_, t_, x = 864.7 + 50 * a, 529.67 + 10 * b, EV.cell(mt + 1 + a, 2 + b).value; near(f"{w} phases at {p_ - 14.7:.0f} psig, {70 + 10 * b} F ({x})", x == ("two phases" if g.split(p_, t_) else "one") or (x == "two phases" and any(g.split(p_ + d, t_) for d in (-30, 30))) or (x == "one" and not g.split(p_, t_ + 2) and isinstance(at("One phase at any"), (int, float)) and p_ - 14.7 < at("One phase at any") - 20), True)      # the tip itself: less than 2 degF wide, and below the pressure to keep above
    if w in PROS: near(f"{w} BHP at PROSPER's rate", at("BHP of this sheet"), e["eb"], tol + 3); near(f"{w} verdict", at("Verdict"), "AGREES" if abs(PROS[w][1] - at("BHP of this sheet")) <= 75 else "CHECK PVT")
    else: near(f"{w} verdict", at("Verdict"), "not run")
    o = OL[w]
    if not e["ii"]:
        near(f"{w} no II", at("II (MMscf/d per psi)"), None); near(f"{w} limits", o["OL_STATUS"], "NO MODEL"); near(f"{w} no rate", [EV.cell(riw + k, c).value or None for k in range(8)], [None] * 8); continue
    dp = e["bhp"] - X["PRES"]; near(f"{w} II", at("II (MMscf/d per psi)"), e["ii"], e["ii"] * (.004 + tol / dp), "II"); rt = .1 + .012 * q
    for hh, x in e["iw"].items(): near(f"{w} rate at {hh}", EV.cell(riw + IW.index(hh), c).value, x, rt + .15, "rate MMscf/d"); near(f"{w} BHP at {hh}", EV.cell(riw + IW.index(hh), c + 2).value, e["need"](x), 6 + tol)
    for d, x in e["qt"].items(): near(f"{w} rate at {d:+d} F", EV.cell(row("Wellhead temperature against") + 1 + [-20, -10, 0, 10, 20].index(d), c + 2).value, x, rt + .2, "rate MMscf/d")
    L = e["ol"]; near(f"{w} allowed BHP", o["OL_GLIM"], L["glim"], 1e-6); near(f"{w} rate at fracture", o["OL_QF"], L["qf"], .02 * L["qf"] + rt); near(f"{w} rate at max IWHP", o["OL_QH"], L["qh"], rt + .2, "rate MMscf/d"); near(f"{w} limited by", o["OL_BY"], L["by"])
    near(f"{w} allowed rate", o["OL_QA"], L["qa"], .02 * L["qa"] + rt); near(f"{w} allowed IWHP", o["OL_HA"], L["ha"], 6, "allowed IWHP psi"); near(f"{w} BHP at the allowed rate", o["OL_GA"], L["ga"], 6 + tol)
    near(f"{w} rate and BHP today", (o["OL_Q"], o["OL_H"], o["OL_G"]), (q, h, sh)); near(f"{w} fracture pressure", o["OL_FP"], L["glim"] + 100, 1e-6); near(f"{w} source", o["OL_SRC"], "gradient"); near(f"{w} rate left", o["OL_DQ"], o["OL_QA"] - q, 1e-6); near(f"{w} IWHP left", o["OL_DH"], o["OL_HA"] - h, 1e-6)
    near(f"{w} gradient, IWHP first", o["OL_GN"], (e["need"](o["OL_QH"]) + 114.7) / X["TVD_PERF"], 2e-3)
    words(f"{w} limit advice", o["OL_DO"], "The well could not inject within these limits: check them and Wells!PRES" if L["glim"] <= X["PRES"] else (f"BHP is {sh - L['glim']:.0f} psi above the allowed BHP" if sh > L["glim"] else f"IWHP is {h - L['hm']:.0f} psi above the maximum" if h > L["hm"] else "Rate is above the maximum rate") + f": reduce IWHP to {o['OL_HA']:.0f}" if o["OL_STATUS"] == "ABOVE LIMIT" else
          f"At its limit ({L['by']})" if o["OL_DH"] < 1 else f"IWHP can go to {o['OL_HA']:.0f} (+{o['OL_DQ']:.1f} MMscf/d), then {L['by']} limits")
    near(f"{w} limit status", o["OL_STATUS"], "CHECK LIMITS" if L["glim"] <= X["PRES"] else "ABOVE LIMIT" if e["bhp"] > L["glim"] or h > L["hm"] or (L["qm"] and q > L["qm"]) else "OK")
# profile of XX-4
rp = row("Depth, TVD") + 1; X, e = W["XX-4"], E["XX-4"]
for k in (0, 3, 6, 10):
    p = (TQ["XX-4"][1], X["WHT"]) if k == 0 else well(e["g"], X, *TQ["XX-4"], X["WHT"], 24, k / 10); near(f"profile depth {k}", EV.cell(rp + k, 1).value, X["TVD_PERF"] * k / 10, 1e-6); near(f"profile pressure {k}", EV.cell(rp + k, 2).value, p[0], 8); near(f"profile temperature {k}", EV.cell(rp + k, 3).value, p[1], .6)
    near(f"profile earth {k}", EV.cell(rp + k, 5).value, TS + (X["TRES"] - TS) * k / 10, 1e-6); near(f"profile density {k}", EV.cell(rp + k, 4).value, e["g"].rho(p[0] + 14.7, p[1] + 459.67), .15)
# step-rate tests
D = v["AG_SRIT_Data"]; dk = [c.value for c in D[5]]; T = v["AG_SRIT"]; tk0, tk = key(T, "AT_WELL"); TT = [dict(zip(tk, r)) for r in T.iter_rows(min_row=tk0 + 1, max_row=tk0 + 60, values_only=True) if r[0]]
near("number of tests", len(TT), 4); near("profile title", EV.cell(rp - 2, 1).value, "XX-4 at the test point")
for i in range(4): near(f"kij {i}", [EV.cell(rc + i, 10 + j).value for j in range(4)], KIJ[i])
for s in STEPS:                                                                # friction and bottomhole temperature of every step, and its distance from the line through the test
    X, g_ = W[s[1]], (lambda k: D.cell(s[0], dk.index(k) + 1).value); b_, bt_, hd_ = well(E[s[1]]["g"], X, *s[4:7], 24); near(f"SRIT friction row {s[0]}", g_("AS_FRIC"), s[5] + hd_ - b_, 4 + .02 * (s[5] + hd_ - b_), "SRIT friction psi"); near(f"SRIT BHT row {s[0]}", g_("AS_BHT"), bt_, 1.2); near(f"SRIT test no. row {s[0]}", g_("AS_TEST"), 1 + s[3] + 2 * GAS.index(s[1]))
for s in STEPS: near(f"SRIT BHP row {s[0]}", D.cell(s[0], dk.index("AS_BHP") + 1).value, SB[s[0]], 8 + .1 * abs(E[s[1]]["dt"][-10] - E[s[1]]["dt"][10]) / 20 + (12 if s[3] == 0 else 0), "SRIT BHP psi"); near(f"SRIT status row {s[0]}", D.cell(s[0], dk.index("AS_STATUS") + 1).value in (("not used",) if s[7] == "N" else ("used", "2 PHASES POSSIBLE")), True)
for t in TT:
    w, day = t["AT_WELL"], t["AT_DATE"]; S = [s for s in STEPS if s[1] == w and s[2] == day and s[7] == "Y"]; e = E[w]; k = S[0][3]; c = 2 + GAS.index(w); m = len(S)
    def line(col):                                            # straight line through the sheet's own BHP values, with the independent reservoir integral
        x = [s[4] for s in S]; y = [e["res"].at(D.cell(s[0], dk.index(col) + 1).value) for s in S]; mx, my = st.mean(x), st.mean(y); sxx = sum((a - mx) ** 2 for a in x); b = sum((a - mx) * (o - my) for a, o in zip(x, y)) / sxx; se = math.sqrt(sum((o - my - b * (a - mx)) ** 2 for a, o in zip(x, y)) / (m - 2)); return b, my - b * mx, {3: 3.18245, 2: 4.30265}[m - 2] * se / math.sqrt(sxx) / b ** 2, {3: 3.18245, 2: 4.30265}[m - 2] * se * math.sqrt(sum(a * a for a in x) / m / sxx)
    b, a, pm, ppm = line("AS_BHP"); b2, a2, *_ = line("AS_BHP2"); near(f"{w} {day:%b} steps", t["AT_N"], m); near(f"{w} {day:%b} lowest IWHP", t["AT_HMIN"], min(s[5] for s in S), 1e-6)
    near(f"{w} {day:%b} II", t["AT_II"], 1 / b if b > 0 else None, abs(.03 / b) + 1e-4 + (abs(1 / b) if abs(b) < 1 else 0)); near(f"{w} {day:%b} II warmer", t["AT_II2"] if t["AT_II2"] != "negative" else None, 1 / b2 if b2 > 0 else None, abs(.03 / b2) + 1e-4 + (abs(1 / b2) if abs(b2) < 1 else 0))     # nearly flat line: any II
    ln = [(D.cell(s[0], dk.index("AS_LINE") + 1).value, D.cell(s[0], dk.index("AS_MISS") + 1).value, D.cell(s[0], dk.index("AS_BHP") + 1).value, e["res"].back(a + b * s[4])) for s in S]
    if b > 0: near(f"{w} {day:%b} line", max(abs(x[0] - x[3]) for x in ln) < 1.5, True); near(f"{w} {day:%b} miss", max(abs(x[2] - x[0] - x[1]) for x in ln), 0, 1e-6); near(f"{w} {day:%b} II range", t["AT_PM"], pm, .06 * pm + 1e-5); near(f"{w} {day:%b} scatter", t["AT_SE"], pm * b ** 2 / {3: 3.18245, 2: 4.30265}[m - 2] * math.sqrt(sum((s[4] - st.mean(z[4] for z in S)) ** 2 for s in S)), .3 + .01 * t["AT_SE"])
    if b2 > 0 and a2 > 0: near(f"{w} {day:%b} Pres warmer", t["AT_PRES2"], e["res"].back(a2), 8)
    near(f"{w} {day:%b} columns", (t["AT_NO"], t["AT_QMAX"], t["AT_DATA"], t["AT_USE"], t["AT_TOP"]), (1 + k + 2 * GAS.index(w), max(s[4] for s in S), "real", "YES" if t["AT_RESULT"] == "GOOD" else "no", EV.cell(row("One phase at any"), c).value))
    r_ = 5 + TT.index(t); usable = t["AT_RESULT"] == "GOOD"; na = lambda col, v: (v if col == (GAS.index(w) if usable else 2) and isinstance(v, (int, float)) else "#N/A")
    near(f"{w} {day:%b} chart", [T.cell(r_, x).value for x in range(35, 41)], [na(j, t["AT_II"]) for j in range(3)] + [na(j, t["AT_PRES"]) for j in range(3)]); near(f"{w} {day:%b} chart year", T.cell(r_, 34).value, day.year + (day - dt.datetime(day.year, 1, 1)).days / 366, 1e-6)
    if b > 0:
        P = e["res"].back(a); near(f"{w} {day:%b} Pres", t["AT_PRES"], P if a > 0 else None, 8); near(f"{w} {day:%b} Pres uncertainty", t["AT_PRPM"], ppm, .06 * ppm + .5)
        if e["ii"] and t["AT_RESULT"] in ("GOOD", "TEMPERATURE-SENSITIVE"): near(f"{w} {day:%b} the true reservoir pressure comes back", t["AT_PRES"], W[w]["PRES"], 3 * ppm + 60)
    top = EV.cell(row("One phase at any"), c).value; q = t["AT_RESULT"]
    ii, i2, p, p2 = t["AT_II"], t["AT_II2"], t["AT_PRES"], t["AT_PRES2"]
    exp = "2 PHASES POSSIBLE" if isinstance(top, (int, float)) and t["AT_HMIN"] < top else "NOT POSSIBLE" if not isinstance(p, float) else "TEMPERATURE-SENSITIVE" if not isinstance(p2, float) or abs(p2 - p) > 100 or abs(i2 / ii - 1) > .25 else "WEAK" if t["AT_PRPM"] > 100 or t["AT_PM"] > .5 * ii else "GOOD"
    near(f"{w} {day:%b} result", q, exp); f_ = lambda x: f"{x:.4g}" if isinstance(x, float) else x
    print(f"  test {w} {day:%b %Y}: {q}, II {f_(ii)} (true {f_(e['ii'])}), reservoir pressure {f_(p)} (true {W[w]['PRES']}), with 1 F: {f_(i2)}, {f_(p2)}; IWHP from {min(s[5] for s in S):.0f}")
for i, w in enumerate(GAS):                                                     # summary by well: the latest usable test
    r = [c.value for c in T[11 + i][:16]]; mine = [t for t in TT if t["AT_WELL"] == w]; ok = [t for t in mine if t["AT_RESULT"] == "GOOD"]; L = max(ok, key=lambda t: t["AT_DATE"]) if ok else None; ii = EV.cell(row("II (MMscf/d per psi)"), 2 + i).value or None; pr_ = W[w]["PRES"]
    near(f"{w} summary counts", (r[0], r[1], r[2], r[9], r[11] or None), (w, len(mine), len(ok), pr_, ii))
    near(f"{w} summary", [x or None for x in (r[4], r[5], r[6], r[7], r[8], r[13], r[15])], [L[k] for k in ("AT_DATE", "AT_II", "AT_PM", "AT_PRES", "AT_PRPM", "AT_DATA", "AT_NO")] if L else [None] * 7)
    if L: near(f"{w} summary differences", r[10], L["AT_PRES"] - pr_, 1e-6); near(f"{w} summary II change", r[12], L["AT_II"] / ii - 1 if ii else None, 1e-6)
    words(f"{w} summary advice", r[3], "No usable test: see note" if not L else "Pres agrees" if abs(L["AT_PRES"] - pr_) <= 100 else f"Set Wells!PRES to {L['AT_PRES']:.0f}")
err = [(nm, c.coordinate, c.value) for nm, mc in (("Acid_Gas_EOS", 28), ("AG_SRIT_Data", 24), ("AG_SRIT", 28), ("AG_Calc", 400), ("Operating_Limits", 43)) for rr in v[nm].iter_rows(max_col=mc) for c in rr if isinstance(c.value, str) and c.value[:2] in ("#D", "#V", "#R", "#N")]
near("formula errors", err[:4], [])
try:
    import CoolProp.CoolProp as cp
    for i, f in enumerate(("CarbonDioxide", "HydrogenSulfide", "Methane", "Ethane")):
        g = Gas(*[100 if j == i else 0 for j in range(4)]); d = [abs(g.rho(p, t + 459.67) / (cp.PropsSI("D", "P", p * 6894.757, "T", (t + 459.67) / 1.8, f) * .06242796) - 1) * 100 for p in (1500, 2000, 2500, 3000, 4000, 5000) for t in (80, 110, 140, 180)]
        print(f"  density against the reference equation, {f}: mean {st.mean(d):.1f} %, worst {max(d):.1f} %")
except ImportError: print("  (CoolProp not installed: no comparison with the reference equations)")
for b in bad[:30]: print("  DIFF", b)
for w in GAS: print(f"  {w}: BHP {E[w]['bhp']:.0f} (sheet {EV.cell(row('BHP (psig)'), 2 + GAS.index(w)).value:.0f}), status {EV.cell(row('Status'), 2 + GAS.index(w)).value}, {OL[w]['OL_STATUS']}: {OL[w]['OL_DO']}")
print(f"check_acidgas scenario {SC}: {n} values compared, {len(bad)} different; largest differences:", {k: round(x, 4) for k, x in worst.items()})
sys.exit(1 if bad else 0)

"""Independent check of template/OAR - Pool Shell Design.xlsx (needs LibreOffice and openpyxl).

    python tools/check_pool_template.py [template.xlsx]

LibreOffice cannot run the add-in, so every OAR.CONCRETE.* cell is replaced by values from the section routines in
check_panel_template.py (written separately from the F# engine) and the workbook is recalculated until they settle.
The design moments, capacities and bar stresses are then recomputed here from the inputs and compared with the sheet.
Two runs: the example tab as built, and a variant with groundwater, a cantilever walkway and bars on both faces.
"""
import math, os, re, shutil, subprocess, sys, tempfile
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from check_panel_template import ult0, cracked, icr

TEMPLATE = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "..", "template", "OAR - Pool Shell Design.xlsx")
TAB = "W1"
BAR_ROWS = (200, 201)       # add-in bar table (L:Q)
DIMS = "M203"               # t


def num(v):
    try: return float(v)
    except (TypeError, ValueError): return None


def recalc(path, outdir):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return openpyxl.load_workbook(os.path.join(outdir, os.path.basename(path)), data_only=True)


def run_stubbed(template, edits=None, iters=3):
    tmp = tempfile.mkdtemp(); vals = {}
    for _ in range(iters):
        wb = openpyxl.load_workbook(template); ws = wb[TAB]; ws["V4"].value = "9.9.9"
        for ref, v in (edits or {}).items(): ws[ref].value = v
        for row in ws.iter_rows():
            for c in row:
                f = c.value.text if isinstance(c.value, ArrayFormula) else c.value
                if isinstance(f, str) and "OAR.CONCRETE." in f:
                    if isinstance(c.value, ArrayFormula):
                        col, r0, r1 = re.match(r"([A-Z]+)(\d+):[A-Z]+(\d+)", c.value.ref).groups()
                        for r in range(int(r0), int(r1) + 1): ws[f"{col}{r}"].value = vals.get(f"{col}{r}", "")
                    else:
                        c.value = vals.get(c.coordinate, "")
        p = os.path.join(tmp, "pool.xlsx"); wb.save(p)
        wv = recalc(p, os.path.join(tmp, "out"))[TAB]
        U0 = next(r for r in range(100, 200) if wv[f"B{r}"].value == "dn" and wv[f"B{r + 1}"].value == "kuo")
        C0 = next(r for r in range(U0 + 16, 230) if wv[f"B{r}"].value == "dn")
        bars = [(num(wv[f"L{r}"].value), num(wv[f"M{r}"].value), num(wv[f"N{r}"].value), num(wv[f"P{r}"].value) or 200000.0,
                 wv[f"Q{r}"].value or "N") for r in BAR_ROWS]
        bars = [b for b in bars if b[0] and b[0] > 0]
        t = num(wv[DIMS].value); fc = num(wv["E39"].value); ec = num(wv["E81"].value)
        for col, top in (("E", False), ("F", True)):          # E Hogging (water face = top in tension), F Sagging
            mu, phi = ult0(1000, t, bars, fc, top)
            vals[f"{col}{U0}"] = 0; vals[f"{col}{U0 + 12}"] = mu; vals[f"{col}{U0 + 13}"] = phi
            M = num(wv[f"{col}{C0 - 1}"].value)
            if M:
                x, st, sc = cracked(1000, t, bars, ec, top, M, 0)
                for k, v in enumerate([x, icr(1000, t, bars, ec, top), st, 0, sc]): vals[f"{col}{C0 + k}"] = v
    return wv, U0, C0


def expected(wv):
    """Design moments from the inputs (independent of the sheet's formulas)."""
    g = lambda r: num(wv[r].value) or 0.0
    Hmax, R, Hc, fb = g("E34"), g("E35"), g("E36"), g("E37")
    gam, gsat, K, q, Hw, gw = g("E52"), g("E53"), g("E54"), g("E55"), g("E56"), g("E57")
    Bw, twk, Gwk, Qwk = g("E59"), g("E60"), g("E61"), g("E62")
    s = 1 if str(wv["E63"].value).startswith("Outward") else -1
    lf = {k: (g(f"E{r}"), g(f"F{r}")) for k, r in zip(("w", "e", "g", "q", "ga", "gf", "wq"), range(66, 73))}
    he = Hmax - R / 2; hw = max(0, he - fb); H = max(0, he - Hc); hg = min(H, max(0, Hw - R / 2)); h1 = H - hg
    Mg = (24 * twk / 1000 + Gwk) * Bw ** 2 / 2; Mq = Qwk * Bw ** 2 / 2
    def wk(sign, i):   # i = 0 ULS, 1 SLS
        mg = sign * Mg
        return (lf["ga"][i] if mg > 0 else lf["gf"][i]) * mg + (lf["wq"][i] * Mq if sign > 0 else 0)
    soil = K * gam * h1 ** 2 / 2 * (hg + h1 / 3) + K * gam * h1 * hg ** 2 / 2 + K * max(0, gsat - gw) * hg ** 3 / 6
    out = {}
    for i, k in ((0, "u"), (1, "s")):
        out["A" + k] = max(0, lf["w"][i] * gw * hw ** 3 / 6 + wk(s, i))
        out["B" + k] = max(0, lf["e"][i] * soil + lf["g"][i] * gw * hg ** 3 / 6 + lf["q"][i] * K * q * H ** 2 / 2 + wk(-s, i))
    return out


def check(label, wv, U0, C0):
    fails = 0
    errs = [c.coordinate for row in wv.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
    if errs: print(f"  {label}: error cells {errs[:10]}"); fails += 1
    ex = expected(wv)
    bars = [(num(wv[f"L{r}"].value), num(wv[f"M{r}"].value), num(wv[f"N{r}"].value), 200000.0, "N") for r in BAR_ROWS]
    bars = [b for b in bars if b[0]]
    t = num(wv[DIMS].value); fc = num(wv["E39"].value); ec = num(wv["E81"].value)
    for case, col, top, chk_u, chk_s in (("A", "E", False, 15, 18), ("B", "F", True, 16, 19)):
        mu, phi = ult0(1000, t, bars, fc, top)
        pairs = [("M*", num(wv[f"E{chk_u}"].value), ex[case + "u"]), ("φMuo", num(wv[f"F{chk_u}"].value), mu * phi)]
        if ex[case + "s"] > 0:
            pairs.append(("σst", num(wv[f"E{chk_s}"].value), cracked(1000, t, bars, ec, top, ex[case + "s"], 0)[1]))
        for what, got, want in pairs:
            ok = got is not None and abs(got - want) <= 1e-6 * max(1, abs(want))
            fails += not ok
            print(f"  {label} case {case} {what:5s} sheet {got:10.4f}  check {want:10.4f}  {'ok' if ok else 'MISMATCH'}")
    print(f"  {label}: status {wv['I10'].value}, max utilisation {num(wv['F10'].value):.0%}")
    return fails


if __name__ == "__main__":
    f = 0
    f += check("example", *run_stubbed(TEMPLATE))
    f += check("GW + walkway + 2 layers", *run_stubbed(TEMPLATE, {"E56": 1.2, "E59": 1.0, "E61": 0.5, "E44": "N12", "F44": 200, "E36": 0.2}))
    f += check("walkway inward", *run_stubbed(TEMPLATE, {"E59": 1.2, "E63": "Inward (over pool)", "E37": 0.15}))
    print("PASS" if f == 0 else f"{f} FAILURES"); sys.exit(1 if f else 0)

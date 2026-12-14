"""Builds template/OAR - Pool Shell Design.xlsx (OAR house calc style).

Run from the repo root:  python template/build_pool_template.py
Replaces the old Laurie Oar & Associates "Pool Design.xlsm" (AS 2783-1992, ULTCAPACITY_SLAB / CRACKEDSTRESS_SLAB).

One calc tab = one pool wall (per metre, cantilevered from the floor at the effective height he = Hmax - R/2).
Two cases are checked on the same 1000 x t section, bar depths measured from the water face:
  Case A  pool full, no soil behind   - water pressure (+ cantilever walkway), water face in tension ("Hogging")
  Case B  backfilled, pool empty      - earth pressure, groundwater, surcharge (+ walkway), soil face in tension ("Sagging")
  - ULS by strain compatibility (OAR.CONCRETE.ULT, φ from Table 2.2.2, Class L option);
  - SLS cracked bar stress at the working moment (OAR.CONCRETE.CRACKED) against a limit per case
    (default from the water exposure, each case can be overridden);
  - AS 2783 minimum shrinkage / temperature reinforcement and the AS 2783 scope limits;
  - AS 3600 Cl 8.1.6.1 minimum strength reported for information.
No new engine functions.
"""
import sys, os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.formula import ArrayFormula

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from oar_style import *  # house-style helpers
from oar_style import BARS, BAR_NOTES

LOGO = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "assets", "oar-logo.png")
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "OAR - Pool Shell Design.xlsx")
_fsproj = open(os.path.join(HERE, "..", "src", "OAR.Concrete.Excel", "OAR.Concrete.Excel.fsproj"), encoding="utf-8").read()
TEMPLATE_VERSION = re.search(r"<Version>([0-9]+\.[0-9]+\.[0-9]+)</Version>", _fsproj).group(1)
_maj, _min, _pat = (int(v) for v in TEMPLATE_VERSION.split("."))

wb = Workbook()
wb.remove(wb.active)

# =========================== DATA TAB: Bars ===========================
D_ = wb.create_sheet("Bars")
setup_data_tab(D_, "Reinforcement – bar properties",
               "AS/NZS 4671 nominal values. S = 250 MPa deformed (D250N), R = plain round, L = mesh wire (Class L). "
               "Edit or add rows; the calc tabs read this list.",
               {"B": 10, "C": 10, "D": 10, "E": 10, "F": 10, "G": 10, "H": 44})
for j, t in enumerate(["Bar", "db (mm)", "Ab (mm²)", "fsy (MPa)", "Class", "Es (MPa)", "Note"]):
    c = D_.cell(4, 2 + j); c.value = t; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX; c.alignment = CEN
P_BARS = [r + [200000] for r in BARS]
BAR0 = 5; BAR_LAST = BAR0 + len(P_BARS) + 5
for i in range(BAR_LAST - BAR0 + 1):
    row = P_BARS[i] + [BAR_NOTES.get(P_BARS[i][0], "")] if i < len(P_BARS) else [None] * 7
    for j, v in enumerate(row):
        c = D_.cell(BAR0 + i, 2 + j); c.value = v; c.font = font(8, color="000000"); c.fill = fill(IN_FILL); c.border = BOX
        c.alignment = LEFT if j in (0, 6) else CEN
EC_C = 11
for j, t in enumerate(["f'c (MPa)", "Ec (MPa)"]):
    c = D_.cell(4, EC_C + j); c.value = t; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX; c.alignment = CEN
for i, (fc_, ec_) in enumerate(zip([20, 25, 32, 40, 50, 65, 80, 100], [24000, 26700, 30100, 32800, 34800, 37400, 39600, 42200])):
    for j, v in enumerate((fc_, ec_)):
        c = D_.cell(5 + i, EC_C + j); c.value = v; c.font = font(8, color="000000"); c.fill = fill(IN_FILL); c.border = BOX; c.alignment = CEN
c = D_.cell(13, EC_C); c.value = "AS 3600 Table 3.1.2 (ρ = 2400 kg/m³); calc tabs interpolate linearly."; c.font = font(7, i=True, color=GREY)
for k_, w_ in (("I", 3), ("J", 3), ("K", 10), ("L", 10)): D_.column_dimensions[k_].width = w_
wb.defined_names["BarList"] = DefinedName("BarList", attr_text=f"Bars!$B${BAR0}:$B${BAR_LAST}")
wb.defined_names["EcFc"] = DefinedName("EcFc", attr_text="Bars!$K$5:$K$12")
wb.defined_names["EcVal"] = DefinedName("EcVal", attr_text="Bars!$L$5:$L$12")
BARTAB = f"Bars!$B${BAR0}:$G${BAR_LAST}"
def barv(ref, col): return f"VLOOKUP({ref},{BARTAB},{col},FALSE)"

# =========================== DATA TAB: Pool Data ===========================
PD = wb.create_sheet("Pool Data")
setup_data_tab(PD, "Pool shell – AS 2783 data",
               "Minimum shrinkage and temperature reinforcement (AS 2783-1992 Cl 16.2, Table 2) and SLS bar stress limits, "
               "carried over from the previous LO&A pool sheet. Check against the current standard and edit here; the calc tabs read these tables.",
               {"B": 34, "C": 12, "D": 12, "E": 12, "F": 3, "G": 22, "H": 12})
for j, t in enumerate(["Situation", "ρ min, fsy ≤ 250", "ρ min, fsy 500", "max spacing (mm)"]):
    c = PD.cell(4, 2 + j); c.value = t; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
PD.row_dimensions[4].height = 24
SIT = [("Generally below ground level", 0.0025, 0.0025, 300),
       ("More than 900 mm above ground level", 0.0045, 0.0033, 300),
       ("Cantilever walkways", 0.006, 0.004, 300)]
for i in range(6):
    row = SIT[i] if i < len(SIT) else (None,) * 4
    for j, v in enumerate(row):
        c = PD.cell(5 + i, 2 + j); c.value = v; c.font = font(8, color="000000"); c.fill = fill(IN_FILL); c.border = BOX
        c.alignment = LEFT if j == 0 else CEN
        if j in (1, 2): c.number_format = "0.00%"
c = PD.cell(11, 2); c.value = "ρ = gross area ratio (all layers / 1000 t), each direction. Previous sheet: N16 spacings capped at 300 mm."; c.font = font(7, i=True, color=GREY)
for j, t in enumerate(["Water exposure", "σs limit (MPa)"]):
    c = PD.cell(4, 7 + j); c.value = t; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX; c.alignment = CEN
for i, (t, v) in enumerate((("Normal", 130), ("Aggressive", 100))):
    for j, x in enumerate((t, v)):
        c = PD.cell(5 + i, 7 + j); c.value = x; c.font = font(8, color="000000"); c.fill = fill(IN_FILL); c.border = BOX
        c.alignment = LEFT if j == 0 else CEN
c = PD.cell(7, 7); c.value = "Default limit for both cases; override per case on the calc tab."; c.font = font(7, i=True, color=GREY)
c = PD.cell(13, 2); c.value = "AS 2783 scope (geometry check)"; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX
c = PD.cell(13, 3); c.value = "limit"; c.font = font(8, True); c.fill = fill(HDR_FILL); c.border = BOX; c.alignment = CEN
for i, (t, v) in enumerate((("Max water surface area (m²)", 100), ("Max length (m)", 16.7))):
    for j, x in enumerate((t, v)):
        c = PD.cell(14 + i, 2 + j); c.value = x; c.font = font(8, color="000000"); c.fill = fill(IN_FILL); c.border = BOX
        c.alignment = LEFT if j == 0 else CEN
wb.defined_names["SitList"] = DefinedName("SitList", attr_text="'Pool Data'!$B$5:$B$10")
wb.defined_names["SitTab"] = DefinedName("SitTab", attr_text="'Pool Data'!$B$5:$E$10")
wb.defined_names["ExpList"] = DefinedName("ExpList", attr_text="'Pool Data'!$G$5:$G$6")
wb.defined_names["ExpTab"] = DefinedName("ExpTab", attr_text="'Pool Data'!$G$5:$H$6")
wb.defined_names["AreaMax"] = DefinedName("AreaMax", attr_text="'Pool Data'!$C$14")
wb.defined_names["LenMax"] = DefinedName("LenMax", attr_text="'Pool Data'!$C$15")

DIRS = ("Outward (over surrounds)", "Inward (over pool)")
CLSL = ("Whole section", "L steel only")


def build_tab(name, d):
    ws = wb.create_sheet(name)
    N = {}
    pend = []
    arrays = []
    def nm(n, ref):
        col = "".join(ch for ch in ref if ch.isalpha()); row = "".join(ch for ch in ref if ch.isdigit())
        N[n] = f"${col}${row}"
    def Fx(s):
        if not isinstance(s, str): return s
        for k in sorted(N, key=len, reverse=True): s = s.replace(f"«{k}»", N[k])
        assert "«" not in s, s
        return s
    def lab(ref, t, **k): return label(ws, ref, t, **k)
    def F(ref, f): pend.append((ref, f))
    def IN(ref, v=None, nf=None, al=CEN, name=None):
        c = inp(ws, ref, v, nf, al)
        if name: nm(name, ref.split(":")[0])
        return c
    def CA(ref, f, nf=None, al=CEN, name=None):
        c = calc(ws, ref, None, nf, al)
        if f is not None: pend.append((ref.split(":")[0], f))
        if name: nm(name, ref.split(":")[0])
        return c
    def U(ref, t): return unit(ws, ref, t)
    def sym(r, t):
        ws.merge_cells(f"B{r}:C{r}"); lab(f"B{r}", t, al=CEN)
    def desc(r, t, col="D"):
        if isinstance(t, str) and t.startswith("="): pend.append((f"{col}{r}", t))
        else: ws[f"{col}{r}"].value = t
        ws[f"{col}{r}"].font = font(8, color=GREY); ws[f"{col}{r}"].alignment = LEFT
    def small(ref, t): lab(ref, t, sz=7, color=GREY)

    setup_calc_tab(ws, LOGO, '="POOL SHELL WALL (AS 2783 / AS 3600)  –  "&IF(G3="","(ref)",G3)&IF(I3="","","  ·  "&I3)', "WALL", name, "")
    ws["I3"].value = d["loc"]; ws["G2"].value = d.get("project", "Project name / address")
    location_frame(ws, "Pool")

    # ---- add-in version check (V3:V7, not printed) – as the tilt panel sheet
    ws.column_dimensions["U"].width = 3; ws.column_dimensions["V"].width = 12
    lab("V2", "Add-in check", sz=7, color=GREY, i=True)
    for rr, t, v in ((3, "template", TEMPLATE_VERSION), (4, "add-in", '=IFERROR(SUBSTITUTE(OAR.CONCRETE.VERSION(),"OAR Concrete ",""),"")'),
                     (6, "template no.", _maj * 10000 + _min * 100 + _pat)):
        lab(f"W{rr}", t, sz=7, color=GREY); c = ws[f"V{rr}"]; c.value = v; c.font = font(7, color=GREY); c.alignment = LEFT
    p1 = 'FIND(".",$V$4)'; p2 = f'FIND(".",$V$4,{p1}+1)'
    ws["V5"].value = f'=IFERROR(LEFT($V$4,{p1}-1)*10000+MID($V$4,{p1}+1,{p2}-{p1}-1)*100+MID($V$4,{p2}+1,9),0)'
    ws["V7"].value = '=AND($V$4<>"",$V$5<$V$6)'
    lab("W5", "add-in no.", sz=7, color=GREY); lab("W7", "add-in older?", sz=7, color=GREY)
    for rr in (5, 7): ws[f"V{rr}"].font = font(7, color=GREY); ws[f"V{rr}"].alignment = LEFT
    ws["B7"].value = ('=IF($V$4="","⚠ OAR Concrete add-in not loaded – results below are not calculated",IF($V$7,"⚠ Add-in "&$V$4&" is older than this template ("&$V$3&") – update the add-in and restart Excel",'
                      '"Copy this tab for additional pool walls.   ·   Calculated with OAR Concrete "&$V$4))')
    ws.conditional_formatting.add("B7", FormulaRule(formula=['OR($V$7,$V$4="")'], font=Font(color=RED, bold=True, italic=False)))

    # ================================================================== INPUTS
    heading(ws, 30, "Pool Geometry")
    lab("B31", "Pool width B"); IN("E31", d["B"], "0.00", name="Bp"); U("F31", "m")
    lab("B32", "Pool length L"); IN("E32", d["L"], "0.00", name="Lp"); U("F32", "m")
    lab("B33", "Shell thickness t"); IN("E33", d["t"], "0", name="t"); U("F33", "mm")
    lab("B34", "Maximum wall depth Hmax (floor to top of wall)"); IN("E34", d["Hmax"], "0.00", name="Hmax"); U("F34", "m")
    lab("B35", "Wall / floor cove radius R"); IN("E35", d["R"], "0.00", name="R"); U("F35", "m"); small("H35", "he = Hmax − R/2")
    lab("B36", "Height of wall above finished ground Hc"); IN("E36", d.get("Hc", 0), "0.00", name="Hc"); U("F36", "m")
    lab("B37", "Freeboard, top of wall to water level"); IN("E37", d.get("fb", 0), "0.00", name="fb"); U("F37", "m"); small("H37", "0 = full to the top (conservative)")

    heading(ws, 38, "Concrete")
    lab("B39", "Concrete strength f'c"); IN("E39", d["fc"], "0", name="fc"); U("F39", "MPa")
    lab("B40", "Stress block (ULS)"); IN("E40:F40", d.get("model", "Rectangular"), name="model")
    lab("B41", "Ec override"); IN("E41", None, "0", name="ecin"); U("F41", "MPa"); small("H41", "blank = Table 3.1.2")

    heading(ws, 42, "Reinforcement")
    lab("B43", "Vertical bars, water face: bar | spacing"); IN("E43", d["wbar"], name="wbar"); IN("F43", d.get("ws"), "0", name="ws"); U("G43", "mm")
    lab("B44", "Vertical bars, soil face: bar | spacing"); IN("E44", d.get("sbar", "None"), name="sbar"); IN("F44", d.get("ss"), "0", name="ss"); U("G44", "mm")
    small("H44", "None = single layer")
    lab("B45", "Horizontal bars (with each vertical layer): bar | spacing"); IN("E45", d["hbar"], name="hbar"); IN("F45", d["hs"], "0", name="hs"); U("G45", "mm")
    lab("B46", "Cover, water face (to outermost bar)"); IN("E46", d["cw"], "0", name="cw"); U("F46", "mm")
    lab("B47", "Cover, soil face (to outermost bar)"); IN("E47", d["cs"], "0", name="cs"); U("F47", "mm")
    lab("B48", "Horizontal bars outside the verticals?"); IN("E48", d.get("hout", "Yes"), name="hout"); small("H48", "Yes = vertical d reduced by db,h")
    lab("B49", "Minimum reinforcement situation"); IN("E49:I49", d.get("sit", SIT[0][0]), al=LEFT, name="sit"); small("J49", "AS 2783 Tbl 2")
    lab("B50", "Class L reinforcement (φ)"); IN("E50:F50", d.get("clsl", CLSL[0]), name="clsl"); small("H50", "only if L bars are used")

    heading(ws, 51, "Soil and Groundwater (Case B)")
    lab("B52", "Soil unit weight γ"); IN("E52", d.get("gam", 18), "0.0", name="gam"); U("F52", "kN/m³")
    lab("B53", "Saturated unit weight γsat"); IN("E53", d.get("gsat", 20), "0.0", name="gsat"); U("F53", "kN/m³")
    lab("B54", "Earth pressure coefficient K"); IN("E54", d.get("Ka", 0.333), "0.000", name="Ka"); small("H54", "Ka, or K0 if the wall cannot deflect")
    lab("B55", "Surcharge q"); IN("E55", d.get("q", 2.5), "0.0", name="q"); U("F55", "kPa")
    lab("B56", "Groundwater level above the floor Hw"); IN("E56", d.get("Hw", 0), "0.00", name="Hw"); U("F56", "m"); small("H56", "0 = none; flotation not checked")
    lab("B57", "Water unit weight γw (both cases)"); IN("E57", d.get("gw", 10), "0.00", name="gw"); U("F57", "kN/m³")

    heading(ws, 58, "Cantilever Walkway / Coping")
    lab("B59", "Walkway width Bw (from the wall face)"); IN("E59", d.get("Bw", 0), "0.00", name="Bw"); U("F59", "m"); small("H59", "0 = none")
    lab("B60", "Walkway slab thickness"); IN("E60", d.get("twk", 165), "0", name="twk"); U("F60", "mm")
    lab("B61", "Superimposed dead load on walkway"); IN("E61", d.get("Gwk", 0), "0.00", name="Gwk"); U("F61", "kPa")
    lab("B62", "Live load on walkway"); IN("E62", d.get("Qwk", 2), "0.00", name="Qwk"); U("F62", "kPa")
    lab("B63", "Walkway cantilevers"); IN("E63:G63", d.get("dir", DIRS[0]), al=LEFT, name="dir"); small("H63", "outward adds to Case A")

    heading(ws, 64, "Load Factors")
    table_header(ws, 65, [("B65:D65", "Load"), ("E65", "ULS γ"), ("F65", "SLS ψ")])
    LF = [("Water pressure, pool full (Case A)", 1.2, 1.0, "lfw"), ("Earth pressure (Case B)", 1.5, 1.0, "lfe"),
          ("Groundwater pressure (Case B)", 1.5, 1.0, "lfg"), ("Surcharge (Case B)", 1.5, 1.0, "lfq"),
          ("Walkway G – adverse", 1.2, 1.0, "lfga"), ("Walkway G – favourable", 0.9, 1.0, "lfgf"), ("Walkway Q (adverse only)", 1.5, 1.0, "lfwq")]
    for i, (t, u_, s_, n_) in enumerate(LF):
        r = 66 + i; lab(f"B{r}", t); IN(f"E{r}", d.get(n_, u_), "0.00", name=n_ + "u"); IN(f"F{r}", d.get(n_ + "s", s_), "0.00", name=n_ + "s")
    note(ws, 73, "Previous sheet: 1.5 on all Case B loads, 1.2 water and 1.5 walkway Q in Case A, unfactored working moments at SLS.")

    heading(ws, 74, "SLS Bar Stress Limits")
    lab("B75", "Water exposure"); IN("E75:F75", d.get("exp", "Normal"), name="exp"); CA("H75", "=IFERROR(VLOOKUP(«exp»,ExpTab,2,FALSE),\"\")", "0", name="sdef"); U("I75", "MPa default")
    lab("B76", "Case A limit override (pool full)"); IN("E76", d.get("slA"), "0", name="slA"); U("F76", "MPa"); small("H76", "blank = default")
    lab("B77", "Case B limit override (backfilled)"); IN("E77", d.get("slB"), "0", name="slB"); U("F77", "MPa"); small("H77", "blank = default")

    # ================================================================== CALCULATIONS
    CS = 80
    heading(ws, CS, "Section and Reinforcement (per metre, depths from the water face)")
    def prop(rr, s_, ds, f, nf, u, name=None):
        sym(rr, s_); desc(rr, ds); CA(f"E{rr}", f, nf, name=name); U(f"F{rr}", u)
    I_ = "MIN(MATCH(«fc»,EcFc,1),7)"
    prop(CS + 1, "Ec", '=IF(N(«ecin»)>0,"entered","Table 3.1.2, interpolated")',
         f"=IF(N(«ecin»)>0,«ecin»,INDEX(EcVal,{I_})+(«fc»-INDEX(EcFc,{I_}))*(INDEX(EcVal,{I_}+1)-INDEX(EcVal,{I_}))/(INDEX(EcFc,{I_}+1)-INDEX(EcFc,{I_})))",
         "0", "MPa", name="Ec")
    dbh = f'IFERROR({barv("«hbar»", 2)},0)'
    hoff = f'IF(«hout»="Yes",{dbh},0)'
    prop(CS + 2, "nv", "vertical layers (faces with bars)", '=(N(«ws»)>0)*(«wbar»<>"None")+(N(«ss»)>0)*(«sbar»<>"None")', "0", "", name="nv")
    prop(CS + 3, "Ast,w", "water-face verticals, Ab × 1000 / s", f'=IF(AND(N(«ws»)>0,«wbar»<>"None"),IFERROR({barv("«wbar»", 3)},0)*1000/«ws»,0)', "0", "mm²/m", name="Aw")
    prop(CS + 4, "yw", "cw + db,h (if outside) + db/2", f'=«cw»+{hoff}+IFERROR({barv("«wbar»", 2)},0)/2', "0.0", "mm", name="yw")
    prop(CS + 5, "Ast,s", "soil-face verticals, Ab × 1000 / s", f'=IF(AND(N(«ss»)>0,«sbar»<>"None"),IFERROR({barv("«sbar»", 3)},0)*1000/«ss»,0)', "0", "mm²/m", name="As_")
    prop(CS + 6, "ys", "t − cs − db,h (if outside) − db/2", f'=«t»-«cs»-{hoff}-IFERROR({barv("«sbar»", 2)},0)/2', "0.0", "mm", name="ys")
    prop(CS + 7, "ρv", "vertical, all layers / (1000 t)", "=(«Aw»+«As_»)/(1000*«t»)", "0.000%", "", name="rhov")
    prop(CS + 8, "ρh", "horizontal, nv layers / (1000 t)", f'=«nv»*IFERROR({barv("«hbar»", 3)},0)/(«hs»*«t»)', "0.000%", "", name="rhoh")
    prop(CS + 9, "ρmin", '="AS 2783 Tbl 2, "&IF(MAX(IFERROR(' + barv("«wbar»", 4) + ',0),IFERROR(' + barv("«sbar»", 4) + ',0))<=250,"fsy ≤ 250","fsy 500")',
         '=IFERROR(VLOOKUP(«sit»,SitTab,IF(MAX(IFERROR(' + barv("«wbar»", 4) + ',0),IFERROR(' + barv("«sbar»", 4) + ',0))<=250,2,3),FALSE),"")', "0.000%", "", name="rhomin")
    prop(CS + 10, "smax", "AS 2783 Tbl 2 (Pool Data)", "=IFERROR(VLOOKUP(«sit»,SitTab,4,FALSE),300)", "0", "mm", name="smax")

    # ---- actions
    AC = CS + 12
    heading(ws, AC, "Design Actions at the Base (per metre)")
    note(ws, AC + 1, "Cantilever from the floor at he = Hmax − R/2. + moment = tension on the face named for the case. Walkway M = (24 tw + G) Bw²/2 and Q Bw²/2 at the top.")
    prop(AC + 2, "he", "Hmax − R/2", "=«Hmax»-«R»/2", "0.000", "m", name="he")
    prop(AC + 3, "hwat", "water height, he − freeboard (Case A)", "=MAX(0,«he»-«fb»)", "0.000", "m", name="hwat")
    prop(AC + 4, "H", "retained height, he − Hc (Case B)", "=MAX(0,«he»-«Hc»)", "0.000", "m", name="Hr")
    prop(AC + 5, "hgw", "groundwater height, Hw − R/2 (0 … H)", "=MIN(«Hr»,MAX(0,«Hw»-«R»/2))", "0.000", "m", name="hgw")
    prop(AC + 6, "h1", "dry soil height, H − hgw", "=«Hr»-«hgw»", "0.000", "m", name="h1")
    prop(AC + 7, "s", '=IF(«dir»="' + DIRS[0] + '","walkway outward: +1 in Case A","walkway inward: −1 in Case A")', '=IF(«dir»="' + DIRS[0] + '",1,-1)', "0", "", name="sgn")
    prop(AC + 8, "Mg,wk", "walkway G, (24 tw/1000 + G) Bw²/2", "=(24*«twk»/1000+«Gwk»)*«Bw»^2/2", "0.00", "kNm", name="Mgw")
    prop(AC + 9, "Mq,wk", "walkway Q, Q Bw²/2", "=«Qwk»*«Bw»^2/2", "0.00", "kNm", name="Mqw")

    T0 = AC + 11
    table_header(ws, T0, [(f"B{T0}:C{T0}", "Load"), (f"D{T0}", "Expression"), (f"E{T0}", "M work"), (f"F{T0}", "γ ULS"),
                          (f"G{T0}", "M*"), (f"H{T0}", "ψ SLS"), (f"I{T0}", "Ms")])
    def lrow(r, s_, ds, mf, gu, gs):
        sym(r, s_); ws[f"B{r}"].font = font(8); desc(r, ds)
        CA(f"E{r}", mf, "0.00"); CA(f"F{r}", gu, "0.00"); CA(f"G{r}", f"=E{r}*F{r}", "0.00")
        CA(f"H{r}", gs, "0.00"); CA(f"I{r}", f"=E{r}*H{r}", "0.00")
    def wk_rows(r, sgn):
        lrow(r, "walkway G", f"{'+' if sgn > 0 else '−'}s × Mg,wk", f"={'' if sgn > 0 else '-'}«sgn»*«Mgw»",
             f"=IF(E{r}>0,«lfgau»,«lfgfu»)", f"=IF(E{r}>0,«lfgas»,«lfgfs»)")
        lrow(r + 1, "walkway Q", "Mq,wk where adverse", f"=IF({'' if sgn > 0 else '-'}«sgn»>0,«Mqw»,0)", "=«lfwqu»", "=«lfwqs»")
    # Case A
    r = T0 + 1; lab(f"B{r}", "Case A – pool full, no soil (+ = water face in tension)", sz=8, b=True, color=GREEN); ws.row_dimensions[r].height = 14
    A0 = r + 1
    lrow(A0, "water", "γw hwat³ / 6", "=«gw»*«hwat»^3/6", "=«lfwu»", "=«lfws»")
    wk_rows(A0 + 1, +1)
    AT = A0 + 3
    sym(AT, "Σ Case A"); ws[f"B{AT}"].font = font(8, True); desc(AT, "M*A, MsA ≥ 0")
    CA(f"E{AT}", f"=SUM(E{A0}:E{AT - 1})", "0.00"); CA(f"G{AT}", f"=MAX(0,SUM(G{A0}:G{AT - 1}))", "0.00", name="MuA")
    CA(f"I{AT}", f"=MAX(0,SUM(I{A0}:I{AT - 1}))", "0.00", name="MsA"); U(f"J{AT}", "kNm")
    # Case B
    r = AT + 1; lab(f"B{r}", "Case B – backfilled, pool empty (+ = soil face in tension)", sz=8, b=True, color=GREEN); ws.row_dimensions[r].height = 14
    B0 = r + 1
    lrow(B0, "soil, dry", "K γ h1²/2 × (hgw + h1/3)", "=«Ka»*«gam»*«h1»^2/2*(«hgw»+«h1»/3)", "=«lfeu»", "=«lfes»")
    lrow(B0 + 1, "overburden", "K γ h1 hgw × hgw/2", "=«Ka»*«gam»*«h1»*«hgw»^2/2", "=«lfeu»", "=«lfes»")
    lrow(B0 + 2, "soil, submerged", "K (γsat − γw) hgw³/6", "=«Ka»*MAX(0,«gsat»-«gw»)*«hgw»^3/6", "=«lfeu»", "=«lfes»")
    lrow(B0 + 3, "groundwater", "γw hgw³/6", "=«gw»*«hgw»^3/6", "=«lfgu»", "=«lfgs»")
    lrow(B0 + 4, "surcharge", "K q H²/2", "=«Ka»*«q»*«Hr»^2/2", "=«lfqu»", "=«lfqs»")
    wk_rows(B0 + 5, -1)
    BT = B0 + 7
    sym(BT, "Σ Case B"); ws[f"B{BT}"].font = font(8, True); desc(BT, "M*B, MsB ≥ 0")
    CA(f"E{BT}", f"=SUM(E{B0}:E{BT - 1})", "0.00"); CA(f"G{BT}", f"=MAX(0,SUM(G{B0}:G{BT - 1}))", "0.00", name="MuB")
    CA(f"I{BT}", f"=MAX(0,SUM(I{B0}:I{BT - 1}))", "0.00", name="MsB"); U(f"J{BT}", "kNm")
    for rr in list(range(A0, AT)) + list(range(B0, BT)): U(f"J{rr}", "kNm")

    # ---- add-in bar table (not printed)
    SB0 = 200
    lab(f"L{SB0 - 2}", "Add-in bar table per metre, not printed: As | depth from water face | fsy | x | Es | class", sz=7, color=GREY, i=True)
    for k_, (aref, yref, bref, t) in enumerate((("«Aw»", "«yw»", "«wbar»", "water-face verticals"), ("«As_»", "«ys»", "«sbar»", "soil-face verticals"))):
        rr = SB0 + k_
        for col, f in (("L", f"={aref}"), ("M", f"={yref}"), ("N", f'=IFERROR({barv(bref, 4)},500)'),
                       ("P", f'=IFERROR({barv(bref, 6)},200000)'), ("Q", f'=IFERROR({barv(bref, 5)},"N")')):
            F(f"{col}{rr}", f); ws[f"{col}{rr}"].font = font(7, color=GREY)
        lab(f"S{rr}", t, sz=7, color=GREY)
    for col, f in (("L", "=1000"), ("M", "=«t»")): F(f"{col}{SB0 + 3}", f); ws[f"{col}{SB0 + 3}"].font = font(7, color=GREY)
    lab(f"N{SB0 + 3}", "section dims b, t", sz=7, color=GREY)
    BARS_R = f"$L${SB0}:$P${SB0 + 1}"; CLS_R = f"$Q${SB0}:$Q${SB0 + 1}"; SEC = f'"Rect",$L${SB0 + 3}:$M${SB0 + 3}'

    # ---- ULS
    UL = BT + 2
    heading(ws, UL, "ULS Strength – strain compatibility (OAR Concrete add-in)")
    note(ws, UL + 1, "OAR.CONCRETE.ULT on 1000 × t, N = 0. Case A: water face in tension (Hogging, top = water face). Case B: soil face in tension (Sagging).")
    table_header(ws, UL + 2, [(f"E{UL + 2}", "Case A full"), (f"F{UL + 2}", "Case B backfilled")])
    U0 = UL + 3
    ULR = [("dn", "neutral axis depth", "0.0", "mm"), ("kuo", "dn / do", "0.000", ""), ("ku", "dn / d", "0.000", ""),
           ("do", "extreme tension bar", "0.0", "mm"), ("d", "tension resultant", "0.0", "mm"), ("εst", "tension steel strain", "0.00%", ""),
           ("σst", "", "0", "MPa"), ("σsc", "", "0", "MPa"), ("Cc", "concrete compression", "0.0", "kN"), ("Cs", "steel compression", "0.0", "kN"),
           ("T", "steel tension", "0.0", "kN"), ("z", "lever arm", "0.0", "mm"), ("Muo", "", "0.00", "kNm"), ("φ", "Tbl 2.2.2", "0.000", ""),
           ("kL", "Class L area factor", "0.00", ""), ("εL", "Class L strain", "0.00%", "")]
    for k_, (s_, ds, nf, u) in enumerate(ULR):
        rr = U0 + k_; sym(rr, s_); desc(rr, ds); U(f"G{rr}", u)
        for c in "EF": calc(ws, f"{c}{rr}", None, nf)
    U1 = U0 + len(ULR) - 1
    for c, sense in (("E", "Hogging"), ("F", "Sagging")):
        F(f"{c}{U0}", f'=OAR.CONCRETE.ULT({SEC},{BARS_R},«fc»,«model»,"{sense}",0,«Ec»,{CLS_R},«clsl»)')
        arrays.append(f"{c}{U0}:{c}{U1}")
    RPM = U1 + 1; sym(RPM, "φMuo"); desc(RPM, "φ × Muo"); U(f"G{RPM}", "kNm")
    for c in "EF": CA(f"{c}{RPM}", f"=IFERROR({c}{U0 + 12}*{c}{U0 + 13},0)", "0.00")
    nm("pMA", f"E{RPM}"); nm("pMB", f"F{RPM}"); nm("MuoA", f"E{U0 + 12}"); nm("MuoB", f"F{U0 + 12}")
    RMS = RPM + 1; sym(RMS, "M*"); desc(RMS, "design moment"); U(f"G{RMS}", "kNm")
    CA(f"E{RMS}", "=«MuA»", "0.00"); CA(f"F{RMS}", "=«MuB»", "0.00")
    RUR = RMS + 1; sym(RUR, "ratio"); desc(RUR, "M* / φMuo")
    for c in "EF": CA(f"{c}{RUR}", f'=IF({c}{RMS}=0,0,IF({c}{RPM}>0,{c}{RMS}/{c}{RPM},99))', "0.00")

    # ---- SLS
    SL = RUR + 2
    heading(ws, SL, "Serviceability – cracked bar stress at the working moment")
    note(ws, SL + 1, "OAR.CONCRETE.CRACKED on 1000 × t, N = 0: transformed section, n = Es / Ec (short term), no concrete tension.")
    table_header(ws, SL + 2, [(f"E{SL + 2}", "Case A full"), (f"F{SL + 2}", "Case B backfilled")])
    RSM = SL + 3; sym(RSM, "Ms"); desc(RSM, "working moment"); U(f"G{RSM}", "kNm")
    CA(f"E{RSM}", '=IF(«MsA»>0,«MsA»,"")', "0.00"); CA(f"F{RSM}", '=IF(«MsB»>0,«MsB»,"")', "0.00")
    C0 = RSM + 1
    CRR = [("dn", "neutral axis depth", "0.0", "mm"), ("Icr", "cracked second moment", "0.0", "×10⁶ mm⁴"),
           ("σst", "largest bar tension stress", "0", "MPa"), ("σsc", "", "0", "MPa"), ("σc", "extreme fibre compression", "0.0", "MPa")]
    for k_, (s_, ds, nf, u) in enumerate(CRR):
        rr = C0 + k_; sym(rr, s_); desc(rr, ds); U(f"G{rr}", u)
        for c in "EF": calc(ws, f"{c}{rr}", None, nf)
    C1 = C0 + len(CRR) - 1
    for c, sense in (("E", "Hogging"), ("F", "Sagging")):
        F(f"{c}{C0}", f'=IF({c}{RSM}="","",OAR.CONCRETE.CRACKED({SEC},{BARS_R},«Ec»,{c}{RSM},"{sense}",0))')
        arrays.append(f"{c}{C0}:{c}{C1}")
    RSL = C1 + 1; sym(RSL, "σs limit"); desc(RSL, "override, else exposure default"); U(f"G{RSL}", "MPa")
    CA(f"E{RSL}", "=IF(N(«slA»)>0,«slA»,«sdef»)", "0"); CA(f"F{RSL}", "=IF(N(«slB»)>0,«slB»,«sdef»)", "0")
    RSR = RSL + 1; sym(RSR, "ratio"); desc(RSR, "σst / limit")
    for c in "EF": CA(f"{c}{RSR}", f'=IF(OR({c}{RSM}="",NOT(ISNUMBER({c}{C0 + 2}))),"",{c}{C0 + 2}/{c}{RSL})', "0.00")

    # ---- minimum strength (information)
    MS = RSR + 2
    heading(ws, MS, "Minimum Strength – AS 3600 Cl 8.1.6.1 (information)")
    prop(MS + 1, "Z", "1000 t² / 6", "=1000*«t»^2/6", "0", "mm³", name="Zs")
    prop(MS + 2, "f'ct.f", "0.6 √f'c", "=0.6*SQRT(«fc»)", "0.00", "MPa", name="fctf")
    prop(MS + 3, "(Muo)min", "1.2 Z f'ct.f (P = 0)", "=1.2*«Zs»*«fctf»/1e6", "0.00", "kNm", name="Mmin")
    LAST = MS + 6
    note(ws, LAST - 1, "Not covered: shear, floor slab and floor / wall junction, flotation and hydrostatic relief, wind on the exposed wall,")
    note(ws, LAST, "compaction loads, two-way action of short walls, crack control by Cl 9.4 (bar stress limits above in lieu).")

    # ================================================================== SUMMARY + CHECKS
    heading(ws, 8, "Design Summary")
    lab("B9", "Adopted reinforcement", sz=7, color=GREY); lab("F9", "Max utilisation", sz=7, color=GREY); lab("I9", "Status", sz=7, color=GREY)
    ws.merge_cells("B10:E10"); ws.merge_cells("F10:G10"); ws.merge_cells("I10:K10")
    F("B10", '=«t»&" thk  ·  "&IF(«wbar»="None","",«wbar»&"-"&«ws»&" water face")&IF(AND(«wbar»<>"None",«sbar»<>"None"),"  +  ","")'
             '&IF(«sbar»="None","",«sbar»&"-"&«ss»&" soil face")&"  ·  "&«hbar»&"-"&«hs»&" horiz."')
    ws["B10"].font = font(12, True, color=GREEN); ws["B10"].alignment = LEFT
    CHK0, CHK1 = 15, 24
    c = ws["F10"]; c.value = f'=IF(COUNT(I{CHK0}:I{CHK1})=0,"–",MAX(I{CHK0}:I{CHK1}))'; c.font = font(12, True, color=GREEN); c.number_format = "0%"; c.alignment = LEFT
    ADD = [f"E{U0}:F{U1}", f"E{C0}:F{C1}"]
    errs = "+".join(f'COUNTIF({a},"#OAR*")' for a in ADD)
    pend.append(("I10", f'=IF($V$7,"UPDATE ADD-IN",IF({errs}>0,"INPUT ERROR",IF(COUNT(I{CHK0}:I{CHK1})=0,"PENDING",'
                        f'IF(OR(MAX(I{CHK0}:I{CHK1})>1,COUNTIF(J{CHK0}:J{CHK1},"NG")>0),"FAIL","PASS"))))'))
    ws["I10"].font = font(10, True, color=GREY); ws["I10"].alignment = CEN
    for x in ws["I10:K10"][0]: x.border = BOX
    passfail_cf(ws, "I10:K10", "$I$10")
    ws.conditional_formatting.add("I10:K10", FormulaRule(formula=['$I$10="UPDATE ADD-IN"'], fill=PatternFill(bgColor="C55A11"), font=Font(color="FFFFFF", bold=True)))
    F("B11", '="he "&TEXT(«he»,"0.00")&" m  ·  f\'c "&«fc»&" MPa  ·  K "&TEXT(«Ka»,"0.000")&", γ "&«gam»&", q "&«q»&" kPa"&IF(«hgw»>0,", GW "&TEXT(«hgw»,"0.00")&" m","")'
             '&IF(«Bw»>0,"  ·  walkway "&«Bw»&" m","")&"  ·  "&«model»&" block"')
    ws["B11"].font = font(7, color=GREY)
    table_header(ws, 13, [("B13:C13", "Check"), ("D13", "Basis"), ("E13", "Actual"), ("F13", "Limit"), ("G13", "Unit"),
                          ("H13", "Other"), ("I13", "Utilisation"), ("J13:K13", "Status")])
    heading(ws, 14, "Strength", sz=8)
    def chk(rr, s_, basis, actual, limit, unit_, util, status=None, nf="0.00", other=None, onf="0.00"):
        ws.merge_cells(f"B{rr}:C{rr}")
        if s_.startswith("="): F(f"B{rr}", s_)
        else: ws[f"B{rr}"].value = s_
        ws[f"B{rr}"].font = font(9); ws[f"B{rr}"].alignment = CEN
        desc(rr, basis)
        CA(f"E{rr}", actual, nf); CA(f"F{rr}", limit, nf)
        U(f"G{rr}", unit_); ws[f"G{rr}"].alignment = CEN
        CA(f"H{rr}", other, onf); CA(f"I{rr}", util, "0%")
        ws.merge_cells(f"J{rr}:K{rr}"); F(f"J{rr}", status if status else f'=IF(I{rr}="","–",IF(I{rr}<=1,"OK","NG"))')
        ws[f"J{rr}"].font = font(9, True, color=GREEN); ws[f"J{rr}"].alignment = CEN
    chk(15, "A  M*", "pool full, water face in tension", f"=E{RMS}", f"=E{RPM}", "kNm", f"=E{RUR}", other=f"=E{U0 + 13}", onf='"φ "0.00')
    chk(16, "B  M*", "backfilled, soil face in tension", f"=F{RMS}", f"=F{RPM}", "kNm", f"=F{RUR}", other=f"=F{U0 + 13}", onf='"φ "0.00')
    heading(ws, 17, "Serviceability", sz=8)
    for rr, c, s_, cs_ in ((18, "E", "A  σst", "pool full"), (19, "F", "B  σst", "backfilled")):
        chk(rr, s_, f'=IF({c}{RSM}="","{cs_} – no working moment","{cs_}, cracked  ·  Ms "&TEXT({c}{RSM},"0.00")&IF(N(«sl{c and ("A" if c == "E" else "B")}»)>0," (override)",""))',
            f'=IF({c}{RSM}="","",{c}{C0 + 2})', f"={c}{RSL}", "MPa", f"={c}{RSR}", nf="0",
            other=f'=IF({c}{RSM}="","",{c}{C0})', onf='"dn "0')
    heading(ws, 20, "Detailing (AS 2783)", sz=8)
    chk(21, "ρv", '="vertical, "&«sit»', "=«rhov»", "=«rhomin»", "", '=IF(«rhov»=0,99,«rhomin»/«rhov»)', nf="0.000%")
    chk(22, "ρh", '="horizontal, "&«nv»&" layer(s)"', "=«rhoh»", "=«rhomin»", "", '=IF(«rhoh»=0,99,«rhomin»/«rhoh»)', nf="0.000%")
    chk(23, "spacing", "max bar spacing", '=MAX(N(«ws»)*(«wbar»<>"None"),N(«ss»)*(«sbar»<>"None"),«hs»)', "=«smax»", "mm", "=E23/F23", nf="0")
    chk(24, "scope", '="area "&TEXT(«Bp»*«Lp»,"0.0")&" m² ≤ "&AreaMax&", L ≤ "&LenMax&" m"', "=MAX(«Bp»,«Lp»)", "=LenMax", "m",
        "=MAX(«Bp»*«Lp»/AreaMax,MAX(«Bp»,«Lp»)/LenMax)", other="=«Bp»*«Lp»", onf='0.0" m²"')
    heading(ws, 25, "Information (not in max utilisation)", sz=8)
    for rr, c, s_ in ((26, "E", "A  Muo,min"), (27, "F", "B  Muo,min")):
        chk(rr, s_, "Cl 8.1.6.1: Muo ≥ 1.2 Z f'ct.f", f"={c}{U0 + 12}", "=«Mmin»", "kNm",
            f'=IF(N({c}{U0 + 12})>0,«Mmin»/{c}{U0 + 12},99)', status=f'=IF(I{rr}<=1,"OK","info")')
    status_cf(ws, f"J{CHK0}:K27"); util_cf(ws, f"I{CHK0}:I27", f"I{CHK0}")
    F("B12", f'=IFERROR(IF({errs}>0,"Add-in error – check the add-in cells on the calculation pages",IF(COUNT(I{CHK0}:I{CHK1})=0,"","Governs: "&INDEX(B{CHK0}:B{CHK1},MATCH(MAX(I{CHK0}:I{CHK1}),I{CHK0}:I{CHK1},0))'
             f'&" – "&INDEX(D{CHK0}:D{CHK1},MATCH(MAX(I{CHK0}:I{CHK1}),I{CHK0}:I{CHK1},0)))),"")')
    ws["B12"].font = font(7, color=GREY)
    note(ws, 28, "Case A: water to hwat, no soil support. Case B: soil to H with groundwater and surcharge, no water inside. σs limits: Pool Data tab, or override below.")

    # ================================================================== resolve, arrays, validation, print
    for ref, f in pend: ws[ref].value = Fx(f)
    for ref in arrays:
        top = ref.split(":")[0]; ws[top].value = ArrayFormula(ref, ws[top].value)
    def dvl(formula, ref):
        v = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(v)
        for part in ref.split(): v.add(part)
    dvl('"Rectangular,Curvilinear,Parabolic"', "E40"); dvl("=BarList", "E43:E45"); dvl('"Yes,No"', "E48")
    dvl("=SitList", "E49"); dvl('"' + ",".join(CLSL) + '"', "E50"); dvl('"' + ",".join(DIRS) + '"', "E63"); dvl("=ExpList", "E75")
    for rr in range(13, LAST + 1):
        if ws.row_dimensions[rr].height is None: ws.row_dimensions[rr].height = 14
    ws.print_area = f"A1:K{LAST}"
    for b_ in (50, CS - 1, SL - 1): ws.row_breaks.append(Break(id=b_))
    return ws


# ---------------- example: the old LO&A sheet's inputs (13 Swagman) ----------------
w1 = dict(loc="Example – previous LO&A sheet", project="13 Swagman",
          B=3.5, L=12.5, t=200, Hmax=2.0, R=0.3, Hc=0, fb=0, fc=25,
          wbar="S12", ws=150, sbar="None", hbar="S12", hs=200, cw=70, cs=50, hout="Yes",
          gam=18, gsat=20, Ka=0.333, q=2.5, Hw=0, gw=10, Bw=0)


if __name__ == "__main__":
    build_tab("W1", w1)
    wb._sheets = [wb["W1"], wb["Pool Data"], wb["Bars"]]
    wb.active = 0
    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(OUT)
    print("saved", OUT)

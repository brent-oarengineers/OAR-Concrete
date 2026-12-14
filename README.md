# OAR Concrete

Excel add-in and calc templates for reinforced concrete design to AS 3600-2018, in the OAR house calc style.
Loaded by the shared OAR Loader (brent-oarengineers/OAR-Excel-Loader), like OAR Steel and OAR Timber; the release zip follows its `ADDIN-CONTRACT.md`.

v0.1 has the **RC flexural member** calc (slab strip or beam, sagging and hogging, ULS and cracked SLS
stresses). The engine is general enough for the next sheet, **columns** (rectangular and circular, M–N curves,
biaxial bending): see *Groundwork for the column sheet* below.

## What is where

| Folder | Contents |
|---|---|
| `src/OAR.Concrete.Core` | Section engine (F#, netstandard2.0). No Excel code. |
| `src/OAR.Concrete.Excel` | Excel-DNA add-in (net48): converts sheet ranges to the engine and back. One .xll per bitness. |
| `tests/OAR.Concrete.Tests` | Benchmark tests (plain console runner): closed-form cases, `tools/reference_check.py`, Brent's pile script. |
| `tools/` | `reference_check.py` – independent scipy re-implementation used to produce benchmark values; `Circular_Pile_AS3600.py` – Brent's original pile script (curvilinear benchmark); `check_panel_template.py` / `check_pool_template.py` – LibreOffice checks of the tilt panel and pool shell sheets. |
| `template/` | `OAR - RC Flexural Design.xlsx`, `OAR - RC Column Design.xlsx`, `OAR - Tilt Panel Design.xlsx` and `OAR - Pool Shell Design.xlsx`, with the scripts that build them (`build_template.py`, `build_column_template.py`, `build_panel_template.py`, `build_pool_template.py`, shared style in `oar_style.py`). |
| `deploy/` | `Install-OARConcrete.cmd/.ps1` – old installer, now only forwards to the OAR Loader's installer (`..\OAR Loader\Install-OARAddins.cmd`). |

## How the engine works (in plain terms)

`Core` is built in layers, each file using only the ones above it:

1. **Materials.fs** – f'c checks, Ec (Table 3.1.2, interpolated), α2 and γ (Cl 8.1.3), α1 (Cl 10.6.2.2), f'ct.f, and three
   concrete stress–strain laws, all with **compression positive**:
   - *Rectangular*: α2 f'c wherever the strain is at least εcu(1 − γ) – that is exactly "α2 f'c over γ dn from the
     extreme fibre", written as a stress–strain law so the same integrator handles any shape.
   - *Curvilinear*: the Cl 3.1.4 curve from your `Circular_Pile_AS3600.py` (σcp = 0.9 f'c, εcp = 4.11 σcp^0.75 / Ec,
     n = Ec / (Ec − Ecp), k = 1 rising, max(0.67 + σcp/62, 1) falling).
   - *Parabolic*: parabola to 0.9 f'c at ε0 = 2 × 0.9 f'c / Ec (Hognestad, initial slope Ec), flat to εcu = 0.003.
     This is the block RAM Concept uses, so results compare directly with its section audits.
   - Steel: elastic – perfectly plastic, Es 200 GPa.
2. **Geometry.fs** – concrete regions: polygons, circles, and voids (for hollow sections later). The analysis cuts
   the compression zone into thin bands parallel to the neutral axis. A polygon band is found by clipping the polygon
   with two lines (Sutherland–Hodgman) and the shoelace formulas; a circle band uses the exact circular-segment
   formulas (your hand derivation: chord 2√(2Rx − x²) integrated).
3. **Section.fs** – a section = regions + individual bars (x, y, area, fsy, Es). Builders for a b × D rectangle and a
   circle. `strips` puts a band boundary wherever the stress law has a step or kink (the edge of the rectangular
   block, εcp, ε0), so the rectangular block is integrated exactly.
4. **Ultimate.fs** – strain compatibility. For a direction θ (90° = top in compression, −90° = bottom) and a
   neutral-axis depth dn, the extreme fibre is at 0.003; concrete stresses are summed band by band, bars get
   σs − σc (displaced concrete) when in compression. `solveDn` bisects on dn until the internal force equals the
   applied N (0 for a slab or beam). Reports dn, kuo (to the outermost tension bar), ku (to the tension resultant),
   strains and stresses, forces, lever arm and Mu.
5. **Service.fs** – cracked elastic section: linear concrete, no tension, (Es − Ec) at compression bars (= the usual
   (n − 1)Asc). With N = 0 the neutral axis comes from "first moment = 0", then curvature from M. Gives dn, Icr, bar
   stresses and the extreme-fibre concrete stress. Pass Ec / (1 + φcc) for a long-term modular ratio.
6. **Design.fs** – φ (Table 2.2.2) for bending, bending + compression and bending + tension, squash load, balanced dn.
7. **Interaction.fs** – M–N curve for one direction (pure tension → pure bending → … → squash), with φ.
8. **Flexure.fs** – Muo with φ and the two Class L treatments: *whole section* (φ = 0.65 if any Class L bar is in
   tension) or *L steel only* (Class L areas × kL = 0.65/φ, φ from the Class N formula on that reduced section,
   iterated until φ and kL agree), plus the largest Class L tensile strain.

## How the calc sheet uses the add-in

Code checks are visible worksheet formulas: bar areas and depths (the *Reinforcement Layers* table), α2, γ, Ec, n,
φ, minimum strength, crack-control limits, bar spacing and shrinkage steel. Only the section analysis comes from
the add-in:

```
=OAR.CONCRETE.ULT(shape, dims, bars, fc, model, sense, [N], [Ec], [classes], [classL])   spills 16 values down
=OAR.CONCRETE.CRACKED(shape, dims, bars, Ec, M, sense, [N])            spills 5 values down
```

| Argument | |
|---|---|
| `shape` | `Rect` (dims = b, D) or `Circle` (dims = D) |
| `bars` | rows of **As (mm²) \| depth from top face (mm) \| fsy (MPa) \| [x from left, mm] \| [Es]**; zero / blank rows skipped. On the sheet this is the Reinforcement Layers table (one row per layer). |
| `model` | `Rectangular`, `Curvilinear` or `Parabolic` |
| `sense` | `Sagging` (top in compression), `Hogging`, or an angle in degrees for the column sheet |
| `N` | axial force, kN, compression + (blank = 0) |
| `classes` | one cell per bars row, `N` or `L` (the Class column of the layers table) |
| `classL` | `Whole section 0.65` (default) or `L steel only` |

`ULT` spills: dn, kuo, ku, do, d, εst, σst, σsc, Cc, Cs, T, z, Muo, φ, kL, εsL (mm, MPa, kN, kNm). With L steel only,
dn … Muo are for the reduced section. φ, kL and εsL are blank when N ≠ 0.
`CRACKED` spills: dn, Icr (×10⁶ mm⁴), σst (largest bar tension), σsc, σc.
Also `OAR.CONCRETE.MNCURVE(...)` (rows N, M, dn, φ, φN, φM – preview for the column sheet) and
`OAR.CONCRETE.VERSION()`. Errors show as `#OAR! …` text, and the summary status then reads INPUT ERROR.

**Add-in version check (as OAR Steel).** Each calc tab records the add-in version it was built for (cells V3:V7, beside
the location frame, not printed). Under the title bar it reads *Calculated with OAR Concrete x.y.z*; if the installed
add-in is older than the template, or not loaded, the line turns red ("⚠ Add-in … is older than this template – update
the add-in and restart Excel") and the status box shows **UPDATE ADD-IN** on screen and on the printout.

### The flexural calc tab

- **Member type** Slab / Beam. Slab: b = strip width (1000 per metre), mats as *bar @ spacing*, cover to the bar.
  Beam: *number × bar*, cover to the ligature plus the ligature size.
- **Reinforcement layout**: *Top & bottom* (bar "None" on a face for a single layer at cover – the other face's steel
  is then the tension steel in that direction) or *Single mat – central / at top cover / at bottom cover* (one mat in the Top column at D/2 or at the
  entered cover, extras on top of it in the Top column and under it in the Bottom column; pool shells, slabs on ground). The *Tension Reinforcement by Direction*
  table shows which bars are used for φ, minimum strength and crack control in each direction.
- Each face: main bars plus extras (number within b, bar, layer 1 alongside or layer 2 inside with a clear gap).
  Class S bars S10–S32 (fsy 250 MPa) and mesh wires L6–L12 are on the Bars tab (Class L; SL92 = L9 @ 200).
- ULS both directions with the selected stress block; the other block (rectangular ↔ curvilinear) is shown as an
  info row for comparison.
- φ from kuo, Class N formula. Class L (dropdown *Class L reinforcement, φ*): **Whole section 0.65** (default, Table
  2.2.2 as written: any Class L bar on the tension face) or **L steel only** (Class L areas × 0.65/φ, judgement –
  printed as such on the calc). In L steel only mode the largest Class L tensile strain at ULS is checked against
  1.5 % (Class L uniform elongation); in whole-section mode it is shown as info.
- Minimum strength: Muo ≥ 1.2 Z f'ct.f, or deemed-to-comply Ast ≥ αb (D/d)² f'ct.f/fsy · bd (OK* when only the
  deemed route passes). αb 0.20 beams; slabs 0.19 on beams/walls, 0.24 on columns.
- SLS: σscr under Ms* ≤ σs.max and σscr.1 under Ms1* ≤ 0.8 fsy, both faces. σs.max = larger of Table A (largest
  bar diameter; slabs by Ds ≤ / > 300) and Table B (c/c spacing, bars under half the largest diameter ignored), AS 3600-2018
  Amdt 2 Tbl 8.6.2.2 (beams) / 9.5.2.1 (slabs) for w'max 0.2, 0.3 or 0.4 mm (input, default 0.3), linear interpolation.
  *Legacy* gives the previous OAR sheet's fits to the 2009 tables. The tables are on the *Crack Control* tab and
  reproduce RAM Concept's limits (205.2, 242.5, 215.8 MPa); RAM takes spacing as b / (bars + 1), the sheet b / bars.
  Bar spacing ≤ 300 (beam) or
  min(2D, 300) (slab); slab shrinkage & temperature steel as the previous OAR slab sheet.

### The tilt panel calc tab

One tab per panel (or panel zone); in-service only (lifting and bracing by the contractor's lifting designer).
The analysis is done in any FE package; the sheet checks the reinforcement to AS 3600.

- **Design strip**: *Unit width* (b = 1000, actions per metre, extras at spacing) or *Isolated leg / head* (width b,
  actions are strip totals, extra vertical bars as a number in b). Horizontal bending stays per metre of height.
- **Inputs** per ULS combination (6 rows): N*, second-order M*y in the span, M*y at the support (parapet / bracket)
  and M*x. SLS (working): Ns, Ms+ inward and Ms− outward, optional bar stress limit.
- **Screenshots**: frames to the right (M:T) for the ULS and SLS plate results, printed as extra pages.
- **Moments are second order** from the analysis – no magnifier. M*d = max(|M*y span|, 0.05 tw N*).
- **Capacity**: vertical φMu at N* (`COLUMN`), M*y at the support, horizontal M*x against the horizontal bars (`ULT`).
  Extras (inside / outside face) count in the capacity and must be where the peak moment is.
- **SLS**: cracked bar stress σst at Ms+ and Ms− with Ns (`CRACKED`, n = Es/Ec), reported in the checks table; a
  check when a σs limit is entered.
- **Detailing**: wall minimums (Cl 11.7) and spacing.
- Not covered: shear, slenderness and deflection (in the analysis), lifting and bracing.

Example tabs (illustrative results): P1 180 panel, central N12-200 / N12-250, unit width; P2 600 leg beside an
opening, N12-200 + 2N16 extra on the inside face. `python tools/check_panel_template.py` confirms every case
against an independent calc (needs LibreOffice).

### The pool shell calc tab (OAR - Pool Shell Design.xlsx)

Replaces the old LO&A *Pool Design.xlsm* (AS 2783-1992, `ULTCAPACITY_SLAB` / `CRACKEDSTRESS_SLAB`). One tab per pool
wall, per metre, cantilevered from the floor at he = Hmax − R/2; bar depths are measured from the water face.

- **Case A – pool full, no soil**: water to he − freeboard (+ cantilever walkway), water face in tension (`"Hogging"`).
- **Case B – backfilled, pool empty**: earth pressure K γ, groundwater (submerged soil + water), surcharge
  (+ walkway), soil face in tension (`"Sagging"`).
- **Walkway** outward or inward; its G takes the adverse (1.2) or favourable (0.9) factor by the sign of its moment
  in each case, its Q counts only where adverse. All load factors (ULS γ and SLS ψ) are inputs; defaults as the old
  sheet (1.5 on Case B, 1.2 water, unfactored SLS).
- **Reinforcement**: vertical bars on each face (None = single layer), horizontal bars with each vertical layer, covers
  to the outermost bar, horizontal bars outside the verticals Yes / No.
- **ULS**: `ULT` both cases, φ from Table 2.2.2, Class L option. **SLS**: `CRACKED` σst at the working moment against a
  limit from the water exposure (Pool Data tab: Normal 130 / Aggressive 100 MPa), with an override for each case.
- **Detailing**: AS 2783 Table 2 minimum ratios and spacing, AS 2783 scope (area ≤ 100 m², L ≤ 16.7 m).
- **Information**: AS 3600 Cl 8.1.6.1 minimum strength, not counted in the max utilisation.
- Not covered: shear, floor slab and junction, flotation / hydrostatic relief, wind, compaction loads, two-way action.

Example tab W1 is the old sheet's 13 Swagman job: M* 12.66 / 11.62 kNm (as the old sheet), φMuo 16.75 / 13.01 kNm,
σst 141 / 133 MPa vs 130 – FAIL on SLS. `python tools/check_pool_template.py` checks it against an independent calc
(needs LibreOffice).

## Checking the template in Excel

With the add-in loaded the example tabs should read:

| Tab | Member | Max utilisation | Governs |
|---|---|---|---|
| S2 | 150 pool floor, f'c 32, SL92 central + 5 N12 under the mat | 90 % PASS | shrinkage steel 263 vs 291 mm² (minor control) |
| S1 | 175 slab, f'c 32, SL92 T&B + 3 N16 top (previous slab sheet example) | 108 % FAIL | hogging σscr 279 MPa vs 257.5 (Tbl 9.5.2.1(B), s 125, w' 0.3); φMuo 36.7 vs M* 37.3 kNm also NG (φ 0.65, Class L) |
| S1, *L steel only* | same | 94 % PASS | Class L strain 1.42 % vs 1.5 %; hogging φMuo 44.4 (φ 0.85, kL 0.765) |
| B1 | 1200 × 600 band beam, f'c 40, 7 + 4 N24 top (2 layers), 6 N24 bottom | 141 % FAIL | hogging σscr 332 MPa vs 234.9 (Tbl 8.6.2.2(B), s 175, w' 0.3) |

Key values (engine = `tools/reference_check.py` to 4 figures): S1 Muo 32.73 / 56.43 kNm, dn 25.25 mm both ways,
σscr 158 / 279 MPa; B1 Muo 751.2 / 1176.9 kNm, σscr 75.5 / 331.5 MPa.

## What is checked, and against what

`dotnet run --project tests/OAR.Concrete.Tests -c Release` (86 checks):

| Area | Benchmark | Tolerance |
|---|---|---|
| Rectangular block, singly reinforced | dn = Ast fsy / (α2 f'c γ b), Muo = T(d − γdn/2) | 1e-7 |
| Rect / parabolic / curvilinear, doubly reinforced beam, sag and hog | `reference_check.py` (scipy quad + brentq) | 2e-5 |
| Cracked section, singly reinforced | kd, Icr = bx³/3 + nAst(d − x)², σs, σc closed form | 1e-5 |
| Cracked section with (n − 1)Asc, both directions | `reference_check.py` | 1e-5 |
| RAM Concept Final Design Check, 1000 × 250 slab: section 11, section 21, section 21 with 4/N12 top + RAM extras (parabolic, Ec 29 910) | Muo, dn, φMu sag and hog (incl. top bars in tension), cracked σs and σc | 0.1 % / 1.5 % |
| Circular pile, curvilinear | Brent's `Circular_Pile_AS3600.py`: Mu 106.345 kNm, dn 85.81, kuo 0.2524 | 5e-5 |
| Circle vs 720-gon of equal area; 8-bar pile rotated 45° | same Mu | 2e-4 / 1e-6 |
| Class L, whole section / L steel only | S1 φ 0.65 vs φ 0.85, kL 0.765, φMuo 44.39; iterated case φ 0.8327, φMuo 606.43 (`reference_check.l_steel_only`) | 2e-5 |
| M–N curve | squash α1 f'c Ac + fsy As, pure tension, pure-bending point = Muo, solve for N = 1500 kN | 1e-9 |

## Open items to confirm before relying on them

- **Crack widths by calculation** (Cl 8.6.2.3) are not built in; the tables (Cl 8.6.2.2 / 9.5.2.1) are.
- **Shrinkage steel** uses the previous sheet's interpolation on b D (the old sheet used b d).
- **Squash load**: RAM Concept uses gross Ac (Nuo = α1 f'c Ag + fsy As); the engine deducts the bar area. The column sheet
  uses the net area (slightly conservative, about 1 % on Nuo at 2 % steel).
- **Tilt panels**: AS 3600 clause numbers for wall reinforcement (Cl 11.7.1–11.7.3) are as understood – confirm.
  Moments are taken as second order from the analysis; the sheet applies no magnifier.
- **Pool shell**: AS 2783 Table 2 ratios and the 130 / 100 MPa bar stress limits are carried over from the old LO&A
  sheet (Pool Data tab) – confirm against the current standard.
- **φ0 for compression members**: Amdt 2 gives φ0 = 0.65 kφ; the column sheet takes φ0 as an input (default 0.60).
  Confirm the kφ value you want as the office default.
- Not covered: shear, torsion, deflection, detailing.

## The column calc tab (OAR - RC Column Design.xlsx)

Tabs C1 (rectangular example, Brent's previous RC_Column sheet) and C2 (Ø600 pile, 6N20) plus a Bars data tab.

- **Inputs**: shape (rectangular / circular), size, f'c, stress block, φ0, biaxial method, cover, ligature, typical
  bar and bars per face (or number of bars for a circle), Lu, k per axis, βd, and up to six load cases
  (N*, Mx and My at top and bottom).
- **Bars**: the typical layout comes from `OAR.CONCRETE.BARLAYOUT` (perimeter bars, corners included). Ten custom
  rows in the Bar Schedule take any bar at any x, y (from the section centre); set the typical bar to "None" for a
  fully custom layout. Custom bars can be any bar on the Bars tab (own fsy and Es), e.g. TB threadbar.
- **Slenderness (braced only)**: Cl 10.3 short-column limit, Nc from Cl 10.4.4 with βd = 0 when Le/r ≤ 40 and
  N* ≤ M2/(2D), km and δb ≥ 1 per axis, minimum eccentricity 0.05D about each axis.
- **Capacity**: `OAR.CONCRETE.COLUMN` finds the neutral-axis direction θ for which the capacity vector (Mux, Muy)
  points along the design moment (M*x, M*y) at N*, by strain compatibility. φ from Table 2.2.2 (φ0 + (φb − φ0)(1 − N/Nub)
  above zero). Above the point where dn = D/γ the capacity runs in a straight line to Nuo.
- **Cl 10.6.4** interaction (αn = 0.7 + 1.7 N*/(0.6Nuo), 1 ≤ αn ≤ 2) is shown for every case; for rectangular sections the
  *Biaxial check governing* input picks it or strain compatibility for the check. Circular sections always use strain
  compatibility (any direction is a principal axis).
- **Custom section** (Shape = *Custom polygon*): up to 12 corners (x, y) in order round the section; any edge can be a
  circular arc (rise from the chord, + out / − in, drawn as 48 chords). Typical bars go at every corner plus a number
  along each edge, at cover + ligature + db/2 from the faces – following the arcs (`OAR.CONCRETE.BARLAYOUT` with
  shape `Polygon`). Gross properties from `OAR.CONCRETE.SECTIONPROPS`; r = √(I/Ag). Biaxial by strain compatibility.
  Example tab C3: 1000 × 200 blade with the soffit curving up to 150 deep at mid-width, N16 bars following the curve.
- **Key points** (page 1): φN and φM about each axis at squash, decompression (dn = do), balanced, pure bending and
  pure tension.
- **Graphics** (OAR ribbon > **Column graphics**): a window, like OAR Steel / Timber's View graphics, drawing the active
  column tab – the section and bars to scale (coloured by bar type), the M–N interaction about x and about y in both
  directions (unfactored and φ, key points, design actions), and the moment contour at each load case's N* with the
  capacity along the load direction and |M*d| / φMu. It reads the tab's OAR.CONCRETE.COLUMN formulas, follows edits and
  the column tab in front, and saves one or all pictures to PDF (A4) for the calc record. Drawn by
  `src/OAR.Concrete.Core/ColumnView.fs` (plain data, tested), shown by `src/OAR.Concrete.Excel/ColumnWindow.fs`.

New add-in functions: `BARLAYOUT`, `COLUMN`, `COLUMNAXIS`, `MNCOLUMN`, `MCONTOUR`. Checked against a 2 mm fibre-grid
reference (uniaxial and biaxial, within 0.3 %) and Brent's pile calculator (Ø600 6N20: Mu 222.3 vs 221.7 kNm).

Not covered: unbraced (sway) columns, ligature spacing / confinement, detailing.

## OAR ribbon – Export calcs to PDF

The add-in adds an **OAR** tab to the ribbon with **Export calcs to PDF**. It finds every visible tab coloured OAR
green (465A52 – the house calc tab colour), in tab order, groups them and exports them as one PDF using each tab's print
area and page setup. Data tabs (B8ADA5 or no colour) and hidden tabs are left out. It asks where to save
(default `<workbook> - Calcs.pdf` next to the workbook) and opens the PDF afterwards.

It is not concrete-specific: it works in any OAR calc workbook (steel, timber, wind, signs) because OAR Concrete is
installed on every PC. Code: `src/OAR.Concrete.Excel/Ribbon.fs`. The ribbon tab uses `idQ="oar:OarTab"`, so other
OAR add-ins can add their own groups to the same tab.

## Building and testing

```
dotnet run --project tests/OAR.Concrete.Tests -c Release
dotnet build src/OAR.Concrete.Excel -c Release
python template/build_template.py
```

The packed add-ins are `src/OAR.Concrete.Excel/bin/Release/net48/publish/OAR.Concrete.Excel-AddIn64-packed.xll`
(and the 32-bit one). GitHub Actions does the same on every push and publishes a release from `main`
(see `DEPLOYMENT.md`).

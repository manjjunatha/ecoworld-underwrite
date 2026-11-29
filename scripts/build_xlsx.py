"""Build Ecoworld_Underwrite_Model.xlsx with live formulas (5 tabs per PRD Section 7)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.formula import DataTableFormula
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.comments import Comment

OUT = sys.argv[1]
F = "Arial"
BLUE = Font(name=F, size=10, color="0000FF")
GREEN = Font(name=F, size=10, color="008000")
BLACK = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
TITLE = Font(name=F, size=14, bold=True, color="1F3864")
HDR = Font(name=F, size=10, bold=True, color="FFFFFF")
NAVY = PatternFill("solid", fgColor="1F3864")
YEL = PatternFill("solid", fgColor="FFFF00")
GREY = PatternFill("solid", fgColor="F2F2F2")
TEAL = PatternFill("solid", fgColor="DDEBF7")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
CR = '#,##0;(#,##0);"-"'
CR1 = '#,##0.0;(#,##0.0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
SF = '#,##0;(#,##0);"-"'

wb = Workbook()

def style_all(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, size=c.font.size if c.font and c.font.size else 10,
                              bold=c.font.bold if c.font else False,
                              color=c.font.color if c.font else None)

def header(ws, row, labels, col=1):
    for i, l in enumerate(labels):
        c = ws.cell(row, col + i, l)
        c.font = HDR; c.fill = NAVY; c.alignment = Alignment(wrap_text=True, vertical="center")

# ---------------------------------------------------------------- 1_Facts
fx = wb.active; fx.title = "1_Facts"
fx["A1"] = "1_Facts — every hard input, with source, page and date"; fx["A1"].font = TITLE
fx["A2"] = ("Blue = hard input typed from a source. Primary = filing / regulator document; Secondary = press or aggregator summary "
            "(re-check before quoting). All other tabs only reference these cells. ₹ Cr = ₹ crore = ₹10 million.")
fx["A2"].font = Font(name=F, size=9, italic=True)
header(fx, 4, ["ID", "Input", "Value", "Unit", "Source", "URL", "Page", "As-of date", "Type", "Note"])
VR = "https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf"
PR = "https://brookfieldindiareit.in/files/results/Press-Release-Q2-2026.pdf"
HY = "https://files.brookfieldindiareit.in/Intimation_of_Half_Year_Report_1_44da58cff2.pdf"
EP = "https://files.brookfieldindiareit.in/Earnings_Presentation_6749851393.pdf"
MB = "https://www.multibagg.ai/market-pulse/articles/ecoworld-valuation-september-2026-ppt-cmvzmyff8003j2vpei5yko6vh"
facts = [
 # key, ID, label, value, unit, source, url, page, date, type, note, fmt
 ("price","D1","Acquisition price — enterprise value, 100% interest",13125,"₹ Cr","Brookfield India REIT Q2 FY2026 press release (₹131,250 mn)",PR,"Transaction section (no page nos.)","2025-11-05","Primary","EV includes the property-management (CIOP) platform — confirmed by Sep-2026 valuation report Note 2 (p.358).",CR),
 ("acres","D2","Campus land",48,"acres","Brookfield India REIT Q2 FY2026 press release",PR,"Transaction section","2025-11-05","Primary","",CR),
 ("area_total","D2b","Total campus area (headline)",7700000,"sq ft","Brookfield India REIT Q2 FY2026 press release ('7.7M sf')",PR,"Transaction section","2025-11-05","Primary","Rounded headline figure; used only for ₹/sq ft on total area.",SF),
 ("area_op","D3","Operational leasable area (15 towers)",7684894,"sq ft","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.356","2026-09-30","Primary","Total incl. 79,634 sq ft future development = 7,764,528 sq ft. Leased: 7,299,286 sq ft.",SF),
 ("area_comp25","D3b","Completed leasable area at acquisition",7618402,"sq ft","Ecoworld valuation report (L. Anuradha), 30 Sep 2025",VR,"p.3, p.36","2025-09-30","Primary","Plus 79,634 sq ft future development = 7,698,036 sq ft total.",SF),
 ("area_fut","D3c","Future development area (1 tower, land stage)",79634,"sq ft","Ecoworld valuation report, 30 Sep 2025",VR,"p.3","2025-09-30","Primary","Not modelled (value ₹77.2 Cr in Sep-26 valuation).",SF),
 ("occ","D3d","Committed occupancy (operational, excl. Campus 3A–3C)",0.946,"%","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.356–357","2026-09-30","Primary","95.0% including Campus 3A–3C (Honeywell ~0.6 msf, vacating Mar-2028 to Campus 5A/5B). Acquisition report: 94.4% (p.3, p.37).",PCT),
 ("rent","D4","In-place office rent, excl. parking",103.7,"₹/sq ft/month","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.357","2026-09-30","Primary","Replaces PRD's ₹105 (brochure). ₹98.8 incl. Campus 3A–3C. Investor update shows ₹107.9 on a different area basis (Campus 3 excluded). Acquisition report: ₹94.4 (p.37).",NUM2),
 ("rent_brochure","D4b","In-place rent per Brookfield Properties brochure (cross-check only)",105,"₹/sq ft/month","Brookfield Properties brochure, D&B GCC event","https://www.dnb.co.in/EVENTS/GCC-HYD/IMAGES/2026/BRANDED-CONTENT/Advertisements/Brookprop.pdf","n/a","2026","Primary (marketing)","Not used in model.",NUM2),
 ("wale","D4c","WALE (weighted average lease expiry)",6.4,"years","Brookfield India REIT Q2 FY27 Investor Update (earnings presentation)",EP,"p.12","2026-09-30","Primary","Replaces PRD's 6.1 yrs (brochure). Acquisition valuation report: 5.6 yrs (p.43) — used as the Low case.",NUM2),
 ("wale25","D4d","WALE at acquisition",5.6,"years","Ecoworld valuation report, 30 Sep 2025",VR,"p.43","2025-09-30","Primary","~38% of occupied area expired/expiring 2025–2028 (p.43).",NUM2),
 ("mr","D5a","Achievable market rent, office, excl. parking",115,"₹/sq ft/month","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.357","2026-09-30","Primary","₹120 incl. parking (parking ₹5/sq ft/month). Acquisition report: ₹114 incl. parking (p.48).",NUM2),
 ("esc","D5b","Contractual escalation per 3-year period",0.15,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.48","2025-09-30","Primary","'15% at the end of a 3-year escalation period'; normal lease tenure 9 yrs.",PCT),
 ("cap","D5","Valuer capitalisation (exit) rate, operational buildings",0.0775,"%","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.358","2026-09-30","Primary","Acquisition report used 8.00% (p.52, p.56).",PCT2),
 ("cap25","D5c","Valuer exit cap rate at acquisition",0.08,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.52, p.56","2025-09-30","Primary","",PCT2),
 ("disc","D6","Valuer discount rate, operational buildings",0.115,"%","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.358","2026-09-30","Primary","Future development: 12.75%. Same 11.50% used for every operational REIT asset.",PCT2),
 ("disc25","D6b","Valuer discount rate (WACC) at acquisition",0.1175,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.54","2025-09-30","Primary","Cost of debt 8.40% @45%, cost of equity 14.50% @55%.",PCT2),
 ("ke","D6c","Valuer cost of equity",0.145,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.54","2025-09-30","Primary","",PCT2),
 ("kd","D6d","Valuer cost of debt",0.084,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.54","2025-09-30","Primary","PRD range 7.90–8.40%.",PCT2),
 ("wd","D6e","Debt weight in WACC",0.45,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.54","2025-09-30","Primary","",PCT),
 ("mv26","D7","Ecoworld market value, 30 Sep 2026 (incl. CIOP)",15327,"₹ Cr","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.315, p.358","2026-09-30","Primary","Operational ₹15,249.8 Cr + future dev ₹77.2 Cr (₹153,270 mn).",CR),
 ("mv25","D7b","Ecoworld market value, 30 Sep 2025 (acquisition)",14003.1,"₹ Cr","Ecoworld valuation report, 30 Sep 2025 (₹140,031 mn)",VR,"p.4, p.57","2025-09-30","Primary","Completed ₹13,939.2 Cr + future dev ₹63.9 Cr.",CR1),
 ("pm","D7c","Property-management platform (CIOP) value inside EV",488.7,"₹ Cr","Brookfield India REIT Half-Yearly Report 2026-27 — Summary Valuation Report (valuer L. Anuradha), 30 Sep 2026",HY,"p.358 (Note 2)","2026-09-30","Primary","₹4,887 mn attributable to the Property Manager Company (CIOP); included in total value. Used only to show a real-estate-only price.",CR1),
 ("oi_park","D8a","Year-1 parking income (valuer)",28.78,"₹ Cr","Ecoworld valuation report, Annexure 1 (₹287.8 mn)",VR,"p.60","2025-09-30","Primary","",NUM2),
 ("oi_cam","D8b","Year-1 additional CAM income (valuer)",4.81,"₹ Cr","Ecoworld valuation report, Annexure 1 (₹48.1 mn)",VR,"p.60","2025-09-30","Primary","",NUM2),
 ("oi_sign","D8c","Year-1 signage income (valuer)",0.39,"₹ Cr","Ecoworld valuation report, Annexure 1 (₹3.9 mn)",VR,"p.60","2025-09-30","Primary","",NUM2),
 ("oi_tel","D8d","Year-1 telecom income (valuer)",0.32,"₹ Cr","Ecoworld valuation report, Annexure 1 (₹3.2 mn)",VR,"p.60","2025-09-30","Primary","",NUM2),
 ("oig","D8e","Other-income growth used by valuer",0.05,"% p.a.","Ecoworld valuation report, 30 Sep 2025",VR,"p.49","2025-09-30","Primary","",PCT),
 ("noi25","D8f","Valuer Year-1 NOI at acquisition",770.8,"₹ Cr","Ecoworld valuation report (₹7,708 mn)",VR,"p.49","2025-09-30","Primary","Annexure 1 shows ₹753.2 Cr for completed buildings (p.60).",CR1),
 ("rent25","D8g","In-place rent at acquisition",94.4,"₹/sq ft/month","Ecoworld valuation report, 30 Sep 2025",VR,"p.37","2025-09-30","Primary","Office tenants only.",NUM2),
 ("occ25","D8h","Committed occupancy at acquisition",0.944,"%","Ecoworld valuation report, 30 Sep 2025",VR,"p.3, p.37","2025-09-30","Primary","",PCT),
 ("mrg25","D8i","Valuer market-rent growth from FY27",0.05,"% p.a.","Ecoworld valuation report, 30 Sep 2025",VR,"p.48–49","2025-09-30","Primary","'5–6% medium to long term'.",PCT),
 ("capex","D8j","Maintenance capex (valuer)",0.02,"% of revenue","Ecoworld valuation report, 30 Sep 2025",VR,"p.50","2025-09-30","Primary","Base rent + parking.",PCT),
 ("exitcost","D8k","Transaction cost on exit (valuer)",0.005,"% of TV","Ecoworld valuation report, 30 Sep 2025",VR,"p.50","2025-09-30","Primary","",PCT2),
 ("repo","D9","RBI policy repo rate (+25 bp, stance: calibrated tightening)",0.055,"%","RBI MPC resolution, 5–7 Oct 2026","https://rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=63839","Web page","2026-10-07","Primary","",PCT2),
 ("gsec","D10","India 10-year G-sec yield (latest)",0.0728,"%","TradingEconomics news stream","https://tradingeconomics.com/india/government-bond-yield/news/601020","Web page","2026-11-26","Secondary","Corroborated: 7.32–7.34% mid-Nov (TradingEconomics); Bank of Baroda Research expects 7.25–7.35% for November. Primary check: RBI/CCIL.",PCT2),
 ("gsec25","D10b","India 10-year G-sec yield when price was set (Nov 2025, monthly)",0.0654,"%","OECD via FRED (INDIRLTLT01STM)","https://fred.stlouisfed.org/series/INDIRLTLT01STM","Series page","2025-11","Secondary","Used only to measure the rate move since pricing.",PCT2),
 ("blr_rg","D11","Bengaluru prime office rent growth, YoY",0.115,"%","Knight Frank APAC Office Q3 2026 via Business Standard","https://www.business-standard.com/s/2gAABWm","n/a","2026-Q3","Secondary","PRD also cites ₹2,015/sq ft/yr and 13.4% vacancy — not re-verified.",PCT),
 ("blr_vac","D11b","Bengaluru office vacancy (PRD figure, not re-verified)",0.134,"%","Knight Frank via Business Standard (per PRD)","https://www.business-standard.com/s/2gAABWm","n/a","2026-Q3","Secondary","Acquisition report: Bengaluru 9.2%, competitive REIT stock 7.1% (p.20, p.22).",PCT),
 ("blr_leas","D12","Bengaluru Q3 2026 gross leasing (PRD figure, not re-verified)",5.2,"msf","Cushman & Wakefield Bengaluru Marketbeat (per PRD)","https://www.cushmanwakefield.com/en/india/insights/bengaluru-marketbeat","Form-gated","2026-Q3","Secondary","GCC share 65%, ORR share 61% (per PRD).",CR1),
 ("emb_ev","D13","Peer: Embassy REIT Pinehurst office acquisition — EV",852,"₹ Cr","Embassy REIT NSE filing, 30 Jul 2026 (₹8,520 mn)","https://nsearchives.nseindia.com/corporate/EMBASSY_30072026170316_SEFiling-OutcomeofBMSigned.pdf","Notes","2026-03-02","Primary","292,500 sq ft; priced at 0.1% discount to average of two valuations. The 30-Jul filing's 'Manyata' item is a 0.6-acre land parcel, not an office deal.",CR),
 ("emb_sf","D13b","Peer: Pinehurst area",292500,"sq ft","Embassy REIT NSE filing, 30 Jul 2026","https://nsearchives.nseindia.com/corporate/EMBASSY_30072026170316_SEFiling-OutcomeofBMSigned.pdf","Notes","2026-03-02","Primary","",SF),
 ("gav_disc","D13c","Ecoworld price discount to GAV (as announced)",0.065,"%","Brookfield India REIT Q2 FY2026 press release",PR,"Transaction section","2025-11-05","Primary","",PCT),
]
REF = {}
r = 5
for key, i, lab, val, unit, src, url, page, date, typ, note, fmt in facts:
    vals = [i, lab, val, unit, src, url, page, date, typ, note]
    for j, v in enumerate(vals):
        c = fx.cell(r, 1 + j, v); c.font = BLACK; c.border = BOX
        c.alignment = Alignment(wrap_text=(j in (1, 4, 9)), vertical="top")
    fx.cell(r, 3).font = BLUE; fx.cell(r, 3).number_format = fmt
    if typ.startswith("Secondary"):
        fx.cell(r, 9).fill = PatternFill("solid", fgColor="FCE4D6")
    REF[key] = f"'1_Facts'!$C${r}"
    r += 1
last_fact = r - 1
r += 1
fx.cell(r, 2, "Derived: Year-1 other income (sum of D8a–D8d)").font = BOLD
fx.cell(r, 3, f"=SUM(C{[k for k,*_ in facts].index('oi_park')+5}:C{[k for k,*_ in facts].index('oi_tel')+5})").number_format = NUM2
fx.cell(r, 4, "₹ Cr"); REF["oi0"] = f"'1_Facts'!$C${r}"; r += 1
fx.cell(r, 2, "Derived: valuer-implied NOI margin at acquisition (D8f ÷ (completed area × occ × rent × 12 + other income))").font = BOLD
fx.cell(r, 2).alignment = Alignment(wrap_text=True)
fx.cell(r, 3, f"={REF['noi25']}/({REF['area_comp25']}*{REF['occ25']}*{REF['rent25']}*12/10^7+{REF['oi0']})").number_format = PCT
fx.cell(r, 4, "%"); fx.cell(r, 10, "Basis for the 9% opex assumption (1 − margin ≈ 9%)."); REF["noi_margin25"] = f"'1_Facts'!$C${r}"; r += 2
fx.cell(r, 2, "CHECK-SUM: blank or non-numeric inputs (must be 0)").font = BOLD
fx.cell(r, 3, f"=ROWS(C5:C{last_fact})-COUNT(C5:C{last_fact})").font = BOLD
fx.cell(r, 3).fill = YEL; FACT_CHECK = f"'1_Facts'!$C${r}"
for col, w in zip("ABCDEFGHIJ", [6, 44, 12, 14, 40, 30, 14, 11, 12, 50]):
    fx.column_dimensions[col].width = w
fx.freeze_panes = "C5"

# ---------------------------------------------------------------- 5_Sensitivity placeholders (override cells referenced by assumptions)
sx = wb.create_sheet("5_Sensitivity")
# override / input cells live on this sheet because Excel data tables need same-sheet input cells
OV = {}
ov_rows = [("sel", "Scenario switch (1 = Bear, 2 = Base, 3 = Bull)", 2, "0"),
           ("g", "Override: market-rent growth (leave blank)", None, PCT),
           ("occ", "Override: stabilised occupancy (leave blank)", None, PCT),
           ("d", "Override: downtime on expiry, months (leave blank)", None, "0"),
           ("cap", "Override: exit cap rate (leave blank)", None, PCT2),
           ("opex", "Override: opex % of revenue (leave blank)", None, PCT),
           ("shock", "Override: Year-2 expiry shock (leave blank)", None, PCT)]

# ---------------------------------------------------------------- 2_Assumptions
ax = wb.create_sheet("2_Assumptions", 1)
ax["A1"] = "2_Assumptions — every assumption with Base / Low / High and its basis"; ax["A1"].font = TITLE
ax["A2"] = ("Yellow = key assumption (blue text = typed by analyst; green = linked to 1_Facts). 'Live' feeds the model: "
            "it follows the scenario switch and any override on 5_Sensitivity. Everything labelled here is an ASSUMPTION.")
ax["A2"].font = Font(name=F, size=9, italic=True)
ax["A3"] = "Selected scenario:"; ax["A3"].font = BOLD
ax["C3"] = "='5_Sensitivity'!$C$5"; ax["C3"].font = GREEN
ax["D3"] = '=CHOOSE(C3,"Bear","Base","Bull")'; ax["D3"].font = BOLD
header(ax, 5, ["Assumption", "Unit", "Base", "Low", "High", "Bear", "Bull", "Live", "Basis"])
A = {}
# key, label, unit, base, low, high, bear, bull, override_key, fmt, basis
assumptions = [
 ("g","Market-rent growth p.a. (assumption)","% p.a.",0.04,0.0,0.07,0.0,0.07,"g",PCT,
  "PRD Section 8. Below valuer's 5% (p.49) and far below Knight Frank's +11.5% YoY spike (D11), which is treated as cyclical."),
 ("occ","Stabilised occupancy (assumption)","%",f"={REF['occ']}",0.88,0.97,0.88,0.97,"occ",PCT,
  "Base = committed occupancy 30 Sep 2026 (D3d). Bear 88% ≈ Bengaluru vacancy stress; Bull 97% ≈ valuer's 2.5% stabilised vacancy (p.46)."),
 ("d","Downtime on lease expiry (assumption)","months",6,3,9,9,3,"d","0",
  "Months of zero rent when a lease expires, then re-let at market. Valuer uses 1–4 months rent-free plus lease-up (p.46); 6 months is conservative."),
 ("cap","Exit cap rate (assumption)","%",f"={REF['cap']}",0.0725,0.0875,0.085,0.0725,"cap",PCT2,
  "Base = valuer's Sep-2026 cap rate (D5). Bear 8.50% re-prices for the post-hike G-sec; Bull 7.25% assumes rates fall back."),
 ("disc","Discount rate = hurdle (assumption)","%",f"={REF['disc']}","=C10-0.0025","=C10+0.005","=C10+0.005","=C10-0.0025",None,PCT2,
  "Base = valuer's Sep-2026 discount rate 11.50% (D6). Bear +50 bp, Bull −25 bp (PRD Section 8)."),
 ("opex","Non-recoverable opex (assumption)","% of revenue",0.09,0.05,0.12,"=C11","=C11","opex",PCT,
  "Valuer's acquisition NOI implies ~9% leakage (1_Facts derived row). PRD range 5–12%."),
 ("capex","Maintenance capex","% of revenue",f"={REF['capex']}",0.01,0.03,"=C12","=C12",None,PCT,"Valuer p.50 (D8j)."),
 ("esc","Escalation per step","%",f"={REF['esc']}",0.12,0.15,"=C13","=C13",None,PCT,"Valuer p.48 (D5b); PRD range 12–15%."),
 ("step","Years between escalations","years",3,3,3,"=C14","=C14",None,"0","Valuer p.48. Rent(t) = Rent₀ × (1+esc)^INT(t/3)."),
 ("wale","WALE","years",f"={REF['wale']}",f"={REF['wale25']}",7,"=C15","=C15",None,NUM2,"D4c; Low = acquisition WALE 5.6 yrs (p.43)."),
 ("mult","Expiry span = multiple × WALE (assumption)","x",2,2,2,"=C16","=C16",None,"0.0","No public rent roll: expiries spread evenly over 2 × WALE (≈12 yrs) — PRD Section 6 step 5."),
 ("shock","Year-2 expiry shock (assumption)","% of leased area",0,0,0.3,"=C17","=C17","shock",PCT,
  "0% in all scenarios; used to answer 'what if 30% expired in Year 2' (interview Q9). Note Honeywell (~0.6 msf) relocates within the campus by Mar-2028."),
 ("oig","Other-income growth","% p.a.",f"={REF['oig']}",0.03,0.07,"=C18","=C18",None,PCT,"Valuer p.49 (D8e)."),
 ("exitcost","Exit transaction cost","% of TV",f"={REF['exitcost']}",0.0025,0.01,"=C19","=C19",None,PCT2,"Valuer p.50 (D8k)."),
 ("rent","In-place rent at start (Year 1 base)","₹/sq ft/month",f"={REF['rent']}",f"={REF['rent25']}",f"={REF['rent_brochure']}","=C20","=C20",None,NUM2,"D4."),
 ("mr","Market rent at start (Year 1)","₹/sq ft/month",f"={REF['mr']}",105,120,"=C21","=C21",None,NUM2,"D5a. Grows at the market-rent growth rate from Year 2."),
 ("area","Operational leasable area","sq ft",f"={REF['area_op']}",f"={REF['area_comp25']}",f"={REF['area_op']}","=C22","=C22",None,SF,"D3."),
 ("price","Purchase price tested (EV)","₹ Cr",f"={REF['price']}",f"={REF['price']}-{REF['pm']}",f"={REF['price']}","=C23","=C23",None,CR,"D1. Low = EV less the CIOP platform value (real-estate-only price)."),
 ("crore","Units: ₹ per crore","₹",10**7,10**7,10**7,"=C24","=C24",None,"#,##0","Unit conversion."),
]
r = 6
for key, lab, unit, base, low, high, bear, bull, ovk, fmt, basis in assumptions:
    ax.cell(r, 1, lab); ax.cell(r, 2, unit)
    for j, v in enumerate([base, low, high, bear, bull]):
        c = ax.cell(r, 3 + j, v); c.number_format = fmt
        if isinstance(v, str) and "1_Facts" in v: c.font = GREEN
        elif isinstance(v, str): c.font = BLACK
        else: c.font = BLUE
    if key in ("g", "occ", "d", "cap", "disc"):
        live = f"CHOOSE($C$3,F{r},C{r},G{r})"
    else:
        live = f"C{r}"
    if ovk:
        A_ov = None
        live = f"IF('5_Sensitivity'!$C${[k for k,*_ in ov_rows].index(ovk)+5}=\"\",{live},'5_Sensitivity'!$C${[k for k,*_ in ov_rows].index(ovk)+5})"
    h = ax.cell(r, 8, "=" + live); h.number_format = fmt; h.font = BOLD
    if key in ("g", "occ", "d", "cap", "disc", "opex", "wale", "mr"):
        for cc in range(1, 9): ax.cell(r, cc).fill = YEL
    ax.cell(r, 9, basis).alignment = Alignment(wrap_text=True, vertical="top")
    for cc in range(1, 10): ax.cell(r, cc).border = BOX
    A[key] = f"'2_Assumptions'!$H${r}"
    r += 1
assert ax["A10"].value.startswith("Discount") and ax["A11"].value.startswith("Non-recoverable")
r += 1
ax.cell(r, 1, "CHECK-SUM: Low ≤ Base ≤ High violations + scenario Live mismatches (must be 0)").font = BOLD
ax.cell(r, 3, "=SUMPRODUCT((D6:D24>C6:C24)*1)+SUMPRODUCT((C6:C24>E6:E24)*1)"
              "+IF(AND('5_Sensitivity'!C6=\"\",'5_Sensitivity'!C7=\"\",'5_Sensitivity'!C8=\"\",'5_Sensitivity'!C9=\"\"),"
              "ABS(H6-CHOOSE(C3,F6,C6,G6))+ABS(H9-CHOOSE(C3,F9,C9,G9)),0)").fill = YEL
ax.cell(r, 3).font = BOLD; ASSUME_CHECK = f"'2_Assumptions'!$C${r}"
ax.cell(r + 1, 1, "Note: for Downtime, Exit cap and Opex a higher number is worse; Low/High are numeric low/high, not bad/good.").font = Font(name=F, size=9, italic=True)
for col, w in zip("ABCDEFGHI", [42, 16, 11, 11, 11, 11, 11, 11, 90]):
    ax.column_dimensions[col].width = w
ax.freeze_panes = "C6"

# ---------------------------------------------------------------- 3_CashFlow
cx = wb.create_sheet("3_CashFlow", 2)
cx["A1"] = "3_CashFlow — unlevered 10-year DCF, Years 0–11 (Year 11 used only for exit NOI)"; cx["A1"].font = TITLE
cx["A2"] = "₹ Cr unless stated. Year 1 ≈ Dec-2026 to Nov-2027. All cells are formulas referencing 2_Assumptions."
cx["A2"].font = Font(name=F, size=9, italic=True)
YC = {t: CL(3 + t) for t in range(0, 12)}   # year t -> column letter (C = year 0)
cx["A4"] = "Year"; cx["A4"].font = BOLD
for t in range(12):
    c = cx.cell(4, 3 + t, t); c.font = HDR; c.fill = NAVY; c.number_format = '"Y"0'
rows = {}
def put(row, label, unit, fn, fmt, t0=1, t1=11, bold=False):
    cx.cell(row, 1, label).font = BOLD if bold else BLACK
    cx.cell(row, 2, unit)
    for t in range(t0, t1 + 1):
        c = cx.cell(row, 3 + t, "=" + fn(t, YC[t])); c.number_format = fmt
        if bold: c.font = BOLD
cx.cell(6, 1, "Leased area = area × occupancy").font = BLACK; cx.cell(6, 2, "sq ft")
put(6, "Leased area = area × occupancy", "sq ft", lambda t, c: f"{A['area']}*{A['occ']}", SF)
put(7, "Lease expiry share (even over multiple × WALE; Year-2 shock)", "% of leased",
    lambda t, c: f"MAX(0,MIN(IF({c}$4=2,MAX(1/({A['mult']}*{A['wale']}),{A['shock']}),1/({A['mult']}*{A['wale']})),1-SUM($C$7:{YC[t-1]}7)))", PCT)
put(8, "Cumulative expired share", "%", lambda t, c: f"SUM($D$7:{c}7)", PCT)
put(9, "Unexpired (original lease) share", "%", lambda t, c: f"1-{c}8", PCT)
put(10, "In-place rent with escalation = Rent₀ × (1+esc)^INT(t/3)", "₹/sf/mo", lambda t, c: f"{A['rent']}*(1+{A['esc']})^INT({c}$4/{A['step']})", NUM2)
put(11, "Market rent = MR₀ × (1+g)^(t−1)", "₹/sf/mo", lambda t, c: f"{A['mr']}*(1+{A['g']})^({c}$4-1)", NUM2)
put(12, "Mark-to-market upside = (market − in-place) ÷ in-place", "%", lambda t, c: f"({c}11-{c}10)/{c}10", PCT)
cx.cell(13, 1, "Re-let cohorts: contribution to blended rent (cohort k expires at start of Year k, downtime, then market rent escalating every 3 yrs)").font = Font(name=F, size=9, italic=True, bold=True)
for k in range(1, 12):
    row = 13 + k
    cx.cell(row, 1, f"Cohort expiring in Year {k}"); cx.cell(row, 2, k).number_format = '"k="0'
    for t in range(1, 12):
        c = YC[t]
        f = (f"=IF({c}$4<$B{row},0,IF({c}$4=$B{row},INDEX($D$11:$N$11,$B{row})*(12-{A['d']})/12,"
             f"INDEX($D$11:$N$11,$B{row})*(1+{A['esc']})^INT(({c}$4-$B{row})/{A['step']})))*INDEX($D$7:$N$7,$B{row})")
        cx.cell(row, 3 + t, f).number_format = NUM2
put(25, "Blended effective rent", "₹/sf/mo", lambda t, c: f"{c}9*{c}10+SUM({c}14:{c}24)", NUM2, bold=True)
put(26, "Rental income = leased sf × blended rent × 12", "₹ Cr", lambda t, c: f"{c}6*{c}25*12/{A['crore']}", CR1)
put(27, "Other income (parking, CAM, signage, telecom), scaled to occupancy", "₹ Cr",
    lambda t, c: f"{REF['oi0']}*(1+{A['oig']})^({c}$4-1)*{A['occ']}/{REF['occ']}", CR1)
put(28, "Total revenue", "₹ Cr", lambda t, c: f"{c}26+{c}27", CR1, bold=True)
put(29, "Non-recoverable opex", "₹ Cr", lambda t, c: f"-{A['opex']}*{c}28", CR1)
put(30, "Net operating income (NOI)", "₹ Cr", lambda t, c: f"{c}28+{c}29", CR1, bold=True)
put(31, "Maintenance capex", "₹ Cr", lambda t, c: f"-{A['capex']}*{c}28", CR1)
put(32, "Cash flow before terminal value", "₹ Cr", lambda t, c: f"{c}30+{c}31", CR1)
cx.cell(33, 1, "Terminal value = NOI₁₁ ÷ exit cap × (1 − exit cost)"); cx.cell(33, 2, "₹ Cr")
cx["M33"] = f"=N30/{A['cap']}*(1-{A['exitcost']})"; cx["M33"].number_format = CR
cx.cell(34, 1, "Net unlevered cash flow").font = BOLD; cx.cell(34, 2, "₹ Cr")
cx["C34"] = f"=-{A['price']}"
for t in range(1, 11):
    c = YC[t]; cx[f"{c}34"] = f"={c}32+{c}33"
for t in range(0, 11):
    cx[f"{YC[t]}34"].number_format = CR; cx[f"{YC[t]}34"].font = BOLD; cx[f"{YC[t]}34"].fill = TEAL
cx.cell(35, 1, "Discount factor at hurdle");
for t in range(0, 11):
    cx[f"{YC[t]}35"] = f"=1/(1+{A['disc']})^{YC[t]}$4"; cx[f"{YC[t]}35"].number_format = "0.0000"
cx.cell(36, 1, "Present value"); cx.cell(36, 2, "₹ Cr")
for t in range(0, 11):
    cx[f"{YC[t]}36"] = f"={YC[t]}34*{YC[t]}35"; cx[f"{YC[t]}36"].number_format = CR
cx.cell(37, 1, "Net cash flow on real-estate-only price (EV − CIOP platform)"); cx.cell(37, 2, "₹ Cr")
cx["C37"] = f"=-({A['price']}-{REF['pm']})"; cx["C37"].number_format = CR
for t in range(1, 11):
    cx[f"{YC[t]}37"] = f"={YC[t]}34"; cx[f"{YC[t]}37"].number_format = CR
cx.cell(38, 1, "CHECK-SUM (must be 0): expired + unexpired = 100%; revenue = rent + other; NOI tie-out; cohorts ≤ market rent bound").font = BOLD
cx["C38"] = ("=ROUND(SUMPRODUCT(ABS(D8:N8+D9:N9-1))+SUMPRODUCT(ABS(D28:N28-D26:N26-D27:N27))"
             "+SUMPRODUCT(ABS(D30:N30-D28:N28-D29:N29))+SUMPRODUCT((D9:N9<-0.000001)*1),6)")
cx["C38"].fill = YEL; cx["C38"].font = BOLD; CF_CHECK = "'3_CashFlow'!$C$38"
cx.column_dimensions["A"].width = 62; cx.column_dimensions["B"].width = 11
for t in range(12): cx.column_dimensions[YC[t]].width = 10.5
cx.freeze_panes = "C5"

# ---------------------------------------------------------------- 4_Returns
rx = wb.create_sheet("4_Returns", 3)
rx["A1"] = "4_Returns — headline outputs (live)"; rx["A1"].font = TITLE
rx["A2"] = "Walk-away price = PV of Years 1–10 cash flows at the hurdle (the price at which IRR = hurdle; this is the closed-form answer to Goal Seek)."
rx["A2"].font = Font(name=F, size=9, italic=True)
header(rx, 4, ["Metric", "Value", "Unit", "Formula / note"])
CFR = "'3_CashFlow'!"
R = {}
ret = [
 ("scen","Scenario shown","='2_Assumptions'!$D$3","", "Switch on 5_Sensitivity!C5", None),
 ("price","Price tested (EV)",f"={A['price']}","₹ Cr","D1", CR),
 ("psf_tot","Price per sq ft — total campus (7.7 msf)",f"={A['price']}*{A['crore']}/{REF['area_total']}","₹/sq ft","Price ÷ 7.7 msf", CR),
 ("psf_op","Price per sq ft — operational area",f"={A['price']}*{A['crore']}/{A['area']}","₹/sq ft","Price ÷ 7,684,894 sq ft", CR),
 ("psf_diff","Difference (operational vs total)","=B8-B7","₹/sq ft","Small because 99.8% of the campus is operational", CR),
 ("price_re","Price for real estate only (EV − CIOP platform)",f"={A['price']}-{REF['pm']}","₹ Cr","EV vs real-estate reconciliation", CR),
 ("vs_mv","Price vs valuer market value 30 Sep 2025",f"={A['price']}/{REF['mv25']}-1","%","Negative = discount", PCT),
 ("gross1","Year-1 gross rent (hand check: area × occ × rent × 12)",f"={A['area']}*{A['occ']}*{A['rent']}*12/{A['crore']}","₹ Cr","Before downtime, other income, opex", CR1),
 ("gross_y","Gross rent yield on price","=B12/B6","%","", PCT2),
 ("noi1","Year-1 NOI (model)",f"={CFR}D30","₹ Cr","", CR1),
 ("ey","Entry yield = NOI₁ ÷ Price","=B14/B6","%","", PCT2),
 ("gsec","10Y G-sec (latest)",f"={REF['gsec']}","%","D10", PCT2),
 ("spread","Entry-yield spread over G-sec","=(B15-B16)*10000","bp","Negative = asset yields less than the sovereign today", "0;(0);0"),
 ("capspread","Valuer cap rate spread over G-sec",f"=({REF['cap']}-B16)*10000","bp","7.75% − G-sec", "0;(0);0"),
 ("gsec_move","Move in 10Y G-sec since price was set (Nov-2025)",f"=({REF['gsec']}-{REF['gsec25']})*10000","bp","", "0;(0);0"),
 ("irr","Unlevered IRR (10 years)",f"=IRR({CFR}C34:M34)","%","Excel: IRR(CF0:CF10)", PCT2),
 ("irr_re","Unlevered IRR on real-estate-only price",f"=IRR({CFR}C37:M37)","%","CF0 = −(EV − CIOP)", PCT2),
 ("hurdle","Hurdle / discount rate",f"={A['disc']}","%","Live discount rate", PCT2),
 ("gap","IRR minus hurdle","=(B20-B22)*10000","bp","", "0;(0);0"),
 ("npv","NPV at hurdle",f"=NPV(B22,{CFR}D34:M34)+{CFR}C34","₹ Cr","Excel: NPV(r, CF1:CF10) + CF0", CR),
 ("npv25","NPV at hurdle + 25 bp",f"=NPV(B22+0.0025,{CFR}D34:M34)+{CFR}C34","₹ Cr","", CR),
 ("npv50","NPV at hurdle + 50 bp",f"=NPV(B22+0.005,{CFR}D34:M34)+{CFR}C34","₹ Cr","", CR),
 ("pvtv","PV of terminal value",f"={CFR}M33/(1+B22)^10","₹ Cr","", CR),
 ("tvshare","Share of value from terminal value = PV(TV) ÷ (NPV + Price)","=B27/(B24+B6)","%","Flag if > 60%", PCT),
 ("walk","WALK-AWAY PRICE (IRR = hurdle)",f"=NPV(B22,{CFR}D34:M34)","₹ Cr","Max price that still earns the hurdle", CR),
 ("walk_disc","Walk-away vs price paid","=B29/B6-1","%","", PCT),
 ("walk25","Walk-away at hurdle + 25 bp",f"=NPV(B22+0.0025,{CFR}D34:M34)","₹ Cr","", CR),
 ("walk50","Walk-away at hurdle + 50 bp",f"=NPV(B22+0.005,{CFR}D34:M34)","₹ Cr","", CR),
 ("rate_h","Rate-adjusted hurdle = acquisition WACC + G-sec move",f"={REF['disc25']}+({REF['gsec']}-{REF['gsec25']})","%","Shows what the valuer's own 11.75% becomes after the rate rise", PCT2),
 ("walk_rate","Walk-away at rate-adjusted hurdle",f"=NPV(B33,{CFR}D34:M34)","₹ Cr","", CR),
 ("walk_psf","Walk-away price per operational sq ft",f"=B29*{A['crore']}/{A['area']}","₹/sq ft","", CR),
 ("be_occ","Breakeven occupancy for IRR = hurdle",f"={A['occ']}*B6/B29","%","PV is proportional to occupancy in this model, so solved exactly; > 100% = unreachable", PCT),
 ("be_ok","Breakeven occupancy achievable?",'=IF(B36<=1,"Yes","No — even 100% occupancy misses the hurdle")',"","", None),
 ("val_gap","Walk-away vs valuer market value 30 Sep 2026",f"=B29/{REF['mv26']}-1","%","Model vs valuer", PCT),
 ("moic","Equity multiple (sum of inflows ÷ price)",f"=SUM({CFR}D34:M34)/B6","x","", "0.00x"),
]
r = 5
for key, lab, f, unit, note, fmt in ret:
    rx.cell(r, 1, lab); c = rx.cell(r, 2, f); rx.cell(r, 3, unit); rx.cell(r, 4, note)
    if fmt: c.number_format = fmt
    c.font = BOLD if key in ("irr", "ey", "walk", "npv", "spread", "be_occ") else BLACK
    if key in ("irr", "walk", "ey", "spread"):
        for cc in range(1, 5): rx.cell(r, cc).fill = TEAL
    for cc in range(1, 5): rx.cell(r, cc).border = BOX
    R[key] = f"'4_Returns'!$B${r}"
    r += 1
# guard row-number assumptions used in formulas above
assert rx["A12"].value.startswith("Year-1 gross") and rx["A14"].value.startswith("Year-1 NOI") and rx["A20"].value.startswith("Unlevered IRR (")
assert rx["A22"].value.startswith("Hurdle") and rx["A24"].value.startswith("NPV at hurdle") and rx["A27"].value.startswith("PV of terminal")
assert rx["A29"].value.startswith("WALK") and rx["A33"].value.startswith("Rate-adjusted") and rx["A36"].value.startswith("Breakeven occ")
r += 1
rx.cell(r, 1, "CHECK-SUM (must be 0): NPV at walk-away price = 0; PV tie-out to 3_CashFlow; inputs/assumptions/cash-flow checks").font = BOLD
rx.cell(r, 2, f"=ROUND(ABS(B29-B6-B24)+ABS(SUM({CFR}D36:M36)-B29)+{FACT_CHECK}+{ASSUME_CHECK}+{CF_CHECK},4)")
rx.cell(r, 2).fill = YEL; rx.cell(r, 2).font = BOLD; RET_CHECK = f"'4_Returns'!$B${r}"
rx.column_dimensions["A"].width = 58; rx.column_dimensions["B"].width = 14; rx.column_dimensions["C"].width = 9; rx.column_dimensions["D"].width = 60

# ---------------------------------------------------------------- 5_Sensitivity
sx["A1"] = "5_Sensitivity — scenario switch, tornado and 3 sensitivity grids"; sx["A1"].font = TITLE
sx["A2"] = ("Grids 1–2, the scenario table and the tornado are Excel What-If Data Tables (Data ▸ What-If Analysis ▸ Data Table): live in Excel. "
            "Grid 3 uses direct formulas. Leave the override cells blank; Excel's data tables write into them.")
sx["A2"].font = Font(name=F, size=9, italic=True)
sx["A2"].alignment = Alignment(wrap_text=True); sx.merge_cells("A2:J2"); sx.row_dimensions[2].height = 28
sx["A4"] = "Input cells"; sx["A4"].font = BOLD
for i, (k, lab, v, fmt) in enumerate(ov_rows):
    rr = 5 + i
    sx.cell(rr, 1, lab); c = sx.cell(rr, 3, v); c.font = BLUE; c.number_format = fmt
    c.fill = YEL if k == "sel" else GREY; c.border = BOX
    OV[k] = f"$C${rr}"
DT = []  # list of (anchor_cell, range, kind, meta) for cache filling

# Scenario table (row-oriented 1D data table): inputs 1,2,3 across E14:G14, formulas in D15:D23
sr = 14
sx.cell(sr - 1, 1, "A. Scenario comparison (data table on the scenario switch)").font = BOLD
sx.cell(sr, 4, "Live").font = BOLD
for j, (lab, v) in enumerate([("Bear", 1), ("Base", 2), ("Bull", 3)]):
    c = sx.cell(sr, 5 + j, v); c.number_format = f'"{lab}"'; c.font = HDR; c.fill = NAVY
scen_out = [("Unlevered IRR", "irr", PCT2), ("Hurdle (discount rate)", "hurdle", PCT2), ("IRR − hurdle (bp)", "gap", "0;(0);0"),
            ("NPV at hurdle (₹ Cr)", "npv", CR), ("Walk-away price (₹ Cr)", "walk", CR), ("Entry yield", "ey", PCT2),
            ("Spread over G-sec (bp)", "spread", "0;(0);0"), ("TV share of value", "tvshare", PCT), ("Breakeven occupancy", "be_occ", PCT)]
for i, (lab, key, fmt) in enumerate(scen_out):
    rr = sr + 1 + i
    sx.cell(rr, 1, lab); c = sx.cell(rr, 4, f"={R[key]}"); c.number_format = fmt; c.font = GREEN
    for j in range(3):
        sx.cell(rr, 5 + j).number_format = fmt
    sx.cell(rr, 5 + 0).border = BOX
scen_ref = f"E{sr+1}:G{sr+len(scen_out)}"
DT.append(("scen", f"E{sr+1}", scen_ref, dict(dt2D=False, dtr=True, r1=OV["sel"].replace("$", ""))))
# drivers for scenario rows: (row, key)
SCEN_ROWS = [(sr + 1 + i, key) for i, (lab, key, fmt) in enumerate(scen_out)]

# Tornado: for each driver a row-oriented 1D table with Low/High inputs
tr0 = sr + len(scen_out) + 3
sx.cell(tr0 - 1, 1, "B. Tornado — IRR at the two ends of each assumption's range (others at Base). Case A = downside end; last row is the interview-Q9 stress test").font = BOLD
torn = [("Market-rent growth", "g", 0.0, 0.07, PCT), ("Stabilised occupancy", "occ", 0.88, 0.97, PCT),
        ("Downtime (months)", "d", 9, 3, "0"), ("Exit cap rate", "cap", 0.0875, 0.0725, PCT2),
        ("Opex % of revenue", "opex", 0.12, 0.05, PCT), ("Q9 stress: 30% of leases expire in Year 2 (vs 0%)", "shock", 0.30, 0.0, PCT)]
sx.cell(tr0, 1, "Driver").font = BOLD; sx.cell(tr0, 4, "Base IRR").font = BOLD
sx.cell(tr0, 5, "Case A input / IRR").font = BOLD; sx.cell(tr0, 6, "Case B input / IRR").font = BOLD; sx.cell(tr0, 7, "Swing (bp)").font = BOLD
TORN_ROWS = []
rr = tr0 + 1
for lab, key, bad, good, fmt in torn:
    sx.cell(rr, 1, lab + " — input")
    for j, v in enumerate([bad, good]):
        c = sx.cell(rr, 5 + j, v); c.font = BLUE; c.number_format = fmt
    sx.cell(rr + 1, 1, lab + " — IRR")
    c = sx.cell(rr + 1, 4, f"={R['irr']}"); c.number_format = PCT2; c.font = GREEN
    for j in range(2): sx.cell(rr + 1, 5 + j).number_format = PCT2
    g = sx.cell(rr + 1, 7, f"=ABS(F{rr+1}-E{rr+1})*10000"); g.number_format = "0"
    DT.append(("torn", f"E{rr+1}", f"E{rr+1}:F{rr+1}", dict(dt2D=False, dtr=True, r1=OV[key].replace("$", ""))))
    TORN_ROWS.append((rr + 1, key, bad, good))
    rr += 2

# Grid 1: exit cap (rows) x market-rent growth (cols) -> IRR
g1 = rr + 2
sx.cell(g1 - 1, 1, "Grid 1 — Unlevered IRR: exit cap rate (rows) × market-rent growth p.a. (columns)").font = BOLD
caps = [0.07, 0.0725, 0.075, 0.0775, 0.08, 0.0825, 0.085, 0.0875]
gs = [0.0, 0.02, 0.03, 0.04, 0.05, 0.06, 0.07]
c = sx.cell(g1, 3, f"={R['irr']}"); c.number_format = PCT2; c.font = GREEN
for j, v in enumerate(gs):
    c = sx.cell(g1, 4 + j, v); c.number_format = PCT; c.font = HDR; c.fill = NAVY
for i, v in enumerate(caps):
    c = sx.cell(g1 + 1 + i, 3, v); c.number_format = PCT2; c.font = HDR; c.fill = NAVY
    for j in range(len(gs)): sx.cell(g1 + 1 + i, 4 + j).number_format = PCT2
G1 = (g1, caps, gs)
rng1 = f"D{g1+1}:{CL(3+len(gs))}{g1+len(caps)}"
DT.append(("g1", f"D{g1+1}", rng1, dict(dt2D=True, dtr=True, r1=OV["g"].replace("$", ""), r2=OV["cap"].replace("$", ""))))

# Grid 2: occupancy (rows) x downtime (cols) -> IRR
g2 = g1 + len(caps) + 3
sx.cell(g2 - 1, 1, "Grid 2 — Unlevered IRR: stabilised occupancy (rows) × downtime on expiry, months (columns)").font = BOLD
occs = [0.85, 0.88, 0.91, 0.946, 0.97, 1.0]
ds = [0, 3, 6, 9, 12]
c = sx.cell(g2, 3, f"={R['irr']}"); c.number_format = PCT2; c.font = GREEN
for j, v in enumerate(ds):
    c = sx.cell(g2, 4 + j, v); c.number_format = '0" mo"'; c.font = HDR; c.fill = NAVY
for i, v in enumerate(occs):
    c = sx.cell(g2 + 1 + i, 3, v); c.number_format = PCT; c.font = HDR; c.fill = NAVY
    for j in range(len(ds)): sx.cell(g2 + 1 + i, 4 + j).number_format = PCT2
G2 = (g2, occs, ds)
rng2 = f"D{g2+1}:{CL(3+len(ds))}{g2+len(occs)}"
DT.append(("g2", f"D{g2+1}", rng2, dict(dt2D=True, dtr=True, r1=OV["d"].replace("$", ""), r2=OV["occ"].replace("$", ""))))

# Grid 3: discount rate (rows) x price (cols) -> NPV  (direct formulas)
g3 = g2 + len(occs) + 3
sx.cell(g3 - 1, 1, "Grid 3 — NPV (₹ Cr): discount rate (rows) × purchase price ₹ Cr (columns); last column = walk-away price at that rate").font = BOLD
rates = [0.105, 0.11, 0.115, 0.12, 0.125, 0.13]
prices = [10000, 11000, 12000, 12636, 13125, 14000]
sx.cell(g3, 3, "r \\ price").font = BOLD
for j, v in enumerate(prices):
    c = sx.cell(g3, 4 + j, v); c.number_format = CR; c.font = HDR; c.fill = NAVY
sx.cell(g3, 4 + len(prices), "Walk-away").font = HDR; sx.cell(g3, 4 + len(prices)).fill = NAVY
for i, v in enumerate(rates):
    row = g3 + 1 + i
    c = sx.cell(row, 3, v); c.number_format = PCT2; c.font = HDR; c.fill = NAVY
    for j in range(len(prices)):
        col = CL(4 + j)
        cc = sx.cell(row, 4 + j, f"=NPV($C{row},'3_CashFlow'!$D$34:$M$34)-{col}${g3}"); cc.number_format = CR
    w = sx.cell(row, 4 + len(prices), f"=NPV($C{row},'3_CashFlow'!$D$34:$M$34)"); w.number_format = CR; w.font = BOLD
rng3 = f"D{g3+1}:{CL(3+len(prices))}{g3+len(rates)}"
G3 = (g3, rates, prices)

for rg in (rng1, rng2):
    sx.conditional_formatting.add(rg, ColorScaleRule(start_type="num", start_value=0.06, start_color="F8696B",
                                                    mid_type="num", mid_value=0.115, mid_color="FFEB84",
                                                    end_type="num", end_value=0.14, end_color="63BE7B"))
sx.conditional_formatting.add(rng3, ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0,
                                                   mid_color="FFFFFF", end_type="max", end_color="63BE7B"))
hl = g3 + len(rates) + 2
sx.cell(hl, 1, "Colour key (Grids 1–2): red < hurdle 11.50% < green. Base case = 7.75% cap / 4% growth; 94.6% occupancy / 6 months.").font = Font(name=F, size=9, italic=True)
sx.cell(hl + 2, 1, "CHECK-SUM (must be 0): Grid 3 at base hurdle & EV equals 4_Returns NPV; overrides blank; overall model check").font = BOLD
base_rate_row = g3 + 1 + rates.index(0.115); base_price_col = CL(4 + prices.index(13125))
c = sx.cell(hl + 2, 3, f"=ROUND(ABS({base_price_col}{base_rate_row}-{R['npv']})*(ABS({R['hurdle']}-0.115)<1E-9)+COUNTA(C6:C11)+{RET_CHECK},4)")
c.fill = YEL; c.font = BOLD
sx.column_dimensions["A"].width = 44; sx.column_dimensions["B"].width = 2; sx.column_dimensions["C"].width = 12
for j in range(4, 12): sx.column_dimensions[CL(j)].width = 11.5

# ---- cached values for data tables, from the independent replica (Excel recomputes these on open)
sys.path.insert(0, "/home/claude/work")
from model_core import run as _run
CACHE = {}
def _setv(coord, v):
    CACHE[coord] = v
    sx[coord] = v
KEYMAP = {"irr": "irr", "hurdle": "disc", "npv": "npv", "walk": "walk", "ey": "ey", "tvshare": "tvshare", "be_occ": "be_occ"}
for j, sc in enumerate((1, 2, 3)):
    o = _run(sc)
    for row, key in SCEN_ROWS:
        if key == "gap": v = (o["irr"] - o["disc"]) * 10000
        elif key == "spread": v = (o["ey"] - 0.0728) * 10000
        else: v = o[KEYMAP[key]]
        _setv(f"{CL(5+j)}{row}", v)
for row, key, bad, good in TORN_ROWS:
    for j, v in enumerate((bad, good)):
        _setv(f"{CL(5+j)}{row}", _run(2, **{key: v})["irr"])
for i, cp in enumerate(caps):
    for j, gg in enumerate(gs):
        _setv(f"{CL(4+j)}{g1+1+i}", _run(2, cap=cp, g=gg)["irr"])
for i, oc in enumerate(occs):
    for j, dd in enumerate(ds):
        _setv(f"{CL(4+j)}{g2+1+i}", _run(2, occ=oc, d=dd)["irr"])
# data-table formulas (anchors)
for kind, anchor, ref, meta in DT:
    sx[anchor] = DataTableFormula(ref=ref, **{k: v for k, v in meta.items()})

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    for row in ws.iter_rows():
        for c in row:
            if c.font and c.font.name != F:
                c.font = Font(name=F, size=10, bold=c.font.bold, italic=c.font.italic, color=c.font.color)
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
import json
json.dump(dict(CACHE=CACHE, DT=DT, SCEN_ROWS=SCEN_ROWS, TORN=TORN_ROWS, G1=G1, G2=G2, G3=G3), open("/home/claude/work/layout.json", "w"))
print("saved", OUT)

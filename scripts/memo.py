import json
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, KeepTogether, PageBreak)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

pdfmetrics.registerFont(TTFont("DV", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"))
pdfmetrics.registerFont(TTFont("DVB", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"))
pdfmetrics.registerFont(TTFont("DVI", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf"))
from reportlab.lib.fonts import addMapping
addMapping("DV", 0, 0, "DV"); addMapping("DV", 1, 0, "DVB"); addMapping("DV", 0, 1, "DVI"); addMapping("DV", 1, 1, "DVB")
N = json.load(open("/home/claude/work/numbers.json"))
NAVY = colors.HexColor("#1F3864"); TEAL = colors.HexColor("#138D90"); LG = colors.HexColor("#F2F2F2"); RED = colors.HexColor("#B03A2E")
pct = lambda v, d=2: f"{v*100:.{d}f}%"
cr = lambda v: f"₹{v:,.0f} Cr" if v >= 0 else f"−₹{-v:,.0f} Cr"
bp = lambda v: f"{v:+.0f} bp"

body = ParagraphStyle("b", fontName="DV", fontSize=8.6, leading=11.2, spaceAfter=3)
small = ParagraphStyle("s", parent=body, fontSize=7.2, leading=9)
h1 = ParagraphStyle("h1", fontName="DVB", fontSize=13.5, leading=16.5, textColor=NAVY, spaceAfter=2)
h2 = ParagraphStyle("h2", fontName="DVB", fontSize=9.6, leading=12, textColor=NAVY, spaceBefore=5, spaceAfter=2)
cell = ParagraphStyle("c", parent=body, fontSize=7.8, leading=9.6, spaceAfter=0)
cellb = ParagraphStyle("cb", parent=cell, fontName="DVB")
wh = ParagraphStyle("w", parent=cellb, textColor=colors.white)

def tbl(data, widths, head=True, zebra=True):
    rows = [[Paragraph(str(c), wh if (head and i == 0) else (cellb if j == 0 else cell)) for j, c in enumerate(r)] for i, r in enumerate(data)]
    t = Table(rows, colWidths=widths)
    st = [("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#BFBFBF")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("TOPPADDING", (0, 0), (-1, -1), 1.6), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.6)]
    if head: st.append(("BACKGROUND", (0, 0), (-1, 0), NAVY))
    if zebra:
        for i in range(1 if head else 0, len(data), 2): st.append(("BACKGROUND", (0, i), (-1, i), LG))
    t.setStyle(TableStyle(st)); return t

S = N["scen_tbl"]
def foot(c, d):
    c.saveState(); c.setFont("DV", 6.8); c.setFillColor(colors.grey)
    c.drawString(15*mm, 9*mm, "Ecoworld re-underwrite · IC memo · Manjunatha P · Data as of 26 Nov 2026 · Public sources only · Not investment advice")
    c.drawRightString(195*mm, 9*mm, f"Page {d.page} of 2"); c.restoreState()

doc = SimpleDocTemplate("/home/claude/work/out/Ecoworld_IC_Memo.pdf", pagesize=A4, leftMargin=15*mm, rightMargin=15*mm, topMargin=12*mm, bottomMargin=14*mm,
                        title="Ecoworld IC Memo", author="Manjunatha P")
E = []
E.append(Paragraph("Investment Committee Memo — Ecoworld, Outer Ring Road, Bengaluru", h1))
E.append(Paragraph("Re-underwrite of Brookfield India REIT's ₹13,125 Cr acquisition at post-hike rates · Prepared by Manjunatha P · 28 Nov 2026", small))
E.append(Spacer(1, 4))
rec = Table([[Paragraph(f"<b>RECOMMENDATION: DO NOT APPROVE at ₹13,125 Cr. APPROVE WITH CONDITIONS at or below a walk-away price of "
                        f"₹{N['walk']:,.0f} Cr</b> (₹{N['walk_psf']:,.0f}/sq ft; {abs(N['walk_disc'])*100:.1f}% below the price paid).", ParagraphStyle('r', parent=body, textColor=colors.white, fontSize=9.4, leading=12)),],
             [Paragraph(f"Base-case unlevered IRR is <b>{pct(N['irr'])}</b> against an <b>{pct(N['hurdle'])}</b> hurdle (the valuer's own discount rate) — a {abs(N['gap']):.0f} bp shortfall. "
                        f"Year-1 entry yield of <b>{pct(N['ey'])}</b> is {abs(N['spread']):.0f} bp <i>below</i> the 10-year G-sec ({pct(N['gsec'])}). "
                        f"If the hurdle moves with the {N['gsec_move']:.0f} bp rise in G-sec yields since pricing, the walk-away falls to <b>₹{N['walk_rate']:,.0f} Cr</b>. "
                        f"Conditions: (1) price ≤ walk-away; (2) independent-director sign-off on the related-party terms; (3) rent-roll diligence confirming re-leasing at ≥ ₹115/sq ft.",
                        ParagraphStyle('r2', parent=body, textColor=colors.white, fontSize=8.4, leading=11))]], colWidths=[180*mm])
rec.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), NAVY), ("LEFTPADDING", (0, 0), (-1, -1), 7), ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                         ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
E.append(rec)

E.append(Paragraph("1. Deal snapshot", h2))
snap = [["Item", "Value", "Item", "Value"],
        ["Price (EV, 100%, incl. CIOP platform)", "₹13,125 Cr", "Committed occupancy (30 Sep 2026)", "94.6%"],
        ["Real-estate-only price (EV − ₹488.7 Cr CIOP)", cr(N['price_re']), "In-place rent (office, excl. parking)", "₹103.7 /sq ft/month"],
        ["Campus / operational area", "48 acres; 7.7 msf / 7,684,894 sq ft", "Achievable market rent (valuer)", "₹115 /sq ft/month (+10.9%)"],
        ["₹/sq ft: total 7.7 msf | operational", f"₹{N['psf_tot']:,.0f} | ₹{N['psf_op']:,.0f}", "WALE | escalation", "6.4 yrs | 15% every 3 yrs"],
        ["Price vs valuer value 30 Sep 2025", f"{N['vs_mv']*100:.1f}% (₹14,003 Cr)", "Valuer cap / discount rate (Sep-26)", "7.75% / 11.50%"],
        ["Seller", "Brookfield affiliate (related party)", "Valuer value 30 Sep 2026", "₹15,327 Cr"]]
E.append(tbl(snap, [52*mm, 40*mm, 50*mm, 38*mm]))

E.append(Paragraph("2. Returns — Bear / Base / Bull (unlevered, 10-year hold, all drivers are labelled assumptions)", h2))
rr = [["Metric", "Bear", "Base", "Bull"],
      ["Assumptions: rent growth · occupancy · downtime · exit cap · discount", "0% · 88% · 9 mo · 8.50% · 12.00%", "4% · 94.6% · 6 mo · 7.75% · 11.50%", "7% · 97% · 3 mo · 7.25% · 11.25%"],
      ["Entry yield (NOI₁ ÷ price)"] + [pct(S[n][5]) for n in ("Bear", "Base", "Bull")],
      ["Spread over 10Y G-sec (7.28%)"] + [f"{S[n][6]:.0f} bp" for n in ("Bear", "Base", "Bull")],
      ["Unlevered IRR"] + [pct(S[n][0]) for n in ("Bear", "Base", "Bull")],
      ["IRR − hurdle"] + [f"{S[n][2]:+.0f} bp" for n in ("Bear", "Base", "Bull")],
      ["NPV at scenario hurdle"] + [cr(S[n][3]) for n in ("Bear", "Base", "Bull")],
      ["Walk-away price (IRR = hurdle)"] + [cr(S[n][4]) for n in ("Bear", "Base", "Bull")],
      ["Share of value from terminal value"] + [pct(S[n][7], 1) for n in ("Bear", "Base", "Bull")]]
E.append(tbl(rr, [64*mm, 38.6*mm, 38.6*mm, 38.6*mm]))
E.append(Paragraph(f"Base NPV at hurdle +25 bp: {cr(N['npv25'])}; +50 bp: {cr(N['npv50'])}. IRR on the real-estate-only price: {pct(N['irr_re'])}. "
                   f"Breakeven occupancy for the hurdle: {pct(N['be_occ'],1)} — unreachable. Terminal value is {pct(N['tvshare'],1)} of base value (below the 60% red flag).", small))

E.append(Paragraph("3. The one assumption that decides this: market-rent growth", h2))
E.append(Paragraph(f"Market-rent growth has the widest IRR swing ({N['torn'][0][5]:.0f} bp between 0% and 7%), ahead of exit cap ({N['torn'][3][5]:.0f} bp) and occupancy ({N['torn'][1][5]:.0f} bp). "
                   f"To reach the {pct(N['hurdle'])} hurdle at ₹13,125 Cr, ORR market rents would have to compound at <b>{N['flip_g']*100:.1f}% a year for ten years</b> "
                   f"(valuer: 5%; Bengaluru 2015–2025 CAGR: 4.4%), or the exit cap would have to fall to <b>{N['flip_cap']*100:.2f}%</b> — below today's G-sec. "
                   "Knight Frank's +11.5% YoY prime-rent print for Q3 2026 is the bull argument, but one year of tight supply is not a ten-year trend.", body))
E.append(Image("/home/claude/work/charts/c4_heatmap.png", width=128*mm, height=128*mm*3.9/7.5))

E.append(Paragraph("4. Key risks and mitigants", h2))
risk = [["Risk", "Why it matters", "Mitigant / condition"],
        ["Rate path", f"Repo raised to 5.50% (7 Oct 2026, 'calibrated tightening'); 10Y G-sec +{N['gsec_move']:.0f} bp since pricing; cap-rate spread only +{N['capspread']:.0f} bp.", f"Price to a rate-adjusted hurdle; walk-away ₹{N['walk_rate']:,.0f}–{N['walk']:,.0f} Cr."],
        ["ORR supply", "New ORR/peripheral supply can cap rent growth; rent growth is the #1 driver.", "Base uses 4% (below valuer 5%); require re-leasing evidence."],
        ["Related-party structure", "Seller is a Brookfield affiliate; price set by sponsor-linked process.", "Two independent valuations, unitholder vote, independent-director review."],
        ["Expiry concentration", "~38% of occupied area expired/expiring 2025–28 (p.43); Honeywell ~0.6 msf moving within campus by Mar-2028.", f"Positive mark-to-market (+10.9%) means rollover can add value: 30% Year-2 expiry → IRR {pct(N['q9'])}."],
        ["Terminal value", f"{pct(N['tvshare'],1)} of value is the exit; each 25 bp on the exit cap moves IRR by ≈ {N['cap25']*1e4:.0f} bp.", "Exit cap held at valuer 7.75%; 8.50% in Bear."]]
E.append(tbl(risk, [30*mm, 80*mm, 70*mm]))

E.append(Paragraph("5. Why my value is below the valuer's", h2))
E.append(Paragraph(f"My base walk-away ({cr(N['walk'])}) is {abs(N['val_gap'])*100:.0f}% below the valuer's ₹15,327 Cr. Moving my inputs to valuer-like settings "
                   f"(5% rent growth, 8% opex, 3-month downtime) lifts it only to {cr(N['valuer_like_walk'])}. The rest of the gap most likely comes from the lease-by-lease "
                   "rent roll (faster reversion to market) that is not public. Also note the valuer's discount rate fell 25 bp (11.75% → 11.50%) over a year in which "
                   f"the G-sec rose {N['gsec_move']:.0f} bp — the implied risk premium compressed by ~100 bp.", body))

E.append(Paragraph("6. Limitations", h2))
E.append(Paragraph("No public rent roll: expiries are spread evenly over 2 × WALE. Opex is estimated (9% of revenue, calibrated to the valuer's acquisition NOI). "
                   "Returns are unlevered and pre-tax; transaction costs on entry ignored; future-development tower (79,634 sq ft) and CIOP fee income not modelled. "
                   "All Sep-2026 asset inputs are checked against the primary valuation report (half-yearly report pp. 356–359); market data (G-sec, broker reports) are secondary. Not investment advice.", body))
E.append(Paragraph("7. Sources", h2))
src = [("Brookfield India REIT Q2 FY2026 press release", "https://brookfieldindiareit.in/files/results/Press-Release-Q2-2026.pdf"),
       ("Ecoworld valuation report, 30 Sep 2025 (pp. 3, 37, 43, 48–60)", "https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf"),
       ("Half-Yearly Report 2026-27, Summary Valuation Report 30 Sep 2026 (pp. 315, 356–359)", "https://files.brookfieldindiareit.in/Intimation_of_Half_Year_Report_1_44da58cff2.pdf"),
       ("Q2 FY27 Investor Update (WALE, p.12)", "https://files.brookfieldindiareit.in/Earnings_Presentation_6749851393.pdf"),
       ("RBI MPC resolution, Oct 2026", "https://rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=63839"),
       ("India 10Y G-sec, TradingEconomics (secondary)", "https://tradingeconomics.com/india/government-bond-yield/news/601020"),
       ("India 10Y G-sec Nov 2025, OECD via FRED", "https://fred.stlouisfed.org/series/INDIRLTLT01STM"),
       ("Knight Frank APAC Office Q3 2026 via Business Standard", "https://www.business-standard.com/s/2gAABWm"),
       ("Embassy REIT NSE filing, 30 Jul 2026 (Pinehurst peer deal)", "https://nsearchives.nseindia.com/corporate/EMBASSY_30072026170316_SEFiling-OutcomeofBMSigned.pdf")]
for t, u in src:
    E.append(Paragraph(f'• {t}: <link href="{u}" color="blue">{u}</link>', small))
doc.build(E, onFirstPage=foot, onLaterPages=foot)
print("memo ok")

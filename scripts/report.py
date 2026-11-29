import json, sys
sys.path.insert(0, "/home/claude/work")
from memo import body, small, h1, h2, tbl, cr, pct, N, NAVY, foot as _f  # reuse fonts/styles (memo builds once on import; harmless)
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, PageBreak, KeepTogether
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors

b = ParagraphStyle("rb", parent=body, fontSize=10.6, leading=15.5, spaceAfter=6)
h = ParagraphStyle("rh", parent=h2, fontSize=13, leading=16, spaceBefore=10, spaceAfter=4)
term = ParagraphStyle("t", parent=b, backColor=colors.HexColor("#EAF4F4"), borderPadding=5, leftIndent=4, rightIndent=4, spaceBefore=4, spaceAfter=8)
S = N["scen_tbl"]
def foot(c, d):
    c.saveState(); c.setFont("DV", 7); c.setFillColor(colors.grey)
    c.drawString(18*mm, 10*mm, "Ecoworld re-underwrite — simple report · Manjunatha P · Public data as of 26 Nov 2026 · Not investment advice")
    c.drawRightString(192*mm, 10*mm, f"Page {d.page}"); c.restoreState()
doc = SimpleDocTemplate("/home/claude/work/out/Ecoworld_Report_Simple.pdf", pagesize=A4, leftMargin=18*mm, rightMargin=18*mm, topMargin=16*mm, bottomMargin=18*mm,
                        title="Ecoworld — simple report", author="Manjunatha P")
E = [Paragraph("Was ₹13,125 crore the right price for Ecoworld after interest rates went up?", ParagraphStyle("T", parent=h1, fontSize=17, leading=21)),
     Paragraph("A plain-English report on my re-underwrite of one Bengaluru office campus · Manjunatha P · 28 November 2026", small), Spacer(1, 6)]

E.append(Paragraph("1. The question", h))
E.append(Paragraph("In November 2025, Brookfield India REIT agreed to buy Ecoworld, a large office campus in Bengaluru, for ₹13,125 crore. "
    "The price was set when interest rates were falling. Since then, the Reserve Bank of India has raised rates and government bond yields have gone up. "
    f"I asked a simple question: <b>using only public information, would I approve this price today — and if not, what is the most I would pay?</b> "
    f"My answer: <b>not at ₹13,125 crore. The most I would pay is about ₹{N['walk']:,.0f} crore.</b>", b))

E.append(Paragraph("2. The asset and the deal", h))
E.append(Paragraph("Ecoworld sits on 48 acres on the Outer Ring Road, Bengaluru's busiest office corridor. It has about 7.7 million square feet of offices in 15 towers, "
    "rented to large companies such as Honeywell, Morgan Stanley, Shell and Deloitte. On 30 September 2026, 94.6% of the space was let. "
    "Tenants paid an average of ₹103.7 per square foot per month; the valuer thinks new tenants would pay ₹115.", b))
E.append(tbl([["Fact", "Value"], ["Price paid", "₹13,125 crore (includes the business that manages the campus)"],
              ["Price per square foot", f"₹{N['psf_tot']:,.0f} on the full 7.7 million sq ft"],
              ["Space let", "94.6%"], ["Average rent today / market rent", "₹103.7 / ₹115 per sq ft per month"],
              ["Average time left on leases", "6.4 years"], ["Who sold it", "Another Brookfield company (a 'related party')"]], [55*mm, 119*mm]))
E.append(Paragraph("<b>Cap rate</b> — the yearly profit of a building divided by its value. A 7.75% cap rate means a building worth ₹100 earns ₹7.75 a year.", term))

E.append(Paragraph("3. What changed: interest rates", h))
E.append(Paragraph(f"On 7 October 2026 the RBI raised its main rate (the repo rate) by 0.25% to 5.50%. The 10-year government bond yield — what the safest borrower, the "
    f"Government of India, pays — rose to about {pct(N['gsec'])}, roughly {N['gsec_move']:.0f} basis points (0.74%) higher than when the price was set. "
    "When safe bonds pay more, investors expect more from riskier assets like office buildings. So the same building is worth less.", b))
E.append(Image("/home/claude/work/charts/c1_rates.png", width=165*mm, height=165*mm*3.6/7.5))

E.append(Paragraph("4. How I tested the price — five steps", h))
for i, t in enumerate([
    "<b>Collected the facts</b> from public filings: the REIT's press release, the valuation reports and the RBI. Every number has a source and a date.",
    "<b>Worked out this year's profit (NOI).</b> Space let × rent × 12 months, plus parking income, minus running costs.",
    "<b>Projected ten years.</b> Rents rise 15% every three years under the leases. When a lease ends, the space sits empty for six months, then is re-let at market rent.",
    "<b>Valued the end point.</b> I assumed the campus is sold in Year 10 at a 7.75% cap rate — the valuer's own figure.",
    "<b>Compared the return with a hurdle.</b> I used the valuer's own 11.50% discount rate, then tested Bear and Bull cases and many combinations."], 1):
    E.append(Paragraph(f"{i}. {t}", b))
E.append(Paragraph("<b>NOI (net operating income)</b> — rent and other income minus the costs the owner pays. <b>IRR (internal rate of return)</b> — the yearly return you earn on the price "
                   "over the whole holding period, counting the sale at the end. <b>Walk-away price</b> — the highest price at which the IRR still meets the hurdle.", term))
E.append(KeepTogether([Paragraph("How this year's rent turns into profit:", b),
          Image("/home/claude/work/charts/c2_waterfall.png", width=160*mm, height=160*mm*3.6/7.5)]))
E.append(Paragraph("And how profit grows over ten years, with the sale value at the end:", b))
E.append(Image("/home/claude/work/charts/c3_cashflow.png", width=160*mm, height=160*mm*3.6/7.5))

E.append(PageBreak()); E.append(Paragraph("5. What I found", h))
E.append(Paragraph(f"In the first year the campus earns about ₹{N['noi1']:,.0f} crore of NOI — a {pct(N['ey'])} yield on the price. That is <b>below</b> what the government bond pays ({pct(N['gsec'])}). "
    f"Over ten years, with rents growing, the return is <b>{pct(N['irr'])} a year</b>, short of the {pct(N['hurdle'])} hurdle. "
    f"Even if every square foot were let, the return would still fall short. Only the most optimistic case (Bull) clears its hurdle.", b))
E.append(tbl([["", "Bad case (Bear)", "Middle case (Base)", "Good case (Bull)"],
              ["Yearly return (IRR)"] + [pct(S[n][0]) for n in ("Bear", "Base", "Bull")],
              ["Hurdle"] + [pct(S[n][1]) for n in ("Bear", "Base", "Bull")],
              ["Most I would pay"] + [cr(S[n][4]) for n in ("Bear", "Base", "Bull")],
              ["Clears the hurdle?", "No", "No", f"Yes, by {S['Bull'][2]/100:.2f}%"]], [44*mm, 43*mm, 43*mm, 44*mm]))
E.append(Spacer(1, 4))
E.append(Image("/home/claude/work/charts/c5_scenarios.png", width=160*mm, height=160*mm*3.4/7.5))
E.append(Paragraph(f"The assumption that matters most is <b>how fast market rents grow</b>. To justify ₹13,125 crore, Outer Ring Road rents would have to grow about "
    f"{N['flip_g']*100:.1f}% every year for ten years. The valuer assumes 5%, and Bengaluru's long-run average from 2015 to 2025 was 4.4%.", b))

E.append(Paragraph("6. My recommendation", h))
E.append(Paragraph(f"<b>I would not approve the deal at ₹13,125 crore.</b> I would approve it at or below <b>₹{N['walk']:,.0f} crore</b> — about 13% less — on three conditions: "
    "independent directors check the related-party terms; due diligence confirms new leases at ₹115 or more; and the price reflects today's higher rates. "
    f"If the hurdle rises in line with bond yields (to {pct(N['rate_h'])}), my walk-away price falls to about ₹{N['walk_rate']:,.0f} crore.", b))

E.append(Paragraph("7. What I could not know", h))
for t in ["The full list of tenants and when each lease ends is not public, so I spread lease expiries evenly over about 12 years.",
          "Running costs are an estimate (9% of income), based on the valuer's own numbers.",
          "The asset figures are checked against Brookfield's own September 2026 valuation report; bond-yield and broker market figures come from news and research summaries.",
          f"My value is about {abs(N['val_gap'])*100:.0f}% below the valuer's ₹15,327 crore. The valuer has the detailed rent roll; I do not.",
          "The returns ignore borrowing, taxes and deal costs. This is a learning exercise, not investment advice."]:
    E.append(Paragraph("• " + t, b))

E.append(Paragraph("8. Sources", h))
for t, u in [("Brookfield India REIT, Q2 FY2026 press release", "https://brookfieldindiareit.in/files/results/Press-Release-Q2-2026.pdf"),
             ("Ecoworld valuation report, 30 Sep 2025", "https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf"),
             ("Brookfield India REIT Half-Yearly Report 2026-27 (valuation, pp. 356–359)", "https://files.brookfieldindiareit.in/Intimation_of_Half_Year_Report_1_44da58cff2.pdf"),
             ("RBI Monetary Policy Committee resolution, October 2026", "https://rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=63839"),
             ("India 10-year bond yield (TradingEconomics)", "https://tradingeconomics.com/india/government-bond-yield/news/601020"),
             ("Knight Frank office rents Q3 2026 (Business Standard)", "https://www.business-standard.com/s/2gAABWm")]:
    E.append(Paragraph(f'• {t}: <link href="{u}" color="blue">{u}</link>', ParagraphStyle("src", parent=small, fontSize=8, leading=10.5)))
doc.build(E, onFirstPage=foot, onLaterPages=foot)
print("report ok")

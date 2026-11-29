import json
from openpyxl import load_workbook
N=json.load(open('/home/claude/work/numbers.json')); S=N['scen_tbl']; T={t[0][:10]:t for t in N['torn']}
p=lambda v,d=2:f"{v*100:.{d}f}%"; c=lambda v:(f"₹{v:,.0f} Cr" if v>=0 else f"−₹{-v:,.0f} Cr")
W=c(N['walk']); WR=c(N['walk_rate']); sw=lambda k: f"{T[k][5]:.0f} bp"
HY="https://files.brookfieldindiareit.in/Intimation_of_Half_Year_Report_1_44da58cff2.pdf"; EP="https://files.brookfieldindiareit.in/Earnings_Presentation_6749851393.pdf"
VR="https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf"
readme=f"""# Ecoworld Re-Underwrite: Would I Approve ₹13,125 Cr at Post-Hike Rates?

**Portfolio project · Real estate acquisitions / valuation** · Manjunatha P · Data as of 26 Nov 2026 · Public sources only · *Not investment advice*

## The question
In November 2025 Brookfield India REIT agreed to buy **Ecoworld** — a 48-acre, ~7.7 msf Grade A office campus on Bengaluru's Outer Ring Road — from a Brookfield affiliate for **₹13,125 Cr** (enterprise value). Since then the RBI has raised the repo rate to **5.50%** (7 Oct 2026) and the 10-year G-sec has risen to **~7.28%**. Using only public filings: *at today's rates, would an investment committee approve this price, and what is the walk-away price?*

## The answer
| Metric (base case) | Value |
|---|---|
| Year-1 NOI / entry yield | ₹{N['noi1']:,.0f} Cr / **{p(N['ey'])}** |
| Spread over 10Y G-sec | **{N['spread']:.0f} bp** (cap-rate spread +{N['capspread']:.0f} bp) |
| Unlevered 10-year IRR | **{p(N['irr'])}** vs {p(N['hurdle'])} hurdle ({N['gap']:.0f} bp) |
| NPV at hurdle | {c(N['npv'])} |
| **Walk-away price** (IRR = hurdle) | **{W}** ({abs(N['walk_disc'])*100:.1f}% below price paid; ₹{N['walk_psf']:,.0f}/sq ft) |
| Walk-away at rate-adjusted hurdle ({p(N['rate_h'])}) | {WR} |
| Breakeven occupancy | {p(N['be_occ'],1)} — unreachable |
| Share of value from terminal value | {p(N['tvshare'],1)} |

| Scenario | IRR | Hurdle | Walk-away |
|---|---|---|---|
""" + "\n".join(f"| {n} | {p(S[n][0])} | {p(S[n][1])} | {c(S[n][4])} |" for n in ('Bear','Base','Bull')) + f"""

**Verdict:** do **not** approve at ₹13,125 Cr; **approve with conditions at ≤ {W}**. The deciding assumption is **market-rent growth** ({sw('Market-ren')} IRR swing between 0% and 7%): to justify the price, ORR rents would need to compound at ~{N['flip_g']*100:.1f}% a year for ten years (valuer assumes 5%; Bengaluru 2015–2025 CAGR 4.4%).

## What's in the repo
| File | What it is |
|---|---|
| `model/Ecoworld_Underwrite_Model.xlsx` | 5-tab model with live formulas: `1_Facts` (every input with URL, page, date, primary/secondary), `2_Assumptions` (Base/Low/High/Bear/Bull + basis), `3_CashFlow` (Years 0–11), `4_Returns`, `5_Sensitivity` (scenario switch, tornado, 3 grids). Check-sum on every tab = 0 |
| `outputs/Ecoworld_IC_Memo.pdf` | 2-page investment-committee memo |
| `outputs/Ecoworld_Deck.pptx` | 12-slide IC deck |
| `outputs/Ecoworld_Report_Simple.pdf` | 5-page plain-English report |
| `outputs/Ecoworld_Explainer_3min.mp4` + `Ecoworld_Video_Script.md` | 3-minute What/Why/How/Where explainer (captioned; voice-over script included) |
| `sources/facts_table.md` | Verified facts table and differences from the original brief |

## How the model works
1. **Facts → Assumptions → Cash flow → Returns.** No hard-coded numbers outside `1_Facts` and `2_Assumptions`.
2. **Year-1 NOI** = operational area × occupancy × in-place rent × 12, less expiry downtime, plus parking/CAM income, less 9% non-recoverable opex.
3. **Leases** expire evenly over 2 × WALE (no public rent roll). Expiring space is vacant for the downtime period, then re-let at market rent (grown at g) and escalated 15% every 3 years.
4. **Terminal value** = Year-11 NOI ÷ exit cap × (1 − 0.5% cost). **IRR** = `IRR(CF0:CF10)`; **NPV** = `NPV(r, CF1:CF10) + CF0`.
5. **Walk-away price** = PV of Years 1–10 at the hurdle (closed-form Goal Seek). **Breakeven occupancy** is solved exactly (PV is proportional to occupancy).
6. **Scenario switch:** `5_Sensitivity!C5` (1 Bear, 2 Base, 3 Bull). Grids 1–2, the scenario table and the tornado are Excel What-If Data Tables (recalculate on open in Excel; keep the override cells C6:C11 blank).

## Key assumptions (all labelled "assumption" in the model)
| Driver | Bear | Base | Bull | Basis |
|---|---|---|---|---|
| Market-rent growth | 0% | 4% | 7% | Valuer 5% (p.49); KF +11.5% YoY treated as cyclical |
| Stabilised occupancy | 88% | 94.6% | 97% | 30 Sep 2026 committed occupancy |
| Downtime on expiry | 9 mo | 6 mo | 3 mo | Valuer 1–4 months rent-free (p.46) |
| Exit cap | 8.50% | 7.75% | 7.25% | Valuer Sep-2026 cap rate |
| Discount rate | 12.00% | 11.50% | 11.25% | Valuer Sep-2026 discount rate |
| Opex | 9% of revenue (5–12%) | | | Valuer acquisition NOI implies ~9% |

## Source log
| ID | Data point | Value | Source | Type |
|---|---|---|---|---|
| D1 | Acquisition price (EV, 100%) | ₹13,125 Cr | [Brookfield India REIT Q2 FY2026 press release](https://brookfieldindiareit.in/files/results/Press-Release-Q2-2026.pdf) | Primary |
| D2 | Campus | 48 acres, 7.7 msf | Same | Primary |
| D3 | Operational area; occupancy | 7,684,894 sq ft (p.356); 94.6% excl. Campus 3A–3C (p.356–357) | [Half-Yearly Report 2026-27, Summary Valuation Report 30 Sep 2026]({HY}) | Primary |
| D4 | In-place office rent | ₹103.7 /sq ft/month (p.357) — brief had ₹105 from a brochure | Same | Primary |
| D4c | WALE | 6.4 yrs (p.12) — brief had 6.1; 5.6 yrs at acquisition (p.43) | [Q2 FY27 Investor Update]({EP}); [valuation report 2025]({VR}) | Primary |
| D5 | Market rent; cap rate; discount rate | ₹115 (p.357); 7.75%; 11.50% (p.358) | Half-Yearly Report 2026-27 | Primary |
| D5b | Escalation; WACC (Sep-25); exit cap (Sep-25) | 15%/3 yrs (p.48); 11.75% (p.54); 8.00% (p.52) | [Ecoworld valuation report 30 Sep 2025]({VR}) | Primary |
| D7 | Market value; CIOP value | ₹15,327 Cr (p.315, p.358); ₹488.7 Cr (Note 2, p.358) | Half-Yearly Report 2026-27 | Primary |
| D8 | Other income; capex; exit cost | ₹34.3 Cr (p.60); 2%; 0.5% (p.50) | Valuation report 30 Sep 2025 | Primary |
| D9 | Repo rate | 5.50%, calibrated tightening | [RBI MPC resolution](https://rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=63839) | Primary |
| D10 | 10Y G-sec | 7.28% (26 Nov 2026); 6.54% (Nov 2025) | [TradingEconomics](https://tradingeconomics.com/india/government-bond-yield/news/601020); [FRED](https://fred.stlouisfed.org/series/INDIRLTLT01STM) | Secondary (corroborated) |
| D11 | Bengaluru prime rent growth | +11.5% YoY (Q3 2026) | [Knight Frank via Business Standard](https://www.business-standard.com/s/2gAABWm) | Secondary |
| D12 | Bengaluru Q3 leasing | 5.2 msf; GCC 65%; ORR 61% (not re-verified) | [Cushman & Wakefield Marketbeat](https://www.cushmanwakefield.com/en/india/insights/bengaluru-marketbeat) | Secondary |
| D13 | Peer deal | Embassy Pinehurst, EV ₹852 Cr, 0.1% below average valuation | [Embassy REIT NSE filing](https://nsearchives.nseindia.com/corporate/EMBASSY_30072026170316_SEFiling-OutcomeofBMSigned.pdf) | Primary |

**Corrections to the original brief:** (1) in-place rent ₹103.7, not ₹105; (2) WALE 6.4 yrs, not 6.1; (3) the 30-Jul-2026 Embassy filing's "Manyata" item is a 0.6-acre land parcel, not an office acquisition — the usable peer office deal in that filing is Pinehurst.

## Limitations
No public rent roll, so the expiry profile is assumed. Opex is estimated. Returns are unlevered and pre-tax; entry transaction costs, the future-development tower and CIOP fee income are not modelled. Market data (G-sec, broker reports) are secondary. My value is {abs(N['val_gap'])*100:.0f}% below the valuer's ₹15,327 Cr; valuer-like inputs close only part of that gap, which points to rent-roll detail I do not have. **Public data only; not a substitute for due diligence; not investment advice.**
"""
open('out/README.md','w').write(readme)
kit=f"""# Publish kit — LinkedIn post and resume bullet

## LinkedIn post (≈170 words)

Brookfield India REIT paid ₹13,125 Cr for Ecoworld, a 7.7 msf office campus on Bengaluru's Outer Ring Road. Then the RBI raised rates. Would I still approve that price?

I rebuilt the deal from public filings — valuation reports, the REIT's results and the RBI — in a 10-year DCF. Three findings:

1️⃣ Year-1 NOI of ~₹{N['noi1']:,.0f} Cr is a {p(N['ey'])} entry yield — about {abs(N['spread']):.0f} bp *below* the 10-year G-sec ({p(N['gsec'])}).
2️⃣ Base-case unlevered IRR is {p(N['irr'])} against the valuer's own {p(N['hurdle'])} discount rate. Only my Bull case clears its hurdle.
3️⃣ Market-rent growth decides it: ORR rents would need ~{N['flip_g']*100:.1f}% a year for ten years to justify the price.

My walk-away price: **{W}** — about {abs(N['walk_disc'])*100:.0f}% below what was paid ({WR} if the hurdle rises with bond yields).

Model, IC memo and deck are on GitHub: [link]

Question for real estate investors: when G-sec yields rise 70+ bp, how fast do you move your discount rate?

Public data only. Not investment advice.

#RealEstate #REIT #Bengaluru #Valuation

## Resume bullet (Projects)

Re-underwrote Brookfield India REIT's ₹13,125 Cr Ecoworld acquisition (7.7 msf, Bengaluru ORR) from public filings; built a 10-year DCF showing {p(N['irr'],1)} unlevered IRR at a {p(N['ey'],1)} entry yield ({abs(N['spread']):.0f} bp below the 10Y G-sec) and set a walk-away price of {W} under post-October-2026 rate assumptions.
"""
open('out/Publish_Kit.md','w').write(kit)

ip=f"""# Interview prep — Ecoworld re-underwrite

Numbers below come from the base case of `Ecoworld_Underwrite_Model.xlsx`. Learn the logic, not the wording.

## Model answers to the 10 questions (PRD Section 13)

**1. Why unlevered IRR and not levered?**
Unlevered IRR tells you whether the asset itself is worth the price, before any financing choice. Leverage can make a weak asset look good: with debt at ~7.5–8.4% and an asset yielding {p(N['ey'],1)} in Year 1, leverage is actually *negative* at entry, so a levered IRR would only add noise. The valuer's 11.50% discount rate is a WACC-style rate, so it is the right hurdle for unlevered cash flows. A levered IRR is a stretch goal once the asset case is settled.

**2. Is ₹{N['psf_tot']:,.0f}/sq ft on total or operational area — and why does it matter?**
₹{N['psf_tot']:,.0f} is on the 7.7 msf headline (total) area; on the 7,684,894 sq ft operational area it is ₹{N['psf_op']:,.0f}. Here the gap is only ₹{N['psf_diff']:.0f} because 99% of the campus is operational. It matters in general because buyers sometimes quote a low ₹/sq ft by including unbuilt area. The bigger reconciliation here is EV vs real estate: the ₹13,125 Cr includes the CIOP property-management platform (₹488.7 Cr per the Sep-2026 valuation report), so the real-estate-only price is {c(N['price_re'])} and the IRR on it is {p(N['irr_re'])}.

**3. Walk me from in-place rent to NOI.**
7,684,894 sq ft × 94.6% occupancy × ₹103.7 × 12 = ₹{N['gross1']:,.0f} Cr of gross in-place rent. In Year 1 about {100/(2*6.4):.0f}% of leases expire; six months of downtime and re-letting at the ₹115 market rent net to −₹{N['gross1']-N['cf']['rent'][0]:.0f} Cr. Add ₹{N['cf']['oi'][0]:.0f} Cr of parking, CAM, signage and telecom income, then take off 9% non-recoverable opex (₹{-N['cf']['opex'][0]:.0f} Cr). That leaves Year-1 NOI of ₹{N['noi1']:,.0f} Cr, a {p(N['ey'])} entry yield on ₹13,125 Cr.

**4. Why did you pick that exit cap?**
Base exit cap is 7.75%, the valuer's own Sep-2026 cap rate, so my disagreement with the price is not just about exit assumptions. The acquisition report used 8.00%, and the cap rate is only {N['capspread']:.0f} bp over today's 7.28% G-sec, so my Bear case uses 8.50%. Each 25 bp on the exit cap moves IRR by about {N['cap25']*1e4:.0f} bp. Even a 7.00% exit with 7% rent growth only reaches {p(N['best'],1)}.

**5. What share of your value comes from the terminal value, and is that a problem?**
{p(N['tvshare'],1)} of base value is the PV of the Year-10 sale. That is normal for a 10-year hold of a long-life asset and below my 60% red flag. But it means half the answer depends on what a buyer will pay in 2036, so I stress the exit cap in every scenario. My Year-11 NOI also moves in steps because escalations are every three years, which can shift the terminal value; a lease-level model would smooth that.

**6. The cap rate is only ~{N['capspread']:.0f} bp above the 10Y G-sec. Why would anyone buy?**
Buyers are paying for growth, not today's yield: 15% escalations every three years, a ~11% mark-to-market gap, and strong Bengaluru demand (prime rents +11.5% YoY in Q3 2026; Ecoworld's own Q2 FY27 leasing was done at ₹125/sq ft). The REIT also gets DPU and NAV accretion and a scarce, institutional-grade ORR asset. But my model shows that growth at plausible rates gives {p(N['irr'],1)}, not 11.5%. So the buyer is either using a lower hurdle or expecting rents to grow ~{N['flip_g']*100:.1f}% a year.

**7. Related-party deal: what protects unitholders?**
SEBI REIT rules require two independent valuations, a unitholder vote in which the related party does not vote, and review by independent directors. The price was set 6.5% below GAV and about {abs(N['vs_mv'])*100:.1f}% below the ₹14,003 Cr Sep-2025 valuation. The weak spot is that both the price and the hurdle were set before the rate rise. I would add a condition: independent directors confirm the price against a hurdle that reflects today's G-sec.

**8. Your market-rent growth drives the MTM upside. What evidence says ORR rents rise, and don't fall, as new supply arrives?**
Evidence for: Knight Frank's +11.5% YoY prime rent growth in Q3 2026, ORR taking ~61% of Bengaluru leasing, GCC demand at ~65% of leasing, and Ecoworld's H1 FY27 leasing at ₹120/sq ft. Evidence against: the valuer's own long-run Bengaluru rent CAGR is 4.4% (2015 to 9M 2025), city vacancy is around 13%, and new supply on the ORR and peripheral micro-markets can cap rents. That is why I use 4%, below the valuer's 5%. Even at 7% the IRR is {p(N['g7'])}; the hurdle needs ~{N['flip_g']*100:.1f}% a year for ten years, which history does not support.

**9. You spread expiries evenly over 2 × WALE. If 30% expired in Year 2, what happens to your IRR?**
In my model IRR rises slightly, from {p(N['irr'])} to {p(N['q9'])}, because market rent (₹115) is about 11% above in-place rent, so early expiries capture that gap. Concentration is only a loss if the re-let rent is below in-place rent, or downtime is long. The real risk is concrete: ~38% of area expired or expires 2025–28, and Honeywell's ~0.6 msf in Campus 3A–3C vacates in March 2028 to move to Campus 5A/5B (Sep-2026 valuation report). I would also flag that my step escalations make Year-11 NOI lumpy, so a lease-level model would show the rollover effect more cleanly.

**10. Would you rather own Ecoworld or Embassy TechVillage, and why?**
Both are large ORR campuses with GCC tenants, so the answer depends on price and lease profile, not location. I would compare entry yield, mark-to-market gap, WALE and expiry concentration from Embassy's databook against Ecoworld's numbers. Ecoworld has a positive ~11% mark-to-market gap but is priced at a {p(N['ey'],1)} entry yield below the G-sec. I would choose whichever gives the higher unlevered IRR at its current price; I have not verified TechVillage's numbers, so I would not claim a winner without them.

## Five follow-up questions to practise out loud

1. *"Your hurdle is the valuer's 11.50%. Why not use your own?"* — Good answer: using the valuer's rate shows the gap is in cash flows, not taste; then show the rate-adjusted {p(N['rate_h'])} (walk-away {WR}).
2. *"Why is your value {abs(N['val_gap'])*100:.0f}% below the valuer's ₹15,327 Cr?"* — Good answer: valuer-like inputs only lift my value to {c(N['valuer_like_walk'])}; the rest is likely the lease-by-lease rent roll and faster reversion. Name what you would ask for in diligence.
3. *"How does the CIOP platform change your view?"* — Good answer: EV includes ₹488.7 Cr of platform value; IRR on the real-estate-only price is {p(N['irr_re'])}, still below 11.50%.
4. *"What one data point would most change your answer?"* — Good answer: the lease expiry schedule with in-place rents by tenant; it decides how fast the ~11% mark-to-market is captured.
5. *"If the RBI cuts by 50 bp next year, does your verdict change?"* — Good answer: a lower hurdle (≈11.0%) lifts the walk-away to about {c(N['walk_110'])} — still below ₹13,125 Cr; the price only works with both lower rates and much faster rent growth.
"""
open('out/Ecoworld_Interview_Prep.md','w').write(ip)

ws=load_workbook('out/Ecoworld_Underwrite_Model.xlsx',data_only=True)['1_Facts']
L=["# Verified facts table (from 1_Facts)\n","Input | Value | Unit | Source | Page | Date | Primary/Secondary | Note","---|---|---|---|---|---|---|---"]
nprim=nsec=0
for r in range(5,70):
    i=ws.cell(r,1).value
    if not i or not str(i).startswith('D'): continue
    v=ws.cell(r,3).value; u=ws.cell(r,4).value; typ=ws.cell(r,9).value
    if typ.startswith('Primary'): nprim+=1
    else: nsec+=1
    vs=f"{v*100:.2f}%" if u in ('%','% p.a.','% of revenue','% of TV') else (f"{v:,.2f}".rstrip('0').rstrip('.') if isinstance(v,float) else f"{v:,}")
    L.append(f"{i} {ws.cell(r,2).value} | {vs} | {u} | [{ws.cell(r,5).value}]({ws.cell(r,6).value}) | {ws.cell(r,7).value} | {ws.cell(r,8).value} | {typ} | {ws.cell(r,10).value or ''}")
L+=["",f"**{nprim} primary and {nsec} secondary inputs.** Every Ecoworld asset input is now from a primary filing with a page number.","",
"## Differences from the original PRD",
"- **In-place rent:** ₹103.7 (Sep-2026 valuation report, p.357) instead of ₹105 (marketing brochure).",
"- **WALE:** 6.4 years (Q2 FY27 Investor Update, p.12) instead of 6.1 years (brochure).",
"- **Discount rate:** 11.50% for operational buildings at 30 Sep 2026 (p.358); the acquisition report (Sep-2025) used 11.75% WACC (8.40% debt @45%, 14.50% equity @55%, p.54).",
"- **10Y G-sec:** 7.28% on 26 Nov 2026, consistent with 7.32–7.34% mid-November and Bank of Baroda's 7.25–7.35% November range.",
"- **D13 peer deal:** the 30-Jul-2026 Embassy filing's Manyata item is a 0.6-acre land parcel; Pinehurst (EV ₹852 Cr, 292,500 sq ft, 0.1% below average valuation) is used instead.",
"- **Area basis note:** Brookfield's investor update shows 7.1 msf operating area and ₹107.9 in-place rent because it excludes Campus 3 (0.7 msf, being re-measured). The model uses the valuation report's basis (7,684,894 sq ft, ₹103.7), which is the one the ₹15,327 Cr value is built on.",
"","## Still secondary (market context, not asset inputs)","- 10Y G-sec (TradingEconomics; FRED for Nov 2025).","- Knight Frank rent growth and vacancy, Cushman & Wakefield leasing — context only; the 13.4% vacancy and C&W figures were not re-verified."]
open('out/facts_table.md','w').write("\n".join(L)); print('docs ok', nprim, nsec)

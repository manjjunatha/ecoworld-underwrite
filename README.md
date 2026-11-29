# Ecoworld Re-Underwrite: Would I Approve ₹13,125 Cr at Post-Hike Rates?

![Executive summary slide](docs/deck_summary.png)

**Quick links:** [IC memo (PDF)](outputs/Ecoworld_IC_Memo.pdf) · [Deck (PDF)](outputs/Ecoworld_Deck.pdf) · [Deck (PowerPoint)](outputs/Ecoworld_Deck.pptx) · [Plain-English report (PDF)](outputs/Ecoworld_Report_Simple.pdf) · [3-minute video (MP4)](outputs/Ecoworld_Explainer_3min.mp4) · [Excel model](model/Ecoworld_Underwrite_Model.xlsx) · [Facts & sources](sources/facts_table.md)

**Portfolio project · Real estate acquisitions / valuation** · Manjunatha P · Data as of 26 Nov 2026 · Public sources only · *Not investment advice*

## The question
In November 2025 Brookfield India REIT agreed to buy **Ecoworld** — a 48-acre, ~7.7 msf Grade A office campus on Bengaluru's Outer Ring Road — from a Brookfield affiliate for **₹13,125 Cr** (enterprise value). Since then the RBI has raised the repo rate to **5.50%** (7 Oct 2026) and the 10-year G-sec has risen to **~7.28%**. Using only public filings: *at today's rates, would an investment committee approve this price, and what is the walk-away price?*

## The answer
| Metric (base case) | Value |
|---|---|
| Year-1 NOI / entry yield | ₹826 Cr / **6.29%** |
| Spread over 10Y G-sec | **-99 bp** (cap-rate spread +47 bp) |
| Unlevered 10-year IRR | **9.41%** vs 11.50% hurdle (-209 bp) |
| NPV at hurdle | −₹1,763 Cr |
| **Walk-away price** (IRR = hurdle) | **₹11,362 Cr** (13.4% below price paid; ₹14,785/sq ft) |
| Walk-away at rate-adjusted hurdle (12.49%) | ₹10,634 Cr |
| Breakeven occupancy | 109.3% — unreachable |
| Share of value from terminal value | 50.6% |

| Scenario | IRR | Hurdle | Walk-away |
|---|---|---|---|
| Bear | 6.19% | 12.00% | ₹8,815 Cr |
| Base | 9.41% | 11.50% | ₹11,362 Cr |
| Bull | 11.68% | 11.25% | ₹13,527 Cr |

**Verdict:** do **not** approve at ₹13,125 Cr; **approve with conditions at ≤ ₹11,362 Cr**. The deciding assumption is **market-rent growth** (239 bp IRR swing between 0% and 7%): to justify the price, ORR rents would need to compound at ~9.7% a year for ten years (valuer assumes 5%; Bengaluru 2015–2025 CAGR 4.4%).

## What's in the repo
| File | What it is |
|---|---|
| `model/Ecoworld_Underwrite_Model.xlsx` | 5-tab model with live formulas: `1_Facts` (every input with URL, page, date, primary/secondary), `2_Assumptions` (Base/Low/High/Bear/Bull + basis), `3_CashFlow` (Years 0–11), `4_Returns`, `5_Sensitivity` (scenario switch, tornado, 3 grids). Check-sum on every tab = 0 |
| `outputs/Ecoworld_IC_Memo.pdf` | 2-page investment-committee memo |
| `outputs/Ecoworld_Deck.pptx` / `.pdf` | 12-slide IC deck (PowerPoint and PDF) |
| `outputs/Ecoworld_Report_Simple.pdf` | 5-page plain-English report |
| `outputs/Ecoworld_Explainer_3min.mp4` + `Ecoworld_Video_Script.md` | 3-minute What/Why/How/Where explainer (captioned, with synthetic voice-over; script included) |
| `scripts/` | Python/Node scripts that rebuild every file from the model, plus an independent Python check of the Excel maths |
| `sources/facts_table.md` | Verified facts table and differences from the original brief |

## Sensitivity: exit cap × rent growth

![IRR heat map](docs/deck_heatmap.png)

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
| D3 | Operational area; occupancy | 7,684,894 sq ft (p.356); 94.6% excl. Campus 3A–3C (p.356–357) | [Half-Yearly Report 2026-27, Summary Valuation Report 30 Sep 2026](https://files.brookfieldindiareit.in/Intimation_of_Half_Year_Report_1_44da58cff2.pdf) | Primary |
| D4 | In-place office rent | ₹103.7 /sq ft/month (p.357) — brief had ₹105 from a brochure | Same | Primary |
| D4c | WALE | 6.4 yrs (p.12) — brief had 6.1; 5.6 yrs at acquisition (p.43) | [Q2 FY27 Investor Update](https://files.brookfieldindiareit.in/Earnings_Presentation_6749851393.pdf); [valuation report 2025](https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf) | Primary |
| D5 | Market rent; cap rate; discount rate | ₹115 (p.357); 7.75%; 11.50% (p.358) | Half-Yearly Report 2026-27 | Primary |
| D5b | Escalation; WACC (Sep-25); exit cap (Sep-25) | 15%/3 yrs (p.48); 11.75% (p.54); 8.00% (p.52) | [Ecoworld valuation report 30 Sep 2025](https://www.brookfieldindiareit.in/files//eco_aquis/Ecoworld_Asset_Valuation_Report-1-2025.pdf) | Primary |
| D7 | Market value; CIOP value | ₹15,327 Cr (p.315, p.358); ₹488.7 Cr (Note 2, p.358) | Half-Yearly Report 2026-27 | Primary |
| D8 | Other income; capex; exit cost | ₹34.3 Cr (p.60); 2%; 0.5% (p.50) | Valuation report 30 Sep 2025 | Primary |
| D9 | Repo rate | 5.50%, calibrated tightening | [RBI MPC resolution](https://rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=63839) | Primary |
| D10 | 10Y G-sec | 7.28% (26 Nov 2026); 6.54% (Nov 2025) | [TradingEconomics](https://tradingeconomics.com/india/government-bond-yield/news/601020); [FRED](https://fred.stlouisfed.org/series/INDIRLTLT01STM) | Secondary (corroborated) |
| D11 | Bengaluru prime rent growth | +11.5% YoY (Q3 2026) | [Knight Frank via Business Standard](https://www.business-standard.com/s/2gAABWm) | Secondary |
| D12 | Bengaluru Q3 leasing | 5.2 msf; GCC 65%; ORR 61% (not re-verified) | [Cushman & Wakefield Marketbeat](https://www.cushmanwakefield.com/en/india/insights/bengaluru-marketbeat) | Secondary |
| D13 | Peer deal | Embassy Pinehurst, EV ₹852 Cr, 0.1% below average valuation | [Embassy REIT NSE filing](https://nsearchives.nseindia.com/corporate/EMBASSY_30072026170316_SEFiling-OutcomeofBMSigned.pdf) | Primary |

**Corrections to the original brief:** (1) in-place rent ₹103.7, not ₹105; (2) WALE 6.4 yrs, not 6.1; (3) the 30-Jul-2026 Embassy filing's "Manyata" item is a 0.6-acre land parcel, not an office acquisition — the usable peer office deal in that filing is Pinehurst.

## Limitations
No public rent roll, so the expiry profile is assumed. Opex is estimated. Returns are unlevered and pre-tax; entry transaction costs, the future-development tower and CIOP fee income are not modelled. Market data (G-sec, broker reports) are secondary. My value is 26% below the valuer's ₹15,327 Cr; valuer-like inputs close only part of that gap, which points to rent-roll detail I do not have. **Public data only; not a substitute for due diligence; not investment advice.**

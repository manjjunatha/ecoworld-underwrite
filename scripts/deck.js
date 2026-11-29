const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/mnt/skills/public/pptx/scripts/apply_theme.js");
const N = require("/home/claude/work/numbers.json");
const OUT = "/home/claude/work/out/Ecoworld_Deck.pptx";

const THEME = { name: "Ecoworld IC", headFontFace: "Cambria", bodyFontFace: "Calibri",
  colors: { dk1: "1A1A1A", lt1: "FFFFFF", dk2: "1F3864", lt2: "F2F4F7", accent1: "1F3864", accent2: "138D90",
            accent3: "8C8C8C", accent4: "B03A2E", accent5: "D9D9D9", accent6: "63BE7B", hlink: "138D90", folHlink: "1F3864" } };
const NAVY = "1F3864", TEAL = "138D90", GREY = "8C8C8C", LG = "F2F4F7", RED = "B03A2E", MID = "595959";
const pres = new pptxgen(); pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.theme = { headFontFace: "Cambria", bodyFontFace: "Calibri" };
pres.author = "Manjunatha P"; pres.title = "Ecoworld re-underwrite — IC deck";
const pct = (v, d = 2) => (v * 100).toFixed(d) + "%";
const cr = v => (v < 0 ? "−₹" : "₹") + Math.abs(Math.round(v)).toLocaleString("en-IN") + " Cr";
const S = N.scen_tbl;

pres.defineSlideMaster({ title: "CONTENT", background: { color: "FFFFFF" },
  objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.95, fontFace: "Cambria", fontSize: 26, bold: true, color: NAVY, valign: "top", align: "left", margin: 0 }, text: "" } }],
  slideNumber: { x: 12.35, y: 7.0, w: 0.6, h: 0.3, fontFace: "Calibri", fontSize: 10, color: GREY, align: "right" } });
pres.defineSlideMaster({ title: "DARK", background: { color: NAVY },
  slideNumber: { x: 12.35, y: 7.0, w: 0.6, h: 0.3, fontFace: "Calibri", fontSize: 10, color: "BFC8D9", align: "right" } });

function src(s, text) { s.addText("Source: " + text, { x: 0.6, y: 6.95, w: 11.5, h: 0.35, fontSize: 10, color: GREY, italic: true, isTextBox: true, margin: 0, objectName: "source" }); }
function card(s, x, y, w, h, big, label, color = NAVY, fill = LG) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill }, rectRadius: 0.08, objectName: "card" });
  s.addText(big, { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: h * 0.52, fontFace: "Cambria", fontSize: 30, bold: true, color, valign: "bottom", margin: 0, isTextBox: true });
  s.addText(label, { x: x + 0.2, y: y + h * 0.6, w: w - 0.4, h: h * 0.36, fontSize: 13, color: MID, valign: "top", margin: 0, isTextBox: true });
}
const H = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: NAVY }, fontSize: 13 } });
function table(s, rows, opts) {
  s.addTable(rows.map((r, i) => r.map((c, j) => (i === 0 ? H(c) : { text: String(c), options: { fontSize: opts.fs || 13, bold: j === 0, fill: { color: i % 2 ? "FFFFFF" : LG } } }))),
    Object.assign({ border: { type: "solid", pt: 0.5, color: "BFBFBF" }, valign: "middle", margin: 0.06, fontFace: "Calibri", color: "1A1A1A" }, opts));
}

// 1 Title
let s = pres.addSlide({ masterName: "DARK" });
s.addText("Ecoworld re-underwrite", { x: 0.8, y: 1.2, w: 11.5, h: 0.6, fontSize: 18, color: "BFC8D9", isTextBox: true, margin: 0 });
s.addText("Would I approve ₹13,125 Cr at post-hike rates?", { x: 0.8, y: 1.8, w: 11.8, h: 1.4, fontFace: "Cambria", fontSize: 40, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.8, y: 3.6, w: 11.7, h: 1.35, fill: { color: TEAL }, line: { color: TEAL }, rectRadius: 0.08 });
s.addText([{ text: "Verdict: ", options: { bold: true } }, { text: `do not approve at ₹13,125 Cr — approve with conditions at ≤ ₹${Math.round(N.walk).toLocaleString("en-IN")} Cr (base IRR ${pct(N.irr)} vs ${pct(N.hurdle)} hurdle)` }],
  { x: 1.05, y: 3.7, w: 11.2, h: 1.15, fontSize: 22, color: "FFFFFF", valign: "middle", isTextBox: true, margin: 0 });
s.addText("Brookfield India REIT · 48-acre, ~7.7 msf office campus · Outer Ring Road, Bengaluru\nManjunatha P · 28 November 2026 · Public data only · Not investment advice",
  { x: 0.8, y: 5.6, w: 11.5, h: 0.9, fontSize: 14, color: "BFC8D9", isTextBox: true, margin: 0 });

// 2 Exec summary
s = pres.addSlide({ masterName: "CONTENT" });
s.addText(`At today's rates Ecoworld is worth about ₹${Math.round(N.walk).toLocaleString("en-IN")} Cr to me — 13% below the price paid`, { placeholder: "title" });
card(s, 0.6, 1.5, 3.8, 1.7, cr(N.walk), "Walk-away price (IRR = 11.50% hurdle)", TEAL);
card(s, 4.75, 1.5, 3.8, 1.7, pct(N.irr), "Base unlevered IRR (10-year hold)", RED);
card(s, 8.9, 1.5, 3.8, 1.7, "−" + Math.abs(Math.round(N.spread)) + " bp", `Entry yield ${pct(N.ey)} vs 10Y G-sec ${pct(N.gsec)}`, RED);
const reasons = [
  ["1  The yield is thin", `Year-1 NOI of ₹${Math.round(N.noi1)} Cr is a ${pct(N.ey)} entry yield — below the risk-free G-sec after the Oct-2026 hike.`],
  ["2  Growth cannot close the gap", `Even 7% rent growth gives only ${pct(N.g7)}; the hurdle needs ~${(N.flip_g * 100).toFixed(1)}% a year for ten years.`],
  ["3  Rates moved against the price", `G-sec is up ${Math.round(N.gsec_move)} bp since pricing; a rate-adjusted hurdle (${pct(N.rate_h)}) cuts the walk-away to ${cr(N.walk_rate)}.`]];
reasons.forEach((r, i) => {
  s.addText(r[0], { x: 0.6, y: 3.6 + i * 1.05, w: 3.6, h: 0.9, fontFace: "Cambria", fontSize: 17, bold: true, color: NAVY, valign: "middle", isTextBox: true, margin: 0 });
  s.addText(r[1], { x: 4.3, y: 3.6 + i * 1.05, w: 8.4, h: 0.9, fontSize: 15, color: "1A1A1A", valign: "middle", isTextBox: true, margin: 0 });
});
src(s, "My model (Ecoworld_Underwrite_Model.xlsx, 4_Returns); RBI; TradingEconomics (26 Nov 2026).");

// 3 Asset overview
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Ecoworld is a 7.7 msf, 95%-let Grade A campus in Bengaluru's busiest office corridor", { placeholder: "title" });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 5.4, h: 5.2, fill: { color: LG }, line: { color: GREY, dashType: "dash" }, rectRadius: 0.08, objectName: "map placeholder" });
s.addText("MAP PLACEHOLDER\nOuter Ring Road, Bengaluru\n(Bellandur – Sarjapur Road stretch)\nInsert a map screenshot here", { x: 0.8, y: 3.2, w: 5.0, h: 1.8, fontSize: 15, color: GREY, align: "center", valign: "middle", isTextBox: true, margin: 0 });
table(s, [["Item", "Value"], ["Land", "48 acres"], ["Operational leasable area", "7,684,894 sq ft (15 towers)"], ["Future development", "79,634 sq ft (land stage)"],
  ["Committed occupancy (30 Sep 2026)", "94.6% (95.0% incl. Campus 3A–3C)"], ["In-place rent (office, excl. parking)", "₹103.7 /sq ft/month"],
  ["Achievable market rent (valuer)", "₹115 /sq ft/month (+10.9%)"], ["WALE / escalation", "6.4 years / 15% every 3 years"],
  ["Anchor tenants", "Honeywell, Morgan Stanley, State Street, Shell, Deloitte"]], { x: 6.4, y: 1.5, w: 6.3, colW: [2.7, 3.6], fs: 13 });
src(s, "Brookfield India REIT Q2 FY2026 press release; Ecoworld valuation report 30 Sep 2025 (pp. 3, 37, 48); Brookfield India REIT Half-Yearly Report 2026-27, Summary Valuation Report 30 Sep 2026 (pp. 356–359); Q2 FY27 Investor Update (WALE, p.12).");

// 4 Transaction
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("The ₹13,125 Cr price is EV, includes the manager, and was struck with a related party", { placeholder: "title" });
card(s, 0.6, 1.5, 2.9, 1.6, "₹" + Math.round(N.psf_tot).toLocaleString("en-IN"), "per sq ft on 7.7 msf (total)");
card(s, 3.75, 1.5, 2.9, 1.6, "₹" + Math.round(N.psf_op).toLocaleString("en-IN"), "per sq ft on 7,684,894 sq ft (operational)");
card(s, 6.9, 1.5, 2.9, 1.6, cr(N.price_re), "Real-estate-only price (EV − ₹488.7 Cr CIOP)", TEAL);
card(s, 10.05, 1.5, 2.65, 1.6, (N.vs_mv*100).toFixed(1).replace("-","−") + "%", "vs valuer value ₹14,003 Cr (Sep-25)");
table(s, [["Point", "What it means"], ["EV vs equity", "₹13,125 Cr is enterprise value for 100%, including the property-management platform (CIOP). My IRR is on EV; on the real-estate-only price it is " + pct(N.irr_re) + "."],
  ["Total vs operational area", "99.8% of the campus is operational, so ₹/sq ft moves only ₹" + Math.round(N.psf_diff) + " — the area basis is not where the value gap is."],
  ["Related party", "Seller is a Brookfield affiliate. Protections: two independent valuations, independent-director review, unitholder approval."],
  ["Funding (as announced)", "₹35 bn new debt + ₹10 bn preferential-issue cash + ₹25 bn new equity (the press release does not reconcile to the full price)."],
  ["Peer check", "Embassy REIT bought Pinehurst (292,500 sq ft) at EV ₹852 Cr, 0.1% below the average of two valuations (Mar-2026)."]],
  { x: 0.6, y: 3.45, w: 12.1, colW: [2.6, 9.5], fs: 13 });
src(s, "Brookfield India REIT Q2 FY2026 press release; Sep-2026 valuation report Note 2 (CIOP ₹4,887 mn, p.358); Embassy REIT NSE filing 30 Jul 2026.");

// 5 Macro
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("After the October hike, the asset's yield sits below the risk-free rate", { placeholder: "title" });
s.addChart(pres.charts.BAR, [{ name: "%", labels: ["RBI repo", "Entry yield", "10Y G-sec", "Valuer cap rate", "Unlevered IRR", "Hurdle"],
  values: [5.5, +(N.ey * 100).toFixed(2), +(N.gsec * 100).toFixed(2), 7.75, +(N.irr * 100).toFixed(2), +(N.hurdle * 100).toFixed(2)] }],
  { x: 0.6, y: 1.5, w: 7.6, h: 5.2, barDir: "col", chartColors: [GREY, RED, NAVY, GREY, TEAL, NAVY], showValue: true, dataLabelFormatCode: '0.00"%"',
    dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt", catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valAxisMinVal: 0, valAxisMaxVal: 13, valGridLine: { color: "E5E5E5", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false,
    catAxisLabelColor: MID, valAxisLabelColor: MID, showTitle: true, title: "Rates and returns, %", titleFontSize: 13, titleColor: NAVY, titleFontFace: "+mn-lt" });
card(s, 8.6, 1.5, 4.1, 1.55, "5.50%", "Repo after +25 bp on 7 Oct 2026 — stance 'calibrated tightening'");
card(s, 8.6, 3.2, 4.1, 1.55, "+" + Math.round(N.gsec_move) + " bp", "10Y G-sec since pricing (6.54% → 7.28%)", RED);
card(s, 8.6, 4.9, 4.1, 1.55, "+" + Math.round(N.capspread) + " bp", "Valuer cap rate 7.75% over G-sec — a thin cushion", RED);
src(s, "RBI MPC resolution (Oct 2026); TradingEconomics (26 Nov 2026, secondary; Bank of Baroda range 7.25–7.35%); OECD/FRED (Nov 2025); valuation reports; my model.");

// 6 Market
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Bengaluru demand is strong today, but one hot year is not a ten-year rent trend", { placeholder: "title" });
card(s, 0.6, 1.5, 3.9, 1.7, "+11.5%", "Prime rent growth YoY, Q3 2026 (Knight Frank)", TEAL);
card(s, 4.72, 1.5, 3.9, 1.7, "13.4%", "Bengaluru vacancy, Q3 2026 (Knight Frank, per PRD — not re-verified)");
card(s, 8.84, 1.5, 3.86, 1.7, "5.2 msf", "Q3 2026 leasing; GCCs 65%, ORR 61% (Cushman & Wakefield, per PRD)");
s.addChart(pres.charts.BAR, [{ name: "Rent growth p.a.", labels: ["KF Q3 2026 YoY", "Valuer, competitive REITs 2015–19", "Valuer, competitive REITs 2015–9M25", "Valuer, Bengaluru 2015–9M25", "Valuer assumption from FY27", "My base case"],
  values: [11.5, 7.5, 5.2, 4.4, 5.0, 4.0] }], { x: 0.6, y: 3.45, w: 8.2, h: 3.35, barDir: "bar", chartColors: [TEAL, GREY, GREY, GREY, GREY, NAVY], showValue: true,
  dataLabelFormatCode: '0.0"%"', dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt", catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true,
  valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, catAxisLabelColor: MID, catAxisOrientation: "maxMin",
  showTitle: true, title: "Office rent growth, % a year", titleFontSize: 13, titleColor: NAVY, titleFontFace: "+mn-lt" });
s.addText([{ text: "So what for the price: ", options: { bold: true, color: NAVY } },
  { text: `my base uses 4%, below the valuer's 5%. Even 7% a year for ten years leaves IRR at ${pct(N.g7)} — short of the hurdle. The hurdle needs ~${(N.flip_g * 100).toFixed(1)}%.` }],
  { x: 9.1, y: 3.6, w: 3.6, h: 3.0, fontSize: 15, color: "1A1A1A", valign: "top", isTextBox: true, margin: 0 });
src(s, "Knight Frank APAC Office Q3 2026 via Business Standard; Cushman & Wakefield Bengaluru Marketbeat (per PRD); Ecoworld valuation report 30 Sep 2025 (pp. 23, 29, 49).");

// 7 NOI build (waterfall via stacked bar with invisible base)
s = pres.addSlide({ masterName: "CONTENT" });
s.addText(`₹${Math.round(N.gross1)} Cr of gross rent becomes ₹${Math.round(N.noi1)} Cr of Year-1 NOI — a ${pct(N.ey)} entry yield`, { placeholder: "title" });
const g = N.gross1, r1 = N.cf.rent[0], oi = N.cf.oi[0], ox = -N.cf.opex[0], noi = N.noi1;
const wfLabels = ["Gross in-place rent", "Expiry downtime & re-let", "Other income", "Opex (9%)", "Year-1 NOI"];
const base = [0, r1, r1, r1 + oi - ox, 0];
const vis = [g, g - r1, oi, ox, noi];
s.addChart(pres.charts.BAR, [{ name: "base", labels: wfLabels, values: base.map(v => +v.toFixed(1)) }, { name: "₹ Cr", labels: wfLabels, values: vis.map(v => +v.toFixed(1)) }],
  { x: 0.6, y: 1.5, w: 7.8, h: 5.2, barDir: "col", barGrouping: "stacked", chartColors: ["FFFFFF", NAVY], invertedColors: ["FFFFFF", NAVY],
    showValue: false, valAxisMinVal: 600, valAxisMaxVal: 950, valGridLine: { color: "E5E5E5", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false,
    catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", catAxisLabelColor: MID, valAxisLabelColor: MID,
    showTitle: true, title: "Year-1 NOI build, ₹ Cr", titleFontSize: 13, titleColor: NAVY, titleFontFace: "+mn-lt" });
const wfTxt = ["+" + g.toFixed(1), "−" + (g - r1).toFixed(1), "+" + oi.toFixed(1), "−" + ox.toFixed(1), "=" + noi.toFixed(1)];
table(s, [["Step", "₹ Cr"], ...wfLabels.map((l, i) => [l, wfTxt[i]])], { x: 8.8, y: 1.5, w: 3.9, colW: [2.6, 1.3], fs: 13 });
s.addText("Gross rent = 7,684,894 sq ft × 94.6% × ₹103.7 × 12. Opex 9% is an assumption calibrated to the valuer's acquisition NOI (range 5–12%).",
  { x: 8.8, y: 4.6, w: 3.9, h: 1.8, fontSize: 13, color: MID, isTextBox: true, margin: 0, valign: "top" });
src(s, "My model, 3_CashFlow Year 1; inputs from 1_Facts (valuation reports, Sep 2025 and Sep 2026).");

// 8 Cash flow
s = pres.addSlide({ masterName: "CONTENT" });
s.addText(`NOI compounds ~${(N.noi_cagr*100).toFixed(1)}% a year, and half of the value is the Year-10 exit`, { placeholder: "title" });
const yl = Array.from({ length: 10 }, (_, i) => "Y" + (i + 1));
s.addChart(pres.charts.BAR, [{ name: "NOI, ₹ Cr", labels: yl, values: N.cf.noi.slice(0, 10).map(v => Math.round(v)) }],
  { x: 0.6, y: 1.5, w: 7.6, h: 5.2, barDir: "col", chartColors: [NAVY], showValue: true, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "#,##0",
    valGridLine: { color: "E5E5E5", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false, valAxisMinVal: 0, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    catAxisLabelColor: MID, valAxisLabelColor: MID, showTitle: true, title: "Net operating income by year, ₹ Cr (steps = 15% escalations every 3 years)", titleFontSize: 13, titleColor: NAVY, titleFontFace: "+mn-lt" });
table(s, [["Metric", "Base"], ["Price (Year 0)", cr(N.price)], ["NOI Year 1 → Year 11", `₹${Math.round(N.cf.noi[0])} → ₹${Math.round(N.cf.noi[10])} Cr`],
  ["Terminal value (Y11 NOI ÷ 7.75%, less 0.5%)", cr(N.cf.tv)], ["PV of terminal value", cr(N.pvtv)], ["Share of value from TV", pct(N.tvshare, 1)],
  ["Unlevered IRR", pct(N.irr)], ["NPV at 11.50%", cr(N.npv)], ["Equity multiple", N.moic.toFixed(2) + "x"]], { x: 8.6, y: 1.5, w: 4.1, colW: [2.55, 1.55], fs: 12 });
src(s, "My model, 3_CashFlow and 4_Returns. Maintenance capex 2% of revenue and exit cost 0.5% per valuer (p.50).");

// 9 Returns
s = pres.addSlide({ masterName: "CONTENT" });
s.addText(`Only the Bull case clears its hurdle — and only by ${Math.round(S.Bull[2])} bp`, { placeholder: "title" });
const sc = ["Bear", "Base", "Bull"];
table(s, [["Metric", "Bear", "Base", "Bull"],
  ["Rent growth · occupancy · downtime (assumptions)", "0% · 88% · 9 mo", "4% · 94.6% · 6 mo", "7% · 97% · 3 mo"],
  ["Exit cap · discount rate (assumptions)", "8.50% · 12.00%", "7.75% · 11.50%", "7.25% · 11.25%"],
  ["Entry yield", ...sc.map(n => pct(S[n][5]))], ["Spread over G-sec", ...sc.map(n => Math.round(S[n][6]) + " bp")],
  ["Unlevered IRR", ...sc.map(n => pct(S[n][0]))], ["IRR − hurdle", ...sc.map(n => (S[n][2] > 0 ? "+" : "") + Math.round(S[n][2]) + " bp")],
  ["NPV at hurdle", ...sc.map(n => cr(S[n][3]))], ["Walk-away price", ...sc.map(n => cr(S[n][4]))], ["TV share of value", ...sc.map(n => pct(S[n][7], 1))]],
  { x: 0.6, y: 1.5, w: 7.9, colW: [3.4, 1.5, 1.5, 1.5], fs: 13 });
s.addChart(pres.charts.BAR, [{ name: "IRR", labels: sc, values: sc.map(n => +(S[n][0] * 100).toFixed(2)) }, { name: "Hurdle", labels: sc, values: sc.map(n => +(S[n][1] * 100).toFixed(2)) }],
  { x: 8.8, y: 1.5, w: 3.9, h: 5.2, barDir: "col", chartColors: [TEAL, "BFBFBF"], showValue: true, dataLabelFormatCode: '0.0"%"', dataLabelFontSize: 9, dataLabelFontFace: "+mn-lt",
    valAxisMinVal: 0, valAxisMaxVal: 14, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: true, legendPos: "b", legendFontSize: 11, legendFontFace: "+mn-lt",
    catAxisLabelFontFace: "+mn-lt", catAxisLabelColor: MID, showTitle: true, title: "IRR vs hurdle, %", titleFontSize: 13, titleColor: NAVY, titleFontFace: "+mn-lt" });
src(s, "My model, 5_Sensitivity scenario table (Excel data table on the scenario switch).");

// 10 Heat map
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("No combination of exit cap and rent growth in range reaches the 11.50% hurdle", { placeholder: "title" });
const G1 = N.g1;
function heat(v) { // red (low) -> yellow (11.5) -> green
  const lerp = (a, b, t) => Math.round(a + (b - a) * Math.max(0, Math.min(1, t)));
  const c1 = [248, 105, 107], c2 = [255, 235, 132], c3 = [99, 190, 123]; let c;
  if (v < 0.115) { const t = (v - 0.07) / 0.045; c = c1.map((x, i) => lerp(x, c2[i], t)); } else { const t = (v - 0.115) / 0.02; c = c2.map((x, i) => lerp(x, c3[i], t)); }
  return c.map(x => x.toString(16).padStart(2, "0")).join("").toUpperCase();
}
const hdr = [{ text: "Exit cap \\ rent growth", options: { bold: true, color: "FFFFFF", fill: { color: NAVY }, fontSize: 12 } }, ...G1.gs.map(x => H((x * 100).toFixed(0) + "%"))];
const hrows = G1.caps.map((c, i) => [{ text: (c * 100).toFixed(2) + "%", options: { bold: true, color: "FFFFFF", fill: { color: NAVY }, fontSize: 13 } },
  ...G1.v[i].map((v, j) => ({ text: (v * 100).toFixed(1) + "%", options: { fontSize: 13, align: "center", fill: { color: heat(v) },
    bold: Math.abs(c - 0.0775) < 1e-9 && Math.abs(G1.gs[j] - 0.04) < 1e-9, border: (Math.abs(c - 0.0775) < 1e-9 && Math.abs(G1.gs[j] - 0.04) < 1e-9) ? { type: "solid", pt: 2.5, color: "000000" } : undefined } }))]);
s.addTable([hdr, ...hrows], { x: 0.6, y: 1.5, w: 8.6, colW: [2.0, ...Array(7).fill(6.6 / 7)], rowH: 0.52, border: { type: "solid", pt: 0.5, color: "FFFFFF" }, valign: "middle", fontFace: "Calibri", color: "1A1A1A" });
s.addText([{ text: "Read it like this\n", options: { bold: true, color: NAVY, fontSize: 16 } },
  { text: `Base case (boxed): 7.75% exit cap, 4% rent growth → ${pct(N.irr)}.\n\nBest cell in range: 7.00% cap and 7% growth → ${(N.best*100).toFixed(1)}% — still below the hurdle.\n\nTo hit 11.50% at ₹13,125 Cr you need ~${(N.flip_g * 100).toFixed(1)}% rent growth a year, or an exit cap of ${(N.flip_cap * 100).toFixed(2)}%.`, options: { fontSize: 14 } }],
  { x: 9.5, y: 1.5, w: 3.2, h: 4.8, color: "1A1A1A", valign: "top", isTextBox: true, margin: 0 });
src(s, "My model, 5_Sensitivity Grid 1 (Excel What-If data table). All grid inputs are assumptions.");

// 11 Risks
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Four risks drive the price; the rate path and rent growth matter most", { placeholder: "title" });
const risks = [["Rate path", `Repo 5.50%, G-sec +${Math.round(N.gsec_move)} bp; each +25 bp on the hurdle cuts the walk-away by ~₹${Math.round(N.walk-N.walk25)} Cr.`, `Price to a rate-adjusted hurdle; walk-away ${cr(N.walk_rate)}–${cr(N.walk)}.`],
  ["ORR supply", `New supply can cap rents; rent growth is the #1 IRR driver (${Math.round(N.torn[0][5])} bp swing).`, "Base 4% (< valuer 5%); demand re-leasing evidence at ≥ ₹115."],
  ["Related party", "Sponsor-affiliated seller; price set inside the Brookfield group.", "Independent valuers, independent-director review, unitholder vote."],
  ["Expiry concentration", "~38% of area expired/expiring 2025–28; Honeywell ~0.6 msf relocating by Mar-2028.", `Positive MTM (+10.9%): 30% Year-2 expiry → IRR ${pct(N.q9)}; risk if rents fall.`]];
risks.forEach((r, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 2.65;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 5.95, h: 2.45, fill: { color: LG }, line: { color: LG }, rectRadius: 0.08 });
  s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: y + 0.25, w: 0.55, h: 0.55, fill: { color: i < 2 ? RED : TEAL }, line: { color: i < 2 ? RED : TEAL } });
  s.addText(String(i + 1), { x: x + 0.25, y: y + 0.25, w: 0.55, h: 0.55, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", isTextBox: true, margin: 0 });
  s.addText(r[0], { x: x + 0.95, y: y + 0.25, w: 4.8, h: 0.55, fontFace: "Cambria", fontSize: 18, bold: true, color: NAVY, valign: "middle", isTextBox: true, margin: 0 });
  s.addText([{ text: "Risk: ", options: { bold: true } }, { text: r[1], options: { breakLine: true } }, { text: "Mitigant: ", options: { bold: true, color: TEAL } }, { text: r[2] }],
    { x: x + 0.25, y: y + 0.95, w: 5.45, h: 1.4, fontSize: 13, color: "1A1A1A", valign: "top", isTextBox: true, margin: 0, paraSpaceAfter: 4 });
});
src(s, "RBI; Ecoworld valuation report 30 Sep 2025 (p.43); Sep-2026 valuation report p.356 (Honeywell vacates Mar-2028); my model.");

// 12 Recommendation
s = pres.addSlide({ masterName: "DARK" });
s.addText("Recommendation: approve only at or below ₹" + Math.round(N.walk).toLocaleString("en-IN") + " Cr", { x: 0.6, y: 0.45, w: 12.1, h: 0.9, fontFace: "Cambria", fontSize: 30, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
s.addText([{ text: "Conditions", options: { bold: true, fontSize: 17, color: "9FD8D9", breakLine: true } },
  { text: `Price ≤ ₹${Math.round(N.walk).toLocaleString("en-IN")} Cr (≤ ${cr(N.walk_rate)} if the hurdle tracks G-sec to ${pct(N.rate_h)})`, options: { bullet: true, breakLine: true } },
  { text: "Independent-director sign-off on related-party terms", options: { bullet: true, breakLine: true } },
  { text: "Rent-roll diligence: re-leasing at ≥ ₹115/sq ft; Honeywell move confirmed", options: { bullet: true, breakLine: true } },
  { text: "Re-test if the exit cap moves above 8.00%", options: { bullet: true } }],
  { x: 0.6, y: 1.55, w: 6.2, h: 3.4, fontSize: 15, color: "FFFFFF", valign: "top", isTextBox: true, margin: 0, paraSpaceAfter: 6 });
s.addText([{ text: "Limitations", options: { bold: true, fontSize: 17, color: "9FD8D9", breakLine: true } },
  { text: "No public rent roll — expiries spread evenly over 2 × WALE", options: { bullet: true, breakLine: true } },
  { text: "Opex estimated (9%); unlevered, pre-tax returns", options: { bullet: true, breakLine: true } },
  { text: "Asset inputs checked against the Sep-2026 valuation report; market data secondary", options: { bullet: true, breakLine: true } },
  { text: "Not investment advice", options: { bullet: true } }],
  { x: 7.1, y: 1.55, w: 5.6, h: 3.4, fontSize: 15, color: "FFFFFF", valign: "top", isTextBox: true, margin: 0, paraSpaceAfter: 6 });
s.addText("Sources: Brookfield India REIT Q2 FY2026 press release · Ecoworld valuation reports (30 Sep 2025; 30 Sep 2026, half-yearly report pp. 356–359) · Q2 FY27 Investor Update · RBI MPC resolution Oct 2026 · TradingEconomics; OECD/FRED · Knight Frank via Business Standard · Cushman & Wakefield Marketbeat · Embassy REIT NSE filing 30 Jul 2026. Full URLs in the model's 1_Facts tab and README.",
  { x: 0.6, y: 5.3, w: 12.1, h: 1.3, fontSize: 11, color: "BFC8D9", valign: "top", isTextBox: true, margin: 0 });

(async () => { await pres.writeFile({ fileName: OUT }); await applyTheme(OUT, THEME); console.log("deck ok"); })();

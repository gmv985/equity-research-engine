const {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  HeadingLevel,
  AlignmentType,
  WidthType,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  PageOrientation,
  convertInchesToTwip,
} = require("docx");
const fs = require("fs");

// ─── Helpers ────────────────────────────────────────────────────────────────

const BRAND_BLUE  = "1F3864";
const HEADER_BLUE = "2E5496";
const ROW_EVEN    = "EEF2F9";
const ROW_ODD     = "FFFFFF";
const ACCENT_GOLD = "BF9000";

function heading1(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    run: { color: BRAND_BLUE, bold: true },
  });
}

function heading2(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 80 },
    run: { color: HEADER_BLUE, bold: true },
  });
}

function heading3(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, color: HEADER_BLUE, size: 22 })],
    spacing: { before: 200, after: 60 },
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    children: [new TextRun({ text, size: 20, ...opts })],
    spacing: { before: 40, after: 40 },
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    children: [new TextRun({ text, size: 20 })],
    bullet: { level },
    spacing: { before: 30, after: 30 },
  });
}

function spacer() {
  return new Paragraph({ text: "", spacing: { before: 60, after: 60 } });
}

function cell(text, opts = {}) {
  const {
    bold = false,
    color = "000000",
    bg = ROW_ODD,
    width,
    shade = false,
  } = opts;
  return new TableCell({
    children: [
      new Paragraph({
        children: [new TextRun({ text: String(text), bold, color, size: 18 })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 30, after: 30 },
      }),
    ],
    shading: shade ? { type: ShadingType.CLEAR, fill: bg } : { type: ShadingType.CLEAR, fill: bg },
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    ...(width ? { width: { size: width, type: WidthType.PERCENTAGE } } : {}),
  });
}

function headerRow(cols) {
  return new TableRow({
    tableHeader: true,
    children: cols.map((c) =>
      new TableCell({
        children: [
          new Paragraph({
            children: [new TextRun({ text: c, bold: true, color: "FFFFFF", size: 18 })],
            alignment: AlignmentType.LEFT,
            spacing: { before: 60, after: 60 },
          }),
        ],
        shading: { type: ShadingType.CLEAR, fill: HEADER_BLUE },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
      })
    ),
  });
}

function dataRow(cells, isEven) {
  const bg = isEven ? ROW_EVEN : ROW_ODD;
  return new TableRow({
    children: cells.map((c) => {
      if (typeof c === "object" && c !== null && "text" in c) {
        return cell(c.text, { ...c, bg });
      }
      return cell(c, { bg });
    }),
  });
}

function makeTable(headers, rows) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      headerRow(headers),
      ...rows.map((r, i) => dataRow(r, i % 2 === 0)),
    ],
    borders: {
      top:          { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
      bottom:       { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
      left:         { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
      right:        { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
      insideH:      { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
      insideV:      { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" },
    },
  });
}

// ─── Cover Page ──────────────────────────────────────────────────────────────

const cover = [
  spacer(), spacer(), spacer(),
  new Paragraph({
    children: [new TextRun({ text: "EQUITY & INCOME RESEARCH ENGINE", bold: true, size: 28, color: BRAND_BLUE })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "─────────────────────────────────────────────", color: ACCENT_GOLD, size: 24 })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 80 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "Xetra Bond & Alternative Income ETF", bold: true, size: 40, color: BRAND_BLUE })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "Comprehensive Research Report", bold: true, size: 32, color: HEADER_BLUE })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 120 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "Coverage: Government | Corporate | High Yield | Inflation-Linked | EM | Alternatives", size: 22, color: "555555", italics: true })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 80 },
  }),
  spacer(), spacer(),
  new Paragraph({
    children: [new TextRun({ text: "Report Date: 7 March 2026", size: 22, color: "555555" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "Exchange Coverage: Deutsche Börse Xetra (Frankfurt)", size: 22, color: "555555" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
  }),
  new Paragraph({
    children: [new TextRun({ text: "Currency Base: EUR | Regulatory Framework: UCITS", size: 22, color: "555555" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
  }),
  spacer(), spacer(), spacer(),
  new Paragraph({
    children: [new TextRun({ text: "FOR INFORMATIONAL AND RESEARCH PURPOSES ONLY. NOT INVESTMENT ADVICE.", bold: true, size: 16, color: "888888" })],
    alignment: AlignmentType.CENTER,
  }),
];

// ─── Section 1 – ECB Macro Context ─────────────────────────────────────────

const ecbSection = [
  heading1("1. ECB Rate Environment & Macro Context (2025–2026)"),
  body(
    "The European Central Bank (ECB) commenced its rate-cutting cycle in June 2024, marking a pivotal shift after the aggressive hiking campaign that took the deposit facility rate to a peak of 4.00% in September 2023. By early 2026, the deposit rate has declined to approximately 2.50%–3.00%, with market consensus pricing further modest cuts through mid-2026."
  ),
  spacer(),
  heading2("1.1 Rate Trajectory"),
  makeTable(
    ["Milestone", "Deposit Rate", "Date / Period", "Key Driver"],
    [
      ["Peak rate",                "4.00%",          "Sep 2023",        "Combat Eurozone inflation (peak ~10%)"],
      ["First cut",                "3.75%",          "Jun 2024",        "Inflation returning toward 2% target"],
      ["Subsequent cuts",          "3.25% → 2.75%",  "H2 2024",         "Continued disinflation, slowing growth"],
      ["Estimated current (early 2026)", "~2.50%",   "Q1 2026",         "Soft Eurozone GDP, sub-3% inflation"],
      ["Market-implied terminal",  "~2.00%–2.25%",   "H2 2026 forecast","Neutral rate estimates converge ~2%"],
    ]
  ),
  spacer(),
  heading2("1.2 Impact on Bond ETF Prices"),
  bullet("Falling rates raise bond prices (inverse relationship): longer-duration ETFs benefit most from each cut."),
  bullet("The ECB cutting cycle creates a structural tailwind for investment-grade government and corporate bond ETFs."),
  bullet("Short-duration and floating-rate products see diminishing income yield as rates decline."),
  bullet("High-yield and EM bonds benefit from risk-on sentiment that typically accompanies accommodative policy, but credit risk remains idiosyncratic."),
  bullet("Inflation-linked bonds (TIPS-equivalents) face mixed dynamics: lower nominal rates help prices, but declining inflation reduces the inflation accrual component."),
  spacer(),
  heading2("1.3 Eurozone Economic Backdrop"),
  bullet("Eurozone GDP growth: subdued at ~0.8%–1.2% for 2025; modest recovery expected in 2026."),
  bullet("Core inflation: ~2.3%–2.7% in early 2026, converging toward ECB's 2% target."),
  bullet("Unemployment: stable at ~6%–6.5%, limiting wage-driven inflation pressure."),
  bullet("EUR/USD: range-bound near 1.05–1.10; relevant for USD-denominated EM/HY products held by EUR investors."),
  bullet("Credit spreads: investment-grade spreads tight (~70–100 bps over Bunds); HY spreads ~300–380 bps, near post-GFC tights."),
];

// ─── Section 2 – Government Bond ETFs ──────────────────────────────────────

const govtSection = [
  heading1("2. Government Bond ETFs on Xetra"),
  body(
    "Eurozone government bond ETFs provide diversified exposure to sovereign debt issued by member states (Germany, France, Italy, Spain, etc.), offering the bedrock of a fixed-income allocation for European investors. All products below are UCITS-compliant and listed on Deutsche Börse Xetra."
  ),
  spacer(),
  heading2("2.1 ETF Data Table – Government Bonds"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Duration", "Dist. / Acc", "Key Features"],
    [
      ["iShares Core Euro Govt Bond UCITS ETF",     "IEGA",  "IE00B4WXJJ64", "0.07%", "Bloomberg Euro Aggregate Govt",        "~8 yrs",  "Dist.", "Largest Euro govt ETF; ultra-low TER; broad maturity"],
      ["Xtrackers Eurozone Govt Bond UCITS ETF",    "DBXG",  "LU0643975591", "0.15%", "Bloomberg EZ Govt Bond Index",          "~8 yrs",  "Acc.",  "Accumulating; ESG overlay optional; Deutsche Bank lineage"],
      ["iShares Euro Govt Bond 7-10yr UCITS ETF",   "IBGM",  "IE00B1FZS806", "0.15%", "Bloomberg Euro Govt 7-10Y",             "~8.5 yrs","Dist.", "Targeted intermediate-long bucket; higher rate sensitivity"],
      ["Amundi Euro Govt Bond UCITS ETF",           "C3M",   "LU1681045370", "0.07%", "Bloomberg Euro Aggregate Govt",        "~8 yrs",  "Acc.",  "Competitive TER; full replication; Amundi scale"],
      ["iShares Euro Govt Bond 1-3yr UCITS ETF",    "IBGS",  "IE00B3VTMJ91", "0.15%", "Bloomberg Euro Govt Bond 1-3Y",         "~2 yrs",  "Dist.", "Low duration; capital preservation focus; lower yield"],
      ["Lyxor EuroMTS Global Govt Bond UCITS ETF",  "MTS",   "FR0010028860", "0.17%", "EuroMTS Global Index",                  "~8 yrs",  "Dist.", "French domicile; MTS liquidity-screened index"],
    ]
  ),
  spacer(),
  heading2("2.2 Spotlight: iShares Core Euro Govt Bond (IEGA)"),
  bullet("ISIN: IE00B4WXJJ64 | TER: 0.07% — one of the lowest-cost bond ETFs in Europe."),
  bullet("Tracks Bloomberg Euro Aggregate Government Bond Index; holds ~300+ bonds across all Eurozone sovereigns."),
  bullet("Country weights approximate GDP/issuance: Italy ~25%, France ~23%, Germany ~19%, Spain ~15%."),
  bullet("Current yield-to-maturity: approximately 3.0%–3.4% (early 2026, subject to rate moves)."),
  bullet("AUM: >EUR 10 billion; very high daily liquidity on Xetra; tight bid-ask spreads (~1–2 bps)."),
  bullet("Distribution: quarterly coupon payments; suitable for income-oriented investors."),
  spacer(),
  heading2("2.3 Pros & Cons – Government Bond ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "Highest credit quality (AAA–BBB rated sovereigns); ECB rate-cut tailwind for capital appreciation; very low TERs (0.07%–0.17%); deep Xetra liquidity; UCITS regulatory protection; EUR-denominated (no FX risk for Eurozone investors); reliable income stream."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "Country concentration risk (Italy's fiscal sustainability a perennial concern); longer-duration products sensitive to rate reversals; yields remain relatively low vs. credit/HY alternatives; modest spread between Germany and periphery can widen during risk-off episodes; no inflation protection."],
    ]
  ),
];

// ─── Section 3 – Corporate Bond ETFs ────────────────────────────────────────

const corpSection = [
  heading1("3. Corporate Bond ETFs on Xetra"),
  body(
    "Investment-grade EUR corporate bond ETFs track debt issued by European (and some global) companies rated BBB– or above. They offer a yield premium over government bonds (the 'credit spread') with generally manageable credit risk, making them a core allocation for income-seeking European investors."
  ),
  spacer(),
  heading2("3.1 ETF Data Table – Investment-Grade Corporate Bonds"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Avg. Duration", "Dist. / Acc", "Key Features"],
    [
      ["iShares Core EUR Corporate Bond UCITS ETF", "IEAC", "IE00B3F81R35", "0.20%", "Bloomberg EUR Corporate Bond",        "~5 yrs",  "Dist.", "EUR 8bn+ AUM; broadest EUR IG corp exposure; quarterly dist."],
      ["Xtrackers II EUR Corporate Bond UCITS ETF", "XBLC", "LU0478205379", "0.12%", "Bloomberg EUR Corporate Bond",        "~5 yrs",  "Acc.",  "Very competitive TER; accumulating; optimised sampling"],
      ["Amundi EUR Corporate Bond UCITS ETF",       "AFLE", "LU1681044902", "0.14%", "Bloomberg EUR Corporate Bond",        "~5 yrs",  "Acc.",  "Amundi scale; ESG-integrated version also available"],
      ["iShares EUR Short Duration Corp Bond ETF",  "SDIG", "IE00BCRY6557", "0.20%", "Bloomberg EUR Corp 1-5Y",             "~2.5 yrs","Dist.", "Reduced rate sensitivity; suitable for lower-duration tilt"],
      ["SPDR Bloomberg EUR Corporate Bond ETF",     "SYBC", "IE00B3T9LM79", "0.12%", "Bloomberg EUR Corporate Bond",        "~5 yrs",  "Dist.", "State Street offering; full replication; competitive cost"],
    ]
  ),
  spacer(),
  heading2("3.2 Spotlight: iShares Core EUR Corporate Bond (IEAC)"),
  bullet("ISIN: IE00B3F81R35 | TER: 0.20% | Domicile: Ireland (UCITS)."),
  bullet("Tracks Bloomberg EUR Corporate Bond Index: ~3,000+ bonds; sectors include financials (~40%), industrials (~35%), utilities (~15%)."),
  bullet("Yield-to-maturity: approximately 3.5%–4.0% in early 2026; spread over Bunds ~80–100 bps."),
  bullet("Credit quality: predominantly A and BBB rated; minimum rating BBB–; no HY exposure."),
  bullet("AUM: EUR 8–10 billion; highly liquid on Xetra; one of the most actively traded bond ETFs in Europe."),
  spacer(),
  heading2("3.3 Spotlight: Xtrackers II EUR Corporate Bond (XBLC)"),
  bullet("ISIN: LU0478205379 | TER: 0.12% — significantly cheaper than iShares equivalent."),
  bullet("Accumulating structure: suitable for investors in growth phase not requiring regular income."),
  bullet("Uses optimised sampling (not full replication) to manage the large universe efficiently."),
  bullet("Strong AUM base; DWS/Xtrackers brand; LSE and Xetra cross-listed."),
  spacer(),
  heading2("3.4 Pros & Cons – Corporate Bond ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "Higher yield than government bonds (80–120 bps credit spread); diversified exposure to hundreds/thousands of issuers; UCITS structure; ECB rate cuts reduce financing costs for corporates (positive credit quality signal); available in both distributing and accumulating structures."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "Credit spread widening risk during recessions or risk-off periods; financials sector dominance (~40%) creates sector concentration; higher TERs than government equivalents; less liquid underlying bonds mean ETF can trade at wider premium/discount in stressed markets; default risk (albeit low for IG)."],
    ]
  ),
];

// ─── Section 4 – High Yield ETFs ─────────────────────────────────────────────

const hySection = [
  heading1("4. High Yield Bond ETFs on Xetra"),
  body(
    "High yield (HY) bond ETFs offer substantially higher income than investment-grade alternatives by accepting exposure to sub-investment-grade (rated BB or below) corporate issuers. They occupy a risk/return space between investment-grade fixed income and equities."
  ),
  spacer(),
  heading2("4.1 ETF Data Table – High Yield Bonds"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Yield (approx.)", "Dist./Acc", "Key Features"],
    [
      ["Xtrackers II EUR High Yield Corp Bond ETF",    "XHYG/XHYA", "LU1109943388", "0.20%", "Bloomberg Pan-Euro HY ex-Fin",   "~4.7%",  "Both", "Largest EUR HY ETF; EUR-denominated; 1-week rebalancing"],
      ["iShares EUR High Yield Corp Bond UCITS ETF",   "IHYG",      "IE00B66F4759", "0.50%", "Markit iBoxx EUR HY Index",       "~5.0%",  "Dist.", "iShares flagship HY; quarterly distributions; very liquid"],
      ["Xtrackers USD High Yield Corp Bond ETF",       "XUHY",      "IE00BDR5HM97", "0.20%", "Bloomberg USD HY Corp Bond",     "~5.5%",  "Acc.",  "USD HY exposure; EUR-hedged class available; global issuers"],
      ["VanEck EM High Yield Bond UCITS ETF",          "HY3M",      "IE00BF541080", "0.40%", "ICE BofA Diversified EM HY",     "~6.5%",  "Dist.", "EM HY; highest yield; EM credit + FX risk exposure"],
      ["SPDR Bloomberg Euro HY Bond UCITS ETF",        "JNKE",      "IE00B6YX5D40", "0.40%", "Bloomberg Euro HY 2% Issuer Cap","~4.9%",  "Dist.", "Issuer-capped index; reduced single-issuer concentration"],
    ]
  ),
  spacer(),
  heading2("4.2 Spotlight: Xtrackers II EUR High Yield (XHYG/XHYA)"),
  bullet("ISIN: LU1109943388 | TER: 0.20% — one of the lowest-cost HY ETFs in Europe."),
  bullet("Tracks Bloomberg Pan-European High Yield ex-Financials Index; excludes financial sector HY (reduces subordinated debt complexity)."),
  bullet("Yield-to-maturity: ~4.71% in early 2026; credit spread over swap ~320–380 bps."),
  bullet("Two share classes: XHYG (distributing, EUR) and XHYA (accumulating, EUR); both listed on Xetra."),
  bullet("Portfolio: ~400 bonds; weighted average rating ~B+/BB–; average maturity ~4 years (shorter duration than IG)."),
  bullet("1-week rebalancing frequency provides more responsive index tracking than monthly competitors."),
  spacer(),
  heading2("4.3 Spotlight: Xtrackers USD High Yield (XUHY)"),
  bullet("ISIN: IE00BDR5HM97 | Ireland-domiciled UCITS; tracks Bloomberg USD High Yield Corporate Bond Index."),
  bullet("Access to the much larger USD HY market (~$1.5 trillion vs EUR HY ~$400 billion)."),
  bullet("EUR-hedged class available — important for EUR-based investors to eliminate FX drag."),
  bullet("Yield: ~5.5% (USD basis); EUR-hedged yield reduced by hedging cost (~0.5–1.0% currently)."),
  bullet("Higher average yield than EUR HY reflects USD market composition and historically wider spreads."),
  spacer(),
  heading2("4.4 Spotlight: VanEck EM High Yield Bond (HY3M)"),
  bullet("ISIN: IE00BF541080 | TER: 0.40% | Tracks ICE BofA Diversified EM HY Index."),
  bullet("Highest yield in category (~6.5%) reflecting combination of EM sovereign/credit risk + HY risk."),
  bullet("Geographic diversification across Asia, Latin America, EMEA emerging markets."),
  bullet("USD-denominated underlying; EUR investors exposed to EUR/USD FX risk unless hedged."),
  bullet("Suitable for sophisticated investors with explicit EM credit risk appetite and long time horizon."),
  spacer(),
  heading2("4.5 Pros & Cons – High Yield Bond ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "Significantly higher income yield (4.7%–6.5%); shorter duration than IG reduces rate sensitivity; risk-on sentiment from ECB easing supportive; diversification across many issuers vs individual bonds; liquid Xetra-listed access to illiquid underlying bonds; equity-like return potential in favourable credit cycles."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "Elevated credit/default risk — default rates can spike 5–10%+ in recessions; high correlation with equities (limited diversification benefit); spreads currently near post-GFC tights leaving limited compression upside; EUR HY market smaller and less liquid than USD; EM HY adds FX and political risk; TERs higher than IG/govt alternatives."],
    ]
  ),
];

// ─── Section 5 – Inflation-Linked Bond ETFs ──────────────────────────────────

const ilbSection = [
  heading1("5. Inflation-Linked Bond ETFs on Xetra"),
  body(
    "Inflation-linked bond ETFs (linkers) invest in sovereign debt whose principal and coupon payments are indexed to inflation measures (primarily the Eurozone HICP ex-tobacco for EUR linkers). They provide explicit protection against unexpected inflation, making them a valuable portfolio insurance component."
  ),
  spacer(),
  heading2("5.1 ETF Data Table – Inflation-Linked Bonds"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Real Yield (approx.)", "Dist./Acc", "Key Features"],
    [
      ["iShares € Inflation Linked Govt Bond ETF",    "IBCI", "IE00B0M62X26", "0.09%", "Bloomberg Euro Govt Inflation-Linked", "~0.3%–0.5% real", "Dist.", "Largest EUR linker ETF; Eurozone HICP-linked; long duration"],
      ["Amundi Euro Govt Inflation-Linked Bond ETF",  "E15H", "LU1650491282", "0.09%", "Bloomberg Euro Govt Inflation-Linked", "~0.3%–0.5% real", "Acc.",  "Accumulating; identical index to IBCI; excellent cost parity"],
      ["iShares Global Inflation Linked Govt Bond ETF EUR Hdg", "IGIL", "IE00BKPT2S34", "0.20%", "Bloomberg World Govt Inflation-Linked EUR Hdg", "~0.1%–0.3% real", "Acc.", "Global (US TIPS + UK + Europe); EUR-hedged; broader diversification"],
      ["Lyxor EUR 2-10Y Inflation Expectations ETF",  "INFL", "FR0011758085", "0.25%", "Markit EUR Breakeven Inflation",       "Breakeven play",  "Acc.",  "Breakeven inflation strategy; unique positioning; no govt credit risk"],
      ["Xtrackers II Global Inflation-Linked Bond EUR Hdg ETF", "XGIG", "LU0290358224", "0.25%", "Bloomberg World Govt Inflation-Linked EUR Hdg", "~0.1%–0.3% real", "Acc.", "DWS alternative to iShares global linker; EUR-hedged"],
    ]
  ),
  spacer(),
  heading2("5.2 Spotlight: iShares € Inflation Linked Govt Bond (IBCI)"),
  bullet("ISIN: IE00B0M62X26 | TER: 0.09% | Domicile: Ireland (UCITS)."),
  bullet("Tracks Bloomberg Euro Government Inflation-Linked Bond Index; holds ~30–40 linker issues from France (OATi), Germany (Bund€i), Italy (BTPei), Spain (BONOei)."),
  bullet("Real yield: approximately 0.3%–0.5% (early 2026); total return = real yield + actual HICP inflation."),
  bullet("Long effective duration (~12–15 years) — highly sensitive to real interest rate movements."),
  bullet("Best suited for investors with multi-year horizon seeking inflation insurance, not short-term traders."),
  bullet("Distributions: semi-annual, reflecting inflation accrual + coupon; AUM ~EUR 3–5 billion."),
  spacer(),
  heading2("5.3 Spotlight: iShares Global Inflation Linked EUR Hedged (IGIL)"),
  bullet("ISIN: IE00BKPT2S34 | TER: 0.20% | Accumulating."),
  bullet("Provides global inflation protection: US TIPS (~40%), UK Gilts Indexed (~15%), EUR linkers (~35%), other developed markets."),
  bullet("EUR-hedged: eliminates FX exposure from USD TIPS and GBP gilts — essential for EUR-based investors."),
  bullet("Inflation benchmarks: US CPI-U, UK RPI, Eurozone HICP — broader inflation exposure than EUR-only."),
  bullet("Useful for investors who want global inflation diversification but want to avoid currency risk."),
  spacer(),
  heading2("5.4 Pros & Cons – Inflation-Linked Bond ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "Direct hedge against unexpected inflation surprises; principal grows with inflation; sovereign credit quality (AAA-BBB); low TERs (0.09%–0.25%); valuable portfolio diversifier — real yield correlation differs from nominal bonds; EUR linkers hedged for Eurozone inflation specifically; ECB inflation-fighting credibility supports real yields."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "Very long duration (12–15 yrs) creates significant nominal rate risk; if inflation falls below expectations, underperform nominal bonds; deflation scenarios can reduce accrued inflation; real yields near zero/negative reduce absolute return potential; smaller, less liquid market than nominal government bonds; disinflationary trend in 2025–2026 reduces immediate appeal."],
    ]
  ),
];

// ─── Section 6 – Emerging Market Bond ETFs ───────────────────────────────────

const emSection = [
  heading1("6. Emerging Market Bond ETFs on Xetra"),
  body(
    "Emerging market bond ETFs provide access to sovereign and corporate debt from developing economies. They generally offer higher yields than developed market equivalents, reflecting a combination of sovereign credit risk, currency risk, liquidity risk, and political risk. Most Xetra-listed EM bond ETFs are USD-denominated at the underlying level with optional EUR-hedged share classes."
  ),
  spacer(),
  heading2("6.1 ETF Data Table – Emerging Market Bonds"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Yield (approx.)", "Dist./Acc", "Key Features"],
    [
      ["iShares JP Morgan EM Bond UCITS ETF",         "SEMB", "IE00B2NPKV68", "0.45%", "JPM EMBI Global Diversified",       "~5.5%",  "Dist.", "USD-denominated sovereign EM debt; flagship product; very liquid"],
      ["iShares EM Local Govt Bond UCITS ETF",        "SEML", "IE00B5M4WH52", "0.50%", "JPM GBI-EM Global Diversified",     "~5.8%",  "Dist.", "Local currency EM sovereign; higher yield; FX risk to local currencies"],
      ["Xtrackers II Emerging Markets Bond UCITS ETF","XEMB", "LU0321462953", "0.25%", "JPM EMBI Global Diversified",       "~5.5%",  "Acc.",  "Accumulating; lower TER than iShares; same index exposure"],
      ["VanEck EM High Yield Bond UCITS ETF",         "HY3M", "IE00BF541080", "0.40%", "ICE BofA Div. EM HY",              "~6.5%",  "Dist.", "EM HY corporates; highest yield; greater risk"],
      ["Amundi JP Morgan EM Bond UCITS ETF",          "JPEA", "LU1437016204", "0.20%", "JPM EMBI Global Diversified",       "~5.5%",  "Acc.",  "Best-in-class TER for EM hard currency sovereign; Amundi efficiency"],
    ]
  ),
  spacer(),
  heading2("6.2 Key Risk Factors for EM Bond ETFs"),
  bullet("Currency risk: USD-denominated EM bonds expose EUR investors to EUR/USD fluctuation. Local currency EM bonds additionally expose investors to 20+ EM currencies simultaneously."),
  bullet("Political and sovereign risk: EM sovereigns may restructure debt; country events (elections, sanctions, capital controls) can cause sharp price drops."),
  bullet("Liquidity: EM bonds are substantially less liquid than DM equivalents; ETFs may trade at wider bid-ask spreads in risk-off periods."),
  bullet("ECB context: Fed policy is more directly relevant than ECB for USD EM bonds; divergent Fed/ECB paths create additional complexity."),
  bullet("EM fundamentals (2025–2026): Many EM countries have improved fiscal positions; China slowdown remains key risk; higher-for-longer Fed rates historically negative for EM (but Fed also in easing mode)."),
  spacer(),
  heading2("6.3 Pros & Cons – Emerging Market Bond ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "High absolute yields (5.5%–6.5%+); diversification across 50+ countries; improving EM fundamentals in many regions; lower correlation to European credit cycles; ECB/Fed easing historically supportive for EM carry; local currency EM offers inflation protection in respective economies."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "FX risk is primary additional risk vs DM bonds; sovereign/political events can cause sharp drawdowns; liquidity dries up in risk-off markets; higher TERs (0.20%–0.50%); USD-denominated products subject to EUR/USD moves; Fed policy divergence from ECB creates uncertainty; requires more active monitoring than DM bond ETFs."],
    ]
  ),
];

// ─── Section 7 – Alternative Income ETFs ─────────────────────────────────────

const altSection = [
  heading1("7. Alternative Income ETFs (REITs & Infrastructure) on Xetra"),
  body(
    "Alternative income ETFs — covering listed real estate investment trusts (REITs) and listed infrastructure companies — offer equity-like growth combined with contractual income streams. These are particularly relevant in a declining rate environment where the yield premium over bonds contracts, boosting relative attractiveness."
  ),
  spacer(),
  heading2("7.1 ETF Data Table – Infrastructure ETFs"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Div. Yield (approx.)", "Dist./Acc", "Key Features"],
    [
      ["iShares Global Infrastructure UCITS ETF",    "IQQI",  "IE00B1FZS467", "0.65%", "FTSE Global Core Infrastructure",    "~3.0%–3.5%", "Dist.", "Global utilities, transport, energy infra; USD unhedged"],
      ["Xtrackers Global Infrastructure ESG ETF",    "XINF",  "IE00BYZNF849", "0.35%", "Solactive Global Infrastructure ESG","~2.5%–3.0%", "Acc.",  "ESG-screened; lower TER; accumulating; tilts toward green infra"],
      ["iShares Euro Total Market Growth Large ETF", "IQQW",  "IE00B4K6B022", "0.40%", "MSCI Europe Infrastructure NR",      "~2.8%–3.2%", "Acc.",  "European infrastructure focus; EUR base currency; no FX risk"],
      ["SPDR MSCI World Infrastructure ETF",         "WLDI",  "IE00BYZNFC08", "0.40%", "MSCI ACWI Infrastructure",           "~2.5%–3.0%", "Dist.", "World infrastructure; balanced DM coverage"],
    ]
  ),
  spacer(),
  heading2("7.2 ETF Data Table – Real Estate (REIT) ETFs"),
  makeTable(
    ["ETF Name", "Ticker", "ISIN", "TER", "Benchmark Index", "Div. Yield (approx.)", "Dist./Acc", "Key Features"],
    [
      ["iShares Developed Markets Property Yield ETF","DPYA",  "IE00B1FZS350", "0.59%", "FTSE EPRA/NAREIT Dev. Div. Yld +2%", "~3.5%–4.0%", "Dist.", "Global REIT exposure; 2% min yield screen; high income focus"],
      ["iShares European Property Yield UCITS ETF",  "IPRP",  "IE00B0M63284", "0.40%", "FTSE EPRA/NAREIT Europe Div. Yld",   "~3.5%–4.5%", "Dist.", "European REITs only; EUR-denominated; no FX risk for EUR investors"],
      ["Xtrackers FTSE Developed Europe Real Estate ETF","XREA","LU0489336798","0.33%", "FTSE Developed Europe Real Estate",   "~3.0%–4.0%", "Acc.",  "European RE accumulating; lower TER; DWS brand"],
      ["Amundi FTSE EPRA Europe Real Estate UCITS",  "EPRE",  "LU1812091194", "0.25%", "FTSE EPRA/NAREIT Europe NR",          "~3.0%–3.8%", "Acc.",  "Lowest TER in European REIT space; accumulating"],
      ["VanEck Global Real Estate UCITS ETF",        "TRET",  "NL0009690239", "0.25%", "GPR Global 100 Index",                "~3.0%–4.0%", "Dist.", "Concentrated 100 largest global REITs; equal-weight tilt"],
    ]
  ),
  spacer(),
  heading2("7.3 Spotlight: iShares Global Infrastructure (IQQI)"),
  bullet("ISIN: IE00B1FZS467 | TER: 0.65% | Distributing | Xetra-listed."),
  bullet("Tracks FTSE Global Core Infrastructure 50/50 Index: 50% utilities, 50% transportation/energy/social infra."),
  bullet("Geographic split: US ~40%, Europe ~25%, Canada ~12%, Australia ~8%, Asia-Pacific ~10%."),
  bullet("Top holdings: NextEra Energy, Enbridge, National Grid, Transurban, American Tower."),
  bullet("Income characteristics: regulated assets with long-term contracts; dividends typically inflation-linked."),
  bullet("Rate sensitivity: infrastructure equities trade like 'long-duration equity bonds'; declining ECB rates positive."),
  spacer(),
  heading2("7.4 Spotlight: iShares Developed Markets Property Yield (DPYA)"),
  bullet("ISIN: IE00B1FZS350 | TER: 0.59% | Distributing | UCITS-compliant."),
  bullet("Requires constituent REITs to forecast minimum 2% dividend yield — income-quality screen."),
  bullet("Exposure: US REITs ~55%, Europe ~25%, Asia-Pacific ~15%, Canada ~5%."),
  bullet("Subsectors: residential, industrial/logistics, retail, office, data centres, healthcare."),
  bullet("Rate environment: 2021–2023 rate hikes severely depressed REIT valuations; 2024–2026 cutting cycle represents significant valuation recovery catalyst."),
  bullet("Dividend yield: ~3.5%–4.0%; meaningful premium to government bond yields (spread over Bunds ~100–150 bps)."),
  spacer(),
  heading2("7.5 Pros & Cons – Alternative Income ETFs"),
  makeTable(
    ["", "Detail"],
    [
      [{ text: "PROS", bold: true, color: "1A5E20" }, "Equity-like upside + income stream; inflation-linked revenues (infrastructure contracts, REIT rents often indexed); significant valuation recovery potential as ECB cuts rates (rate hikes 2022–2023 caused severe REIT/infra de-rating); portfolio diversification vs pure bond or equity exposure; attractive dividend yields (3%–4.5%); listed/liquid access to illiquid underlying assets."],
      [{ text: "CONS", bold: true, color: "B71C1C" }, "Higher equity-like volatility than bond ETFs; real estate sensitive to vacancy/rent growth cycles; infrastructure faces regulatory risk and political risk (price controls); USD-unhedged global products expose EUR investors to FX risk; TERs are highest in this peer group (0.25%–0.65%); real estate valuations still adjusting to post-COVID office/retail structural shifts; sector concentration in certain geographies."],
    ]
  ),
];

// ─── Section 8 – Comparative Analysis ───────────────────────────────────────

const compSection = [
  heading1("8. Cross-Category Comparative Analysis"),
  spacer(),
  heading2("8.1 Yield vs. Risk Spectrum"),
  makeTable(
    ["Category", "Approx. Yield (early 2026)", "Credit Risk", "Duration Risk", "FX Risk", "Liquidity", "TER Range"],
    [
      ["Govt Bonds (Eurozone)", "3.0%–3.4%", "Very Low",   "High (7–10 yr)", "None",   "Very High", "0.07%–0.17%"],
      ["Corp Bonds (IG EUR)",   "3.5%–4.0%", "Low–Med.",   "Medium (5 yr)",  "None",   "High",      "0.12%–0.20%"],
      ["High Yield (EUR)",      "4.7%–5.0%", "Medium–High","Low (3–4 yr)",   "None",   "Medium",    "0.20%–0.50%"],
      ["High Yield (USD)",      "5.5%–6.0%", "Medium–High","Low (3–4 yr)",   "Yes*",   "Medium",    "0.20%–0.40%"],
      ["Inflation-Linked (EUR)","Real 0.3%–0.5%+inf.", "Low", "Very High (12–15 yr)", "None", "Medium–High", "0.09%–0.25%"],
      ["EM Bonds (USD Hard)",   "5.5%–6.0%", "Medium",     "Medium (6–8 yr)","Yes*",   "Medium",    "0.20%–0.50%"],
      ["Infrastructure ETFs",   "2.5%–3.5%", "Equity-like","Equity-like",    "Yes*",   "High",      "0.35%–0.65%"],
      ["REIT ETFs",             "3.0%–4.5%", "Equity-like","Equity-like",    "Yes*",   "High",      "0.25%–0.59%"],
    ]
  ),
  body("*EUR-hedged share classes available for most USD-exposed products; hedging reduces yield by ~0.5–1.0%.", { italics: true, color: "555555" }),
  spacer(),
  heading2("8.2 ECB Rate Cut Sensitivity by Category"),
  makeTable(
    ["Category", "Rate Cut Beneficiary?", "Mechanism", "Magnitude of Benefit"],
    [
      ["Govt Bonds (long)",     "Strong YES",   "Bond prices rise as discount rates fall; duration amplifies effect", "High — 7–10yr duration means ~7–10% price gain per 100bps cut"],
      ["Corp Bonds (IG)",       "Yes",          "Both rate component and spread compression as credit conditions ease","Medium-High — ~5% per 100bps"],
      ["High Yield",            "Yes (indirect)","Risk-on sentiment; lower refinancing cost for HY issuers; spread narrowing", "Medium — shorter duration limits direct price gain"],
      ["Inflation-Linked",      "Mixed",        "Lower nominal rates help; but disinflationary cuts reduce inflation accrual","Mixed — real rate sensitivity offsets nominal rate benefit"],
      ["EM Bonds",              "Moderate Yes", "Dollar weakens when rates fall (positive for EM); improved risk appetite", "Moderate — ECB less relevant than Fed for USD EM products"],
      ["Infrastructure",        "Strong YES",   "Rate-sensitive equity valuation; DCF value rises; refinancing cost falls","High — REITs/Infra massively de-rated in 2022–2023; recovery potential"],
      ["REITs",                 "Strong YES",   "Same as infrastructure; rental income yield premium widens/compresses vs bonds","High — significant recovery upside from 2022–2023 lows"],
    ]
  ),
  spacer(),
  heading2("8.3 Portfolio Construction Considerations for European/Xetra Investors"),
  bullet("Core Fixed Income: IEGA (govt) + IEAC or XBLC (IG corporate) form the bedrock — low TER, high liquidity, EUR-denominated, no FX risk."),
  bullet("Income Enhancement: XHYG (EUR HY) can be added for higher yield with limited FX risk; size carefully given credit risk."),
  bullet("Inflation Hedge: IBCI or E15H provide insurance against inflation rebounds; consider holding 10–20% of fixed income allocation."),
  bullet("Global Diversification: XUHY (USD HY, EUR-hedged) and EM bond ETFs add geographic diversification but require FX management."),
  bullet("Alternative Income: IPRP (European REITs) or XINF (global infra, ESG) offer income + inflation linkage + ECB easing upside with equity-like growth potential."),
  bullet("Tax efficiency: Accumulating ETFs (XBLC, XHYA, E15H, XINF) preferred in jurisdictions taxing dividends; distributing ETFs preferred where capital gains taxed at lower rates."),
  bullet("Xetra advantages: tight spreads, EUR settlement (TARGET2), high institutional liquidity, strong UCITS regulatory framework, easy access to European and global indices."),
];

// ─── Section 9 – Sample Model Portfolios ────────────────────────────────────

const modelSection = [
  heading1("9. Indicative Model Portfolio Allocations"),
  body("The following are illustrative allocations only. These are not personalised investment advice. Actual allocation should reflect individual risk tolerance, tax situation, and investment horizon."),
  spacer(),
  heading2("9.1 Conservative Income Portfolio (Low Risk)"),
  makeTable(
    ["ETF", "Ticker", "Allocation", "Rationale"],
    [
      ["iShares Core Euro Govt Bond",          "IEGA",  "40%", "Core rate exposure; ECB cut tailwind; ultra-low TER"],
      ["iShares Core EUR Corporate Bond",      "IEAC",  "30%", "Yield pickup over govt; IG quality; EUR-denominated"],
      ["iShares € Inflation Linked Govt Bond", "IBCI",  "15%", "Inflation insurance; real yield component"],
      ["iShares European Property Yield",      "IPRP",  "10%", "Higher dividend yield; ECB rate-cut recovery play"],
      ["Cash / Money Market ETF",              "—",     "5%",  "Liquidity buffer; parking excess cash at ~2.5% ECB rate"],
    ]
  ),
  body("Indicative portfolio yield: ~3.2%–3.8% | Duration: ~7 years | Currency risk: minimal", { italics: true, color: "555555" }),
  spacer(),
  heading2("9.2 Balanced Income Portfolio (Medium Risk)"),
  makeTable(
    ["ETF", "Ticker", "Allocation", "Rationale"],
    [
      ["iShares Core Euro Govt Bond",          "IEGA",  "25%", "Core anchor; high liquidity; rate cut beneficiary"],
      ["Xtrackers II EUR Corporate Bond",      "XBLC",  "20%", "IG credit spread; low TER; accumulating"],
      ["Xtrackers II EUR High Yield Corp",     "XHYG",  "15%", "Higher yield; EUR HY; ECB easing supports credit"],
      ["Amundi Euro Govt Inflation-Linked",    "E15H",  "10%", "Inflation hedge; accumulating structure"],
      ["iShares JP Morgan EM Bond",            "SEMB",  "10%", "EM yield premium; diversification"],
      ["iShares Global Infrastructure",        "IQQI",  "10%", "Infrastructure income; long-term contracted revenues"],
      ["iShares Developed Mkts Property Yield","DPYA",  "10%", "Global REIT dividend income; rate recovery upside"],
    ]
  ),
  body("Indicative portfolio yield: ~4.0%–4.8% | Duration: ~5–6 years | Currency risk: moderate (partially USD-exposed)", { italics: true, color: "555555" }),
  spacer(),
  heading2("9.3 High Income Portfolio (Higher Risk)"),
  makeTable(
    ["ETF", "Ticker", "Allocation", "Rationale"],
    [
      ["iShares Core EUR Corporate Bond",      "IEAC",  "15%", "Quality anchor in high-income portfolio"],
      ["Xtrackers II EUR High Yield Corp",     "XHYG",  "25%", "Core HY position; EUR-denominated; highest allocation"],
      ["Xtrackers USD High Yield Corp Bond",   "XUHY",  "15%", "USD HY diversification; higher yield; EUR-hedged class"],
      ["VanEck EM High Yield Bond",            "HY3M",  "15%", "EM HY; highest yielding position; high risk"],
      ["iShares JP Morgan EM Bond",            "SEMB",  "10%", "EM sovereign grade exposure alongside HY"],
      ["iShares Developed Mkts Property Yield","DPYA",  "10%", "REIT income; inflation linkage"],
      ["iShares Global Infrastructure",        "IQQI",  "10%", "Infrastructure contractual income"],
    ]
  ),
  body("Indicative portfolio yield: ~5.2%–6.0% | Duration: ~4–5 years | Currency risk: higher (USD exposure)", { italics: true, color: "555555" }),
];

// ─── Section 10 – Key Risks & Disclaimer ────────────────────────────────────

const riskSection = [
  heading1("10. Key Risks & Investment Considerations"),
  spacer(),
  heading2("10.1 Market & Rate Risk"),
  bullet("Interest rate risk: all fixed income ETFs lose value if yields rise unexpectedly. Longer duration = greater sensitivity."),
  bullet("If inflation re-accelerates, the ECB could pause or reverse cuts, causing broad fixed income losses."),
  bullet("Credit spread widening: economic deterioration causes corporate and HY spreads to widen, reducing prices."),
  spacer(),
  heading2("10.2 Currency Risk"),
  bullet("EUR investors in USD-denominated products face EUR/USD risk; hedged share classes mitigate but don't eliminate this."),
  bullet("Hedging costs currently ~0.5%–1.0% per annum, reflecting interest rate differentials; these change over time."),
  bullet("EM local currency bonds expose investors to 20+ currencies simultaneously — highest FX complexity."),
  spacer(),
  heading2("10.3 Liquidity & Tracking Risk"),
  bullet("ETF liquidity on Xetra is generally excellent, but bid-ask spreads widen in stressed market conditions."),
  bullet("Premium/discount to NAV can emerge; use limit orders rather than market orders for larger trades."),
  bullet("Sampling-based ETFs (vs full replication) may introduce slight tracking differences vs the index."),
  spacer(),
  heading2("10.4 Regulatory & Structural Considerations"),
  bullet("All ETFs reviewed are UCITS-compliant — highest European regulatory standard; eligible for most EU investment accounts."),
  bullet("UCITS provides investor protections: segregation of assets, counterparty limits on derivatives, redemption rights."),
  bullet("Synthetic (swap-based) ETFs carry counterparty risk — physical replication preferred where available."),
  bullet("German investors: Teilfreistellung rules apply — bond ETFs have 0% exemption; equity ETFs 30%; mixed ETFs 15%."),
  spacer(),
  heading2("10.5 ESG Considerations"),
  bullet("ESG-screened variants are available for most major categories (e.g., XINF for infrastructure)."),
  bullet("ESG screening may exclude high-yield issuers in energy/tobacco/weapons sectors, affecting yield profiles."),
  bullet("EU Sustainable Finance Disclosure Regulation (SFDR) Article 8/9 classification available on many products."),
  spacer(),
  new Paragraph({
    children: [
      new TextRun({
        text: "DISCLAIMER: This report is prepared for informational and research purposes only. It does not constitute investment advice, a solicitation, or an offer to buy or sell any financial instrument. Past performance is not indicative of future results. All yield and price data are approximate and subject to market change. Investors should conduct their own due diligence and consult a regulated financial adviser before making investment decisions. ETF data sourced from publicly available information as of Q1 2026.",
        size: 16,
        color: "666666",
        italics: true,
      }),
    ],
    spacing: { before: 200, after: 100 },
  }),
];

// ─── Assemble Document ───────────────────────────────────────────────────────

const doc = new Document({
  creator: "Equity Research Engine",
  title: "Xetra Bond & Alternative Income ETF Research Report",
  description: "Comprehensive bond and alternative income ETF analysis for Xetra-listed products",
  styles: {
    default: {
      document: {
        run: { font: "Calibri", size: 20 },
      },
    },
    paragraphStyles: [
      {
        id: "Heading1",
        name: "Heading 1",
        run: { bold: true, color: BRAND_BLUE, size: 32, font: "Calibri" },
        paragraph: { spacing: { before: 400, after: 160 } },
      },
      {
        id: "Heading2",
        name: "Heading 2",
        run: { bold: true, color: HEADER_BLUE, size: 26, font: "Calibri" },
        paragraph: { spacing: { before: 280, after: 100 } },
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          margin: {
            top:    convertInchesToTwip(1.0),
            bottom: convertInchesToTwip(1.0),
            left:   convertInchesToTwip(1.0),
            right:  convertInchesToTwip(1.0),
          },
        },
      },
      children: [
        ...cover,
        ...ecbSection,
        ...govtSection,
        ...corpSection,
        ...hySection,
        ...ilbSection,
        ...emSection,
        ...altSection,
        ...compSection,
        ...modelSection,
        ...riskSection,
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync("Xetra_Bond_ETF_Research_Report.docx", buffer);
  console.log("Report generated: Xetra_Bond_ETF_Research_Report.docx");
});

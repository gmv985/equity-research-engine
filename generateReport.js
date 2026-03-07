const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  AlignmentType,
  ShadingType,
  PageBreak,
  PageOrientation,
  Header,
  Footer,
} = require("docx");
const fs = require("fs");
const etfData = require("./etfData");

// ─────────────────────────────────────────────
// Colour palette
// ─────────────────────────────────────────────
const COLORS = {
  darkBlue: "1B3A6B",
  midBlue: "2E5FA3",
  lightBlue: "D9E5F5",
  accentGold: "C9A84C",
  tableHeader: "1B3A6B",
  tableAlt: "EFF4FB",
  white: "FFFFFF",
  darkGray: "333333",
  midGray: "666666",
  lightGray: "F5F5F5",
  borderGray: "CCCCCC",
};

// ─────────────────────────────────────────────
// Helper: plain paragraph
// ─────────────────────────────────────────────
function para(text, opts = {}) {
  const {
    bold = false,
    italic = false,
    size = 20,
    color = COLORS.darkGray,
    spacing = 120,
    align = AlignmentType.LEFT,
    indent = 0,
  } = opts;
  return new Paragraph({
    alignment: align,
    indent: indent ? { left: indent } : undefined,
    spacing: { after: spacing },
    children: [
      new TextRun({
        text,
        bold,
        italics: italic,
        size,
        color,
        font: "Calibri",
      }),
    ],
  });
}

// ─────────────────────────────────────────────
// Helper: section heading (H2 style)
// ─────────────────────────────────────────────
function sectionHeading(text) {
  return new Paragraph({
    spacing: { before: 300, after: 150 },
    children: [
      new TextRun({
        text,
        bold: true,
        size: 28,
        color: COLORS.midBlue,
        font: "Calibri",
      }),
    ],
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 8, color: COLORS.accentGold },
    },
  });
}

// ─────────────────────────────────────────────
// Helper: category heading (H3 style)
// ─────────────────────────────────────────────
function categoryHeading(text) {
  return new Paragraph({
    spacing: { before: 240, after: 100 },
    children: [
      new TextRun({
        text,
        bold: true,
        size: 24,
        color: COLORS.darkBlue,
        font: "Calibri",
      }),
    ],
  });
}

// ─────────────────────────────────────────────
// Helper: bullet point
// ─────────────────────────────────────────────
function bullet(text, isGreen = false) {
  return new Paragraph({
    spacing: { after: 60 },
    indent: { left: 360, hanging: 180 },
    children: [
      new TextRun({
        text: `• ${text}`,
        size: 19,
        color: isGreen ? "2E7D32" : COLORS.darkGray,
        font: "Calibri",
      }),
    ],
  });
}

// ─────────────────────────────────────────────
// Helper: table cell
// ─────────────────────────────────────────────
function cell(text, opts = {}) {
  const {
    bold = false,
    color = COLORS.darkGray,
    bg = COLORS.white,
    width,
    align = AlignmentType.LEFT,
    size = 18,
  } = opts;
  return new TableCell({
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    shading: { type: ShadingType.SOLID, color: bg, fill: bg },
    margins: { top: 60, bottom: 60, left: 120, right: 120 },
    children: [
      new Paragraph({
        alignment: align,
        children: [
          new TextRun({ text: String(text ?? "—"), bold, size, color, font: "Calibri" }),
        ],
      }),
    ],
  });
}

// ─────────────────────────────────────────────
// ETF detail table per category
// ─────────────────────────────────────────────
function buildEtfTable(etfs, hasYield = false) {
  const headers = ["ETF Name", "Ticker", "ISIN", "Provider", "TER", "AUM", "Yield / Div.", "Notes"];
  const colWidths = [2200, 900, 1600, 1400, 700, 1000, 1000, 2500];

  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) =>
      cell(h, {
        bold: true,
        bg: COLORS.tableHeader,
        color: COLORS.white,
        width: colWidths[i],
        size: 17,
      })
    ),
  });

  const dataRows = etfs.map((etf, idx) => {
    const yieldVal = etf.yieldToMaturity || etf.dividendYield || "—";
    const bg = idx % 2 === 0 ? COLORS.white : COLORS.tableAlt;
    return new TableRow({
      children: [
        cell(etf.name, { bg, size: 17 }),
        cell(etf.ticker, { bg, bold: true, color: COLORS.midBlue, size: 17 }),
        cell(etf.isin, { bg, size: 16 }),
        cell(etf.provider, { bg, size: 17 }),
        cell(etf.ter, { bg, align: AlignmentType.CENTER, size: 17 }),
        cell(etf.aum, { bg, align: AlignmentType.CENTER, size: 17 }),
        cell(yieldVal, { bg, align: AlignmentType.CENTER, size: 17 }),
        cell(etf.notes, { bg, size: 16, color: COLORS.midGray }),
      ],
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows],
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      insideH: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
      insideV: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
    },
  });
}

// ─────────────────────────────────────────────
// Sample portfolio table
// ─────────────────────────────────────────────
function buildPortfolioTable(portfolio) {
  const headers = ["Asset Category", "Ticker", "Weight"];
  const colWidths = [4000, 1500, 1500];

  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) =>
      cell(h, {
        bold: true,
        bg: COLORS.midBlue,
        color: COLORS.white,
        width: colWidths[i],
        size: 18,
      })
    ),
  });

  const dataRows = portfolio.allocations.map((a, idx) => {
    const bg = idx % 2 === 0 ? COLORS.white : COLORS.lightBlue;
    return new TableRow({
      children: [
        cell(a.category, { bg }),
        cell(a.ticker, { bg, bold: true, color: COLORS.midBlue }),
        cell(a.weight, { bg, align: AlignmentType.CENTER }),
      ],
    });
  });

  return new Table({
    width: { size: 55, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows],
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      insideH: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
      insideV: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
    },
  });
}

// ─────────────────────────────────────────────
// Build investment considerations table
// ─────────────────────────────────────────────
function buildConsiderationsTable(items) {
  const headerRow = new TableRow({
    tableHeader: true,
    children: [
      cell("Topic", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, width: 2000, size: 18 }),
      cell("Key Consideration", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, size: 18 }),
    ],
  });

  const dataRows = items.map((item, idx) => {
    const bg = idx % 2 === 0 ? COLORS.white : COLORS.tableAlt;
    return new TableRow({
      children: [
        cell(item.topic, { bg, bold: true, color: COLORS.midBlue, width: 2000 }),
        cell(item.detail, { bg }),
      ],
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows],
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
      insideH: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
      insideV: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
    },
  });
}

// ─────────────────────────────────────────────
// Spacer paragraph
// ─────────────────────────────────────────────
function spacer(pts = 200) {
  return new Paragraph({ spacing: { after: pts }, children: [] });
}

// ─────────────────────────────────────────────
// Main document builder
// ─────────────────────────────────────────────
async function buildDocument() {
  const d = etfData;
  const sections = [];

  // ── Title Page ──────────────────────────────
  const titleSection = {
    properties: {},
    children: [
      spacer(600),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 100 },
        children: [
          new TextRun({
            text: "EQUITY RESEARCH ENGINE",
            bold: true,
            size: 18,
            color: COLORS.accentGold,
            font: "Calibri",
            allCaps: true,
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 200 },
        border: {
          bottom: { style: BorderStyle.SINGLE, size: 12, color: COLORS.accentGold },
        },
        children: [
          new TextRun({
            text: "Bond & Alternative Income ETFs on Xetra",
            bold: true,
            size: 52,
            color: COLORS.darkBlue,
            font: "Calibri",
          }),
        ],
      }),
      spacer(100),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: "A Comprehensive Research Report for European Investors",
            italic: true,
            size: 26,
            color: COLORS.midBlue,
            font: "Calibri",
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: `Research Date: ${d.reportDate}`,
            size: 22,
            color: COLORS.midGray,
            font: "Calibri",
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: `Exchange: ${d.exchangeInfo.name} — ${d.exchangeInfo.operator}`,
            size: 22,
            color: COLORS.midGray,
            font: "Calibri",
          }),
        ],
      }),
      spacer(400),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "─────────────────────────────────────────",
            color: COLORS.accentGold,
            font: "Calibri",
            size: 22,
          }),
        ],
      }),
      spacer(200),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: "DISCLAIMER",
            bold: true,
            size: 20,
            color: COLORS.midBlue,
            font: "Calibri",
            allCaps: true,
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: "This report is produced for informational and research purposes only. It does not constitute financial advice, a solicitation,",
            size: 17,
            italic: true,
            color: COLORS.midGray,
            font: "Calibri",
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: "or an offer to buy or sell any financial instrument. Past performance is not indicative of future results.",
            size: 17,
            italic: true,
            color: COLORS.midGray,
            font: "Calibri",
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            text: "All data sourced from publicly available ETF provider disclosures and exchange data as of the research date.",
            size: 17,
            italic: true,
            color: COLORS.midGray,
            font: "Calibri",
          }),
        ],
      }),
    ],
  };
  sections.push(titleSection);

  // ── Main Content Section ─────────────────────
  const bodyChildren = [];

  // 1. Executive Summary
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 0, after: 200 },
      children: [
        new TextRun({
          text: "1. Executive Summary",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    }),
    para(
      `${d.exchangeInfo.name} (${d.exchangeInfo.operator}) — ${d.exchangeInfo.segment} — is Europe's premier ETF trading venue. ${d.exchangeInfo.description}`,
      { size: 20 }
    ),
    para(
      `This report surveys the fixed-income and alternative income ETF landscape available to investors on Xetra as of ${d.reportDate}. Coverage spans ${d.categories.length} distinct ETF categories across the risk-return spectrum — from ultra-safe government bond funds through to high-yield and equity-income alternatives. European fixed-income ETF flows in early 2026 have been strong: ${d.macroContext.fixedIncomeFlows2026W3}`,
      { size: 20 }
    ),
    spacer(100)
  );

  // Macro context box
  bodyChildren.push(
    sectionHeading("Macroeconomic Context: ECB Rate Environment (March 2026)"),
    para(`ECB Deposit Rate (current): ${d.macroContext.ecbDepositRate}`, { bold: true, size: 20 }),
    para(`Rate Direction: ${d.macroContext.rateDirection}`, { size: 20 }),
    para(`Peak Rate: ${d.macroContext.peakRate} | Rate-cutting started: ${d.macroContext.rateAtCutStart}`, { size: 20 }),
    para(`Market-implied Terminal Rate: ${d.macroContext.terminalRateMarket}`, { size: 20 }),
    para(`Eurozone Inflation: ${d.macroContext.eurInflation2025} (2025) → ${d.macroContext.eurInflation2026proj} (2026 proj.) → ${d.macroContext.eurInflation2027proj} (2027 proj.)`, { size: 20 }),
    para(`GDP Growth: ${d.macroContext.gdpGrowth2025}`, { size: 20 }),
    para(`Yield Curve: ${d.macroContext.yieldCurve}`, { size: 20 }),
    spacer(60),
    para(d.macroContext.outlook, { size: 20, italic: true, color: COLORS.midBlue }),
    para(`Key Risk: ${d.macroContext.keyRisk}`, { size: 19, color: "C62828", italic: true }),
    spacer(150)
  );

  // 2. ETF Categories
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 200, after: 200 },
      children: [
        new TextRun({
          text: "2. ETF Category Analysis",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    })
  );

  d.categories.forEach((cat, catIdx) => {
    bodyChildren.push(
      sectionHeading(`2.${catIdx + 1}  ${cat.name}`),
      para(cat.description, { size: 20 }),
      para(`Typical Yield Range: ${cat.typicalYieldRange}`, {
        bold: true,
        color: COLORS.midBlue,
        size: 20,
      }),
      spacer(80)
    );

    // Pros
    bodyChildren.push(para("Advantages:", { bold: true, size: 19, color: "2E7D32" }));
    cat.pros.forEach((p) => bodyChildren.push(bullet(p, true)));
    bodyChildren.push(spacer(60));

    // Cons
    bodyChildren.push(para("Risks & Limitations:", { bold: true, size: 19, color: "C62828" }));
    cat.cons.forEach((c) => bodyChildren.push(bullet(c)));
    bodyChildren.push(spacer(100));

    // ETF table
    bodyChildren.push(categoryHeading(`Selected Xetra-Listed ETFs — ${cat.name}`));
    bodyChildren.push(buildEtfTable(cat.etfs));
    bodyChildren.push(spacer(200));
  });

  // 3. Investment Considerations
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 200, after: 200 },
      children: [
        new TextRun({
          text: "3. Key Investment Considerations for Xetra Investors",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    }),
    buildConsiderationsTable(d.investmentConsiderations),
    spacer(200)
  );

  // 4. Sample Portfolios
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 200, after: 200 },
      children: [
        new TextRun({
          text: "4. Sample Income Portfolio Constructions",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    }),
    para(
      "The following model portfolios illustrate how investors might combine Xetra-listed ETFs across the income spectrum to meet different risk-return objectives. These are illustrative only and do not constitute investment advice.",
      { size: 20, italic: true }
    ),
    spacer(100)
  );

  d.samplePortfolios.forEach((port) => {
    bodyChildren.push(
      sectionHeading(port.name),
      para(port.description, { size: 20 }),
      para(`Estimated Blended Yield: ${port.estimatedYield}`, {
        bold: true,
        color: COLORS.accentGold,
        size: 20,
      }),
      spacer(80),
      buildPortfolioTable(port),
      spacer(200)
    );
  });

  // 5. Provider Matrix
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 200, after: 200 },
      children: [
        new TextRun({
          text: "5. ETF Provider Overview",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    })
  );

  // Build provider table
  const providerHeaderRow = new TableRow({
    tableHeader: true,
    children: [
      cell("Provider", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, width: 1800, size: 18 }),
      cell("Market Position", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, width: 1800, size: 18 }),
      cell("Strengths on Xetra", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, size: 18 }),
      cell("Key Fixed Income & Income ETFs", { bold: true, bg: COLORS.tableHeader, color: COLORS.white, size: 18 }),
    ],
  });
  const providerRows = d.providerMatrix.map((p, idx) => {
    const bg = idx % 2 === 0 ? COLORS.white : COLORS.tableAlt;
    return new TableRow({
      children: [
        cell(p.provider, { bg, bold: true, color: COLORS.midBlue, width: 1800 }),
        cell(p.marketShare, { bg, size: 17, width: 1800 }),
        cell(p.strengths, { bg, size: 17 }),
        cell(p.keyETFs, { bg, size: 16, color: COLORS.midGray }),
      ],
    });
  });
  bodyChildren.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [providerHeaderRow, ...providerRows],
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
        left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
        right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.borderGray },
        insideH: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
        insideV: { style: BorderStyle.SINGLE, size: 2, color: COLORS.borderGray },
      },
    }),
    spacer(200)
  );

  // 6. Disclaimer
  bodyChildren.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 200, after: 150 },
      children: [
        new TextRun({
          text: "6. Full Disclaimer & Important Information",
          bold: true,
          size: 36,
          color: COLORS.darkBlue,
          font: "Calibri",
        }),
      ],
    }),
    para(
      "This report has been produced by the Equity Research Engine for informational and educational purposes only. Nothing contained in this document should be construed as financial advice, a recommendation, solicitation, or offer to buy or sell any security or financial instrument.",
      { size: 19 }
    ),
    para(
      "ETF data including TERs, AUM figures, ISINs, yield estimates, and index references are sourced from publicly available disclosures from ETF providers (iShares/BlackRock, Xtrackers/DWS, Amundi, Vanguard, SPDR/State Street, VanEck) and exchange data as of the research date. These figures are subject to change. Investors should verify current data directly with the ETF provider or a regulated financial adviser.",
      { size: 19 }
    ),
    para(
      "Past performance of any ETF or asset class referenced in this document is not a reliable indicator of future performance. The value of investments can fall as well as rise, and investors may receive back less than they invested. Currency movements may cause the value of investments to increase or decrease.",
      { size: 19 }
    ),
    para(
      "All ETFs referenced are UCITS-compliant products listed on Xetra. Xetra is a regulated market operated by Deutsche Börse AG. UCITS funds are subject to EU Directive 2009/65/EC.",
      { size: 19 }
    )
  );

  sections.push({ properties: {}, children: bodyChildren });

  // ── Assemble Document ───────────────────────
  const doc = new Document({
    creator: "Equity Research Engine",
    title: "Bond & Alternative Income ETFs on Xetra",
    description: "Comprehensive research report on fixed income and alternative income ETFs listed on the Xetra exchange",
    sections,
    styles: {
      default: {
        document: {
          run: { font: "Calibri", size: 20, color: COLORS.darkGray },
        },
      },
    },
  });

  return doc;
}

// ─────────────────────────────────────────────
// Entry point
// ─────────────────────────────────────────────
async function main() {
  console.log("Building ETF research report...");
  const doc = await buildDocument();
  const buffer = await Packer.toBuffer(doc);
  const outPath = "Xetra_Bond_AlternativeIncome_ETF_Report_Mar2026.docx";
  fs.writeFileSync(outPath, buffer);
  console.log(`Report saved: ${outPath}`);
  console.log(`File size: ${(buffer.length / 1024).toFixed(1)} KB`);
}

main().catch((err) => {
  console.error("Error generating report:", err);
  process.exit(1);
});

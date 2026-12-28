/**
 * 4 Real Commercial Binary Audit Packs for Crossfoot!
 *
 * Every single pack generates REAL binary `.pdf` bytes (via `pdf-lib` with vector underlines,
 * superscript footnotes, currency/scale banners & multi-page layouts) AND REAL binary `.xlsx`
 * bytes (via `buildCleanXlsxBytes` with real Excel formulas, skipped rows, hardcoded overrides &
 * stale cached values!) — ZERO fake hardcoded HTML mockups!
 */

import { PDFDocument, StandardFonts, rgb } from "pdf-lib";
import { buildCleanXlsxBytes } from "@crossfoot/xlsx";
import type { NumberLocale } from "@crossfoot/core";

export interface SampleAuditPackMeta {
  id: string;
  title: string;
  subtitle: string;
  badge: string;
  pdfFileName: string;
  xlsxFileName: string;
  locale: NumberLocale;
  highlights: string[];
  hasPriorRollover?: boolean;
}

export interface SampleAuditPackBinary extends SampleAuditPackMeta {
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
  priorPdfBytes?: Uint8Array;
  priorXlsxBytes?: Uint8Array;
}

export const SAMPLE_PACK_CATALOG: SampleAuditPackMeta[] = [
  {
    id: "meridian-board-pack",
    title: "Meridian Cloud — Q4 SaaS Board Pack",
    subtitle: "Headline $4.2M ARR break, 74% Rounding-OK proof, NRR 128% vs 119%, OpEx hardcoded override skipping B11, and $K/$M unit flip.",
    badge: "SaaS Board Pack",
    pdfFileName: "Meridian_Q4_Board_Pack.pdf",
    xlsxFileName: "Meridian_FY25_Financial_Model.xlsx",
    locale: "US",
    highlights: [
      "RED BREAK: Executive Summary claims $4.2M ARR vs Model $3,940,000 (-$260K, outside rounding interval!).",
      "GREEN ROUNDING OK: 74% Gross Margin mathematically ties to 73.8% in Excel ([73.5%, 74.5%) ∋ 73.8% ✓).",
      "RED EXCEL AST + FOOTING: OpEx total is hardcoded ($1,820K), masking a skipped trailing row (Cloud Security $180K)!",
      "RED UNIT FLIP (1,000×): Cash footnote states $1,450M vs Model $1,450,000.",
    ],
  },
  {
    id: "northstar-10q",
    title: "Northstar Mfg — Q3 10-Q Statements",
    subtitle: "Balance Sheet Assets != L+E break, superscript footnote 1,240^3 safety proof, double-counted SUM subtotal & stale cache.",
    badge: "10-Q / CPA Audit",
    pdfFileName: "Northstar_Q3_10Q_Financials.pdf",
    xlsxFileName: "Northstar_Q3_Consolidation.xlsx",
    locale: "US",
    highlights: [
      "RED BALANCE SHEET BREAK: Total Assets ($48,900K) != Total Liabilities & Equity ($48,400K) — off by $500K!",
      "GREEN SUPERSCRIPT PROOF: Inventory $1,240^3 strips footnote '3' cleanly (matches $1,240,000, NOT $12,403,000!).",
      "RED EXCEL AST: Double-counted subtotal inside =SUM(B3:B8) + stale cached <v> on Net Income!",
    ],
  },
  {
    id: "apex-ifrs-eu",
    title: "Apex Europe GmbH — H1 IFRS Report",
    subtitle: "European €1.234,56 number locale auto-detection, sign-convention flip on CapEx, and rounding-plausible EBITDA margin.",
    badge: "EU / IFRS Locale",
    pdfFileName: "Apex_H1_IFRS_Report_EU.pdf",
    xlsxFileName: "Apex_H1_IFRS_Model.xlsx",
    locale: "EU",
    highlights: [
      "AUTO EU LOCALE: Parses €14.250,50 (thousands) and €(1.840,25) without decimal/thousands confusion.",
      "AMBER SIGN FLIP: Capital Expenditures presented positive €1.420,00 in PDF vs negative -1,420,000 in Excel.",
      "GREEN ROUNDING OK: EBITDA Margin 24,5% ties within rounding to 24.48% in Excel.",
    ],
  },
  {
    id: "vanguard-rollover",
    title: "Vanguard AI — Q4 vs Q3 Rollover Pack",
    subtitle: "Compares Q4 diligence pack against Prior Q3 pack to catch a silent Q3 ARR restatement & persistent hardcoded override!",
    badge: "Rollover Diff",
    pdfFileName: "Vanguard_Q4_Diligence_Deck.pdf",
    xlsxFileName: "Vanguard_Q4_Model.xlsx",
    locale: "US",
    hasPriorRollover: true,
    highlights: [
      "ROLLOVER RESTATEMENT: Q3 ARR quietly changed from $8.40M (in Prior Q3 pack) to $8.15M in Q4 deck!",
      "PERSISTENT OVERRIDE: Hardcoded R&D subtotal override carried over unfixed across both quarters.",
    ],
  },
];

async function generateMeridianPack(): Promise<{ pdfBytes: Uint8Array; xlsxBytes: Uint8Array }> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  // Page 1: Executive Summary with 4 narrative KPI callouts
  const p1 = pdf.addPage([612, 792]);
  p1.drawText("MERIDIAN CLOUD INC. — Q4 2025 BOARD PACK", { x: 48, y: 735, size: 15, font: bold, color: rgb(0.08, 0.15, 0.35) });
  p1.drawText("Confidential Executive Highlights (Unaudited)", { x: 48, y: 714, size: 10, font, color: rgb(0.4, 0.45, 0.52) });

  p1.drawText("Annual Recurring Revenue (ARR): $4.2M", { x: 48, y: 665, size: 12, font: bold });
  p1.drawText("Gross Margin: 74%", { x: 48, y: 640, size: 12, font: bold });
  p1.drawText("Net Dollar Retention (NRR): 128%", { x: 48, y: 615, size: 12, font: bold });
  p1.drawText("Ending Cash: $1,450M", { x: 48, y: 590, size: 12, font: bold });

  // Page 1 Table: Condensed Operating Expenses ($ in thousands)
  p1.drawText("Operating Expenses Summary", { x: 48, y: 535, size: 12, font: bold });
  p1.drawText("($ in thousands)", { x: 48, y: 518, size: 9.5, font, color: rgb(0.35, 0.4, 0.48) });

  p1.drawText("Category", { x: 48, y: 492, size: 10, font: bold });
  p1.drawText("Q4 2025", { x: 390, y: 492, size: 10, font: bold });
  p1.drawLine({ start: { x: 48, y: 486 }, end: { x: 460, y: 486 }, thickness: 1, color: rgb(0.2, 0.25, 0.35) });

  const opexRows: Array<[string, string, number]> = [
    ["Research and Development", "$890", 464],
    ["Sales and Marketing", "$640", 442],
    ["General and Administrative", "$290", 420],
    ["Cloud Security", "$180", 398],
  ];
  for (const [lbl, val, y] of opexRows) {
    p1.drawText(lbl, { x: 48, y, size: 10, font });
    p1.drawText(val, { x: 390, y, size: 10, font });
  }
  // Single underline above total -> Subtotal/Total!
  p1.drawLine({ start: { x: 380, y: 388 }, end: { x: 460, y: 388 }, thickness: 0.9, color: rgb(0.15, 0.2, 0.3) });
  p1.drawText("Total Operating Expenses", { x: 48, y: 370, size: 10.5, font: bold });
  // Deliberate footing break: 890+640+290+180 = 2,000, but hardcoded as $1,820!
  p1.drawText("$1,820", { x: 390, y: 370, size: 10.5, font: bold });
  // Double underline below total!
  p1.drawLine({ start: { x: 380, y: 363 }, end: { x: 460, y: 363 }, thickness: 0.8, color: rgb(0.15, 0.2, 0.3) });
  p1.drawLine({ start: { x: 380, y: 360 }, end: { x: 460, y: 360 }, thickness: 0.8, color: rgb(0.15, 0.2, 0.3) });

  // Page 2: Condensed Income Statement ($ in thousands)
  const p2 = pdf.addPage([612, 792]);
  p2.drawText("Condensed Income Statement", { x: 48, y: 735, size: 13, font: bold });
  p2.drawText("($ in thousands)", { x: 48, y: 716, size: 9.5, font, color: rgb(0.35, 0.4, 0.48) });
  p2.drawText("Line Item", { x: 48, y: 690, size: 10, font: bold });
  p2.drawText("Q4 2025", { x: 390, y: 690, size: 10, font: bold });

  const isRows: Array<[string, string, number, boolean]> = [
    ["Total Revenue", "$3,200", 662, false],
    ["Cost of Revenue", "$838", 640, false],
    ["Gross Profit", "$2,362", 614, true],
  ];
  for (const [lbl, val, y, isBold] of isRows) {
    p2.drawText(lbl, { x: 48, y, size: 10, font: isBold ? bold : font });
    p2.drawText(val, { x: 390, y, size: 10, font: isBold ? bold : font });
  }
  p2.drawLine({ start: { x: 380, y: 606 }, end: { x: 460, y: 606 }, thickness: 0.8, color: rgb(0.15, 0.2, 0.3) });
  p2.drawLine({ start: { x: 380, y: 603 }, end: { x: 460, y: 603 }, thickness: 0.8, color: rgb(0.15, 0.2, 0.3) });

  const pdfBytes = new Uint8Array(await pdf.save());

  // Real 3-tab Excel model with genuine formulas, skipped trailing row B7, hardcoded override, and real mismatches!
  const xlsxBytes = buildCleanXlsxBytes([
    {
      name: "P&L",
      rows: [
        ["Meridian Cloud Inc. — P&L ($)", "Q3 2025", "Q4 2025"],
        ["Total Revenue", { value: 2950000, styleIdx: 1 }, { value: 3200000, styleIdx: 1 }],
        ["Cost of Revenue", { value: 780000, styleIdx: 1 }, { value: 838400, styleIdx: 1 }],
        [
          "Gross Profit",
          { formula: "=B2-B3", cachedValue: 2170000, styleIdx: 1 },
          { formula: "=C2-C3", cachedValue: 2361600, styleIdx: 1 },
        ],
        [
          "Gross Margin",
          { formula: "=B4/B2", cachedValue: 0.735593, styleIdx: 2 },
          { formula: "=C4/C2", cachedValue: 0.738, styleIdx: 2 },
        ],
        [],
        ["Research and Development", { value: 840000, styleIdx: 1 }, { value: 890000, styleIdx: 1 }],
        ["Sales and Marketing", { value: 610000, styleIdx: 1 }, { value: 640000, styleIdx: 1 }],
        ["General and Administrative", { value: 275000, styleIdx: 1 }, { value: 290000, styleIdx: 1 }],
        ["Cloud Security", { value: 165000, styleIdx: 1 }, { value: 180000, styleIdx: 1 }],
        // Deliberate Excel AST traps:
        // B11 skips B10 (`=SUM(B7:B9)`) AND C11 is a hardcoded override `1820000`!
        [
          "Total Operating Expenses",
          { formula: "=SUM(B7:B9)", cachedValue: 1725000, styleIdx: 1 },
          { value: 1820000, styleIdx: 1 },
        ],
      ],
    },
    {
      name: "SaaS_KPIs",
      rows: [
        ["Metric", "Q3 2025", "Q4 2025"],
        ["Annual Recurring Revenue (ARR)", { value: 3680000, styleIdx: 1 }, { value: 3940000, styleIdx: 1 }],
        ["Net Dollar Retention (NRR)", { value: 1.21, styleIdx: 2 }, { value: 1.19, styleIdx: 2 }],
        ["Ending Cash", { value: 1620000, styleIdx: 1 }, { value: 1450000, styleIdx: 1 }],
      ],
    },
  ]);

  return { pdfBytes, xlsxBytes };
}

async function generateNorthstar10QPack(): Promise<{ pdfBytes: Uint8Array; xlsxBytes: Uint8Array }> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const p1 = pdf.addPage([612, 792]);
  p1.drawText("NORTHSTAR MANUFACTURING CORP. — FORM 10-Q", { x: 48, y: 735, size: 14, font: bold });
  p1.drawText("Consolidated Balance Sheet", { x: 48, y: 706, size: 12, font: bold });
  p1.drawText("($ in thousands)", { x: 48, y: 690, size: 9.5, font });

  p1.drawText("Account", { x: 48, y: 664, size: 10, font: bold });
  p1.drawText("Q3 2025", { x: 390, y: 664, size: 10, font: bold });

  // Footnote superscript `3` drawn slightly higher and smaller right next to `$1,240`!
  p1.drawText("Cash and Cash Equivalents", { x: 48, y: 638, size: 10, font });
  p1.drawText("$12,660", { x: 390, y: 638, size: 10, font });

  p1.drawText("Inventory", { x: 48, y: 616, size: 10, font });
  p1.drawText("$1,240", { x: 390, y: 616, size: 10, font });
  p1.drawText("3", { x: 424, y: 620.5, size: 6.5, font }); // Elevated superscript footnote!

  p1.drawText("Property and Equipment", { x: 48, y: 594, size: 10, font });
  p1.drawText("$35,000", { x: 390, y: 594, size: 10, font });

  p1.drawLine({ start: { x: 380, y: 584 }, end: { x: 460, y: 584 }, thickness: 0.9 });
  p1.drawText("Total Assets", { x: 48, y: 566, size: 10.5, font: bold });
  p1.drawText("$48,900", { x: 390, y: 566, size: 10.5, font: bold });
  p1.drawLine({ start: { x: 380, y: 559 }, end: { x: 460, y: 559 }, thickness: 0.8 });
  p1.drawLine({ start: { x: 380, y: 556 }, end: { x: 460, y: 556 }, thickness: 0.8 });

  p1.drawText("Total Liabilities", { x: 48, y: 526, size: 10, font });
  p1.drawText("$22,400", { x: 390, y: 526, size: 10, font });
  p1.drawText("Total Stockholders Equity", { x: 48, y: 504, size: 10, font });
  p1.drawText("$26,000", { x: 390, y: 504, size: 10, font });
  p1.drawLine({ start: { x: 380, y: 494 }, end: { x: 460, y: 494 }, thickness: 0.9 });
  p1.drawText("Total Liabilities and Equity", { x: 48, y: 476, size: 10.5, font: bold });
  p1.drawText("$48,400", { x: 390, y: 476, size: 10.5, font: bold }); // $500K Balance Sheet Break!
  p1.drawLine({ start: { x: 380, y: 469 }, end: { x: 460, y: 469 }, thickness: 0.8 });
  p1.drawLine({ start: { x: 380, y: 466 }, end: { x: 460, y: 466 }, thickness: 0.8 });

  const pdfBytes = new Uint8Array(await pdf.save());

  const xlsxBytes = buildCleanXlsxBytes([
    {
      name: "Balance_Sheet",
      rows: [
        ["Account", "Q3 2025"],
        ["Cash and Cash Equivalents", { value: 12660000, styleIdx: 1 }],
        ["Inventory", { value: 1240000, styleIdx: 1 }],
        ["Subtotal Current Assets", { formula: "=SUM(B2:B3)", cachedValue: 13900000, styleIdx: 1 }],
        ["Property and Equipment", { value: 35000000, styleIdx: 1 }],
        // Deliberate DOUBLE_COUNTED_SUBTOTAL (`=SUM(B2:B5)` includes B4 subtotal!) + STALE_CACHED_VALUE (claims 48900000 instead of 62800000)!
        ["Total Assets", { formula: "=SUM(B2:B5)", cachedValue: 48900000, styleIdx: 1 }],
        ["Total Liabilities", { value: 22400000, styleIdx: 1 }],
        ["Total Stockholders Equity", { value: 26000000, styleIdx: 1 }],
        ["Total Liabilities and Equity", { formula: "=B7+B8", cachedValue: 48400000, styleIdx: 1 }],
      ],
    },
  ]);

  return { pdfBytes, xlsxBytes };
}

async function generateApexEuPack(): Promise<{ pdfBytes: Uint8Array; xlsxBytes: Uint8Array }> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const p1 = pdf.addPage([612, 792]);
  p1.drawText("APEX EUROPEAN HOLDINGS GMBH — H1 IFRS REPORT", { x: 48, y: 735, size: 14, font: bold });
  p1.drawText("Condensed Consolidated Summary", { x: 48, y: 708, size: 11.5, font: bold });
  p1.drawText("(EUR in thousands)", { x: 48, y: 690, size: 9.5, font });
  p1.drawText("Position", { x: 48, y: 664, size: 10, font: bold });
  p1.drawText("H1 2025", { x: 385, y: 664, size: 10, font: bold });

  const rows: Array<[string, string, number]> = [
    ["Total Revenue", "14.250,50", 636],
    ["Cost of Revenue", "(5.410,25)", 614],
    ["Gross Profit", "8.840,25", 592],
    ["Capital Expenditures", "1.420,00", 570], // Sign flip vs Excel -1,420,000!
    ["EBITDA Margin", "24,5%", 548], // Rounding OK vs Excel 24.48%!
  ];
  for (const [l, v, y] of rows) {
    p1.drawText(l, { x: 48, y, size: 10, font });
    p1.drawText(v, { x: 385, y, size: 10, font });
  }

  const pdfBytes = new Uint8Array(await pdf.save());
  const xlsxBytes = buildCleanXlsxBytes([
    {
      name: "IFRS_Summary",
      rows: [
        ["Position", "H1 2025"],
        ["Total Revenue", { value: 14250500, styleIdx: 1 }],
        ["Cost of Revenue", { value: -5410250, styleIdx: 1 }],
        ["Gross Profit", { formula: "=B2+B3", cachedValue: 8840250, styleIdx: 1 }],
        ["Capital Expenditures", { value: -1420000, styleIdx: 1 }],
        ["EBITDA Margin", { value: 0.2448, styleIdx: 2 }],
      ],
    },
  ]);

  return { pdfBytes, xlsxBytes };
}

async function generateVanguardRolloverPack(): Promise<{
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
  priorPdfBytes: Uint8Array;
  priorXlsxBytes: Uint8Array;
}> {
  const makePdf = async (title: string, q3Arr: string, q4Arr?: string) => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
    const p1 = pdf.addPage([612, 792]);
    p1.drawText(title, { x: 48, y: 735, size: 14, font: bold });
    p1.drawText("($ in millions)", { x: 48, y: 712, size: 9.5, font });
    p1.drawText("Metric", { x: 48, y: 686, size: 10, font: bold });
    p1.drawText("Q3 2025", { x: 340, y: 686, size: 10, font: bold });
    if (q4Arr) p1.drawText("Q4 2025", { x: 430, y: 686, size: 10, font: bold });

    p1.drawText("Annual Recurring Revenue (ARR)", { x: 48, y: 658, size: 10, font });
    p1.drawText(q3Arr, { x: 340, y: 658, size: 10, font });
    if (q4Arr) p1.drawText(q4Arr, { x: 430, y: 658, size: 10, font });

    p1.drawText("Total Operating Expenses", { x: 48, y: 634, size: 10, font });
    p1.drawText("$4.10", { x: 340, y: 634, size: 10, font });
    if (q4Arr) p1.drawText("$4.45", { x: 430, y: 634, size: 10, font });

    return new Uint8Array(await pdf.save());
  };

  const priorPdfBytes = await makePdf("VANGUARD AI — Q3 2025 DILIGENCE PACK", "$8.40");
  const pdfBytes = await makePdf("VANGUARD AI — Q4 2025 DILIGENCE PACK", "$8.15", "$9.60"); // Silent Q3 restatement!

  const makeXlsx = (q3Arr: number, q4Arr: number) =>
    buildCleanXlsxBytes([
      {
        name: "Summary",
        rows: [
          ["Metric", "Q2 2025", "Q3 2025", "Q4 2025"],
          ["Annual Recurring Revenue (ARR)", { value: 7600000, styleIdx: 1 }, { value: q3Arr, styleIdx: 1 }, { value: q4Arr, styleIdx: 1 }],
          ["R&D", { value: 2000000, styleIdx: 1 }, { value: 2100000, styleIdx: 1 }, { value: 2250000, styleIdx: 1 }],
          ["S&M", { value: 1850000, styleIdx: 1 }, { value: 2000000, styleIdx: 1 }, { value: 2200000, styleIdx: 1 }],
          // Persistent hardcoded override in C5 (Q3) across BOTH Q3 & Q4 packs!
          [
            "Total Operating Expenses",
            { formula: "=SUM(B3:B4)", cachedValue: 3850000, styleIdx: 1 },
            { value: 4100000, styleIdx: 1 },
            { formula: "=SUM(D3:D4)", cachedValue: 4450000, styleIdx: 1 },
          ],
        ],
      },
    ]);

  return {
    priorPdfBytes,
    priorXlsxBytes: makeXlsx(8400000, 9100000),
    pdfBytes,
    xlsxBytes: makeXlsx(8150000, 9600000),
  };
}

export async function generateSamplePackBinary(packId: string): Promise<SampleAuditPackBinary> {
  const meta = SAMPLE_PACK_CATALOG.find((p) => p.id === packId) ?? SAMPLE_PACK_CATALOG[0]!;
  if (meta.id === "northstar-10q") {
    const { pdfBytes, xlsxBytes } = await generateNorthstar10QPack();
    return { ...meta, pdfBytes, xlsxBytes };
  }
  if (meta.id === "apex-ifrs-eu") {
    const { pdfBytes, xlsxBytes } = await generateApexEuPack();
    return { ...meta, pdfBytes, xlsxBytes };
  }
  if (meta.id === "vanguard-rollover") {
    const data = await generateVanguardRolloverPack();
    return { ...meta, ...data };
  }
  const { pdfBytes, xlsxBytes } = await generateMeridianPack();
  return { ...meta, pdfBytes, xlsxBytes };
}

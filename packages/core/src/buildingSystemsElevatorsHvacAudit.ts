/**
 * Crossfoot v11.5.0 — Commercial Engine #93:
 * Institutional Elevators, Escalators, Commercial HVAC, Building Automation & Fire/Life Safety Systems Audit
 *
 * Covers Vertical Transport & Elevators (Otis Worldwide, KONE, Schindler, TK Elevator, Fujitec),
 * Commercial HVAC & Thermal Management (Carrier Global, Trane Technologies, Lennox International,
 * Daikin, AAON, Modine, Comfort Systems USA, Watsco), and Building Automation, Access Control &
 * Fire/Life Safety (Johnson Controls, Assa Abloy, Allegion, APi Group, MSA Safety, Halma, Dormakaba).
 *
 * 16 Algebraic Proofs + 5 Subsector-Tiered AMBER Watches + Complete Domain & Error Guards:
 *  1. BLDG_REV_MIX_PROOF             — Service/Maintenance + Modernization + New Equipment = Total Revenue; Service Mix %
 *  2. BLDG_ORGANIC_BRIDGE_PROOF      — Organic Growth % + M&A/Divestiture Growth % + FX Impact % = Reported Revenue Growth %
 *  3. BLDG_PORTFOLIO_ROLLFORWARD     — Beg Maintenance Units + Conversions/Net Additions − Cancellations/Lost Units = Ending Units
 *  4. BLDG_PORTFOLIO_CARRYFORWARD    — Consecutive seriesKey & seqStep - 1 Prev Ending Units = Curr Beginning Units
 *  5. BLDG_MAINT_UNIT_ECON_PROOF     — Maintenance Units (Avg or End) × Revenue per Unit = Service / Maintenance Revenue
 *  6. BLDG_ORDERS_BTB_PROOF          — Book-to-Bill = Orders ÷ Revenue (New Equipment or Total)
 *  7. BLDG_BACKLOG_ROLLFORWARD_PROOF — Beg Backlog + New Orders − Revenue Recognized + Backlog FX/Adj = Ending Backlog
 *  8. BLDG_BACKLOG_CARRYFORWARD      — Consecutive seriesKey & seqStep - 1 Prev Ending Backlog = Curr Beginning Backlog
 *  9. BLDG_GROSS_MARGIN_PROOF        — Gross Profit = Total Revenue − Cost of Sales; Gross Margin %
 * 10. BLDG_RD_INTENSITY_PROOF        — R&D Expense ÷ Total Revenue = R&D Intensity %
 * 11. BLDG_OP_PROFIT_PROOF           — Operating Income (EBIT) = Gross Profit − R&D − SG&A (mixed-sign guarded); EBIT Margin %
 * 12. BLDG_SERVICE_MARGIN_PROOF      — Service Operating Profit ÷ Service Revenue = Service Operating Margin %
 * 13. BLDG_EBITDA_BRIDGE_PROOF       — Adj. EBITDA = Operating Income + D&A + EBITDA Adj; Adj. EBITDA Margin %
 * 14. BLDG_FCF_CONV_PROOF            — Free Cash Flow = CFO − CapEx; FCF Conversion % (FCF ÷ Adj. NI or Adj. EBITDA)
 * 15. BLDG_ROIC_PROOF                — Annualized NOPAT ÷ Invested Capital (or Avg IC) = ROIC %
 * 16. BLDG_NET_DEBT_PROOF & BLDG_LEVERAGE_PROOF — Net Debt = Total Debt − Cash; Net Debt / Annualized Adj. EBITDA
 *
 * 100% MIT/Apache-2.0, zero external dependencies, deterministic browser + CLI execution.
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type BldgSysSubsector =
  | "ELEVATORS_VERTICAL_TRANSPORT"
  | "COMMERCIAL_HVAC_THERMAL"
  | "BUILDING_AUTOMATION_FIRE_SAFETY"
  | "GENERAL_BUILDING_SYSTEMS";

export type BldgSysAuditCheckKind =
  | "BLDG_REV_MIX_PROOF"
  | "BLDG_ORGANIC_BRIDGE_PROOF"
  | "BLDG_PORTFOLIO_ROLLFORWARD_PROOF"
  | "BLDG_PORTFOLIO_CARRYFORWARD_PROOF"
  | "BLDG_MAINT_UNIT_ECON_PROOF"
  | "BLDG_ORDERS_BTB_PROOF"
  | "BLDG_BACKLOG_ROLLFORWARD_PROOF"
  | "BLDG_BACKLOG_CARRYFORWARD_PROOF"
  | "BLDG_GROSS_MARGIN_PROOF"
  | "BLDG_RD_INTENSITY_PROOF"
  | "BLDG_OP_PROFIT_PROOF"
  | "BLDG_SERVICE_MARGIN_PROOF"
  | "BLDG_EBITDA_BRIDGE_PROOF"
  | "BLDG_FCF_CONV_PROOF"
  | "BLDG_ROIC_PROOF"
  | "BLDG_NET_DEBT_PROOF"
  | "BLDG_LEVERAGE_PROOF"
  | "BLDG_DOMAIN_PROOF"
  | "BLDG_EVAL_ERROR"
  | "BLDG_WATCH_PORTFOLIO_RETENTION"
  | "BLDG_WATCH_BOOK_TO_BILL"
  | "BLDG_WATCH_OP_MARGIN"
  | "BLDG_WATCH_FCF_CONV"
  | "BLDG_WATCH_LEVERAGE";

export interface BldgSysAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface BldgSysAuditCheck {
  id: string;
  kind: BldgSysAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT" | "RATE";
  currency: string;
  refs: BldgSysAuditRef[];
}

export interface BldgSysPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: BldgSysSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  serviceRevenue?: number;
  modernizationRevenue?: number;
  newEquipmentRevenue?: number;
  totalRevenue?: number;
  serviceMixPct?: number;
  organicGrowthPct?: number;
  maGrowthPct?: number;
  fxImpactPct?: number;
  reportedGrowthPct?: number;
  begMaintUnits?: number;
  unitsAdded?: number;
  unitsLost?: number;
  endMaintUnits?: number;
  revPerMaintUnit?: number;
  portfolioRetentionPct?: number;
  newOrders?: number;
  bookToBill?: number;
  begBacklog?: number;
  backlogRevRecognized?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  rdExpense?: number;
  rdIntensityPct?: number;
  sgaExpense?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  serviceOpProfit?: number;
  serviceMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  adjNetIncome?: number;
  fcfConversionPct?: number;
  nopat?: number;
  investedCapital?: number;
  roicPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface BldgSysAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: BldgSysSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestServiceMixPct?: number;
  latestOrganicGrowthPct?: number;
  latestEndMaintUnits?: number;
  latestPortfolioRetentionPct?: number;
  latestBookToBill?: number;
  latestEndBacklog?: number;
  latestGrossMarginPct?: number;
  latestOperatingMarginPct?: number;
  latestServiceMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFreeCashFlow?: number;
  latestFcfConversionPct?: number;
  latestRoicPct?: number;
  latestNetDebtToEbitda?: number;
}

export interface BldgSysAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: BldgSysAuditMetrics;
  schedule: BldgSysPeriodSchedule[];
  checks: BldgSysAuditCheck[];
  warnings: string[];
}

export interface BldgSysAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface BldgSysAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "SERVICE_REV"
  | "MOD_REV"
  | "NEW_EQUIP_REV"
  | "TOTAL_REV"
  | "SERVICE_MIX_PCT"
  | "ORGANIC_GROWTH_PCT"
  | "MA_GROWTH_PCT"
  | "FX_IMPACT_PCT"
  | "REPORTED_GROWTH_PCT"
  | "BEG_UNITS"
  | "UNITS_ADDED"
  | "UNITS_LOST"
  | "END_UNITS"
  | "REV_PER_UNIT"
  | "RETENTION_PCT"
  | "NEW_ORDERS"
  | "BOOK_TO_BILL"
  | "BEG_BACKLOG"
  | "BACKLOG_REV_REC"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_INTENSITY_PCT"
  | "SGA_EXPENSE"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "SERVICE_OP_PROFIT"
  | "SERVICE_MARGIN_PCT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "ADJ_NI"
  | "FCF_CONV_PCT"
  | "NOPAT"
  | "INVESTED_CAPITAL"
  | "ROIC_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: BldgSysAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: BldgSysAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: BldgSysSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: BldgSysAuditRef }>;
  }>;
}

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "SERVICE_MIX_PCT",
  "ORGANIC_GROWTH_PCT",
  "MA_GROWTH_PCT",
  "FX_IMPACT_PCT",
  "REPORTED_GROWTH_PCT",
  "BEG_UNITS",
  "UNITS_ADDED",
  "UNITS_LOST",
  "END_UNITS",
  "REV_PER_UNIT",
  "RETENTION_PCT",
  "BOOK_TO_BILL",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "OP_MARGIN_PCT",
  "SERVICE_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_CONV_PCT",
  "ROIC_PCT",
  "NET_DEBT_EBITDA",
]);

export function formatBldgSysSubsectorLabel(sub: BldgSysSubsector): string {
  switch (sub) {
    case "ELEVATORS_VERTICAL_TRANSPORT":
      return "Elevators & Vertical Transport";
    case "COMMERCIAL_HVAC_THERMAL":
      return "Commercial HVAC & Thermal Systems";
    case "BUILDING_AUTOMATION_FIRE_SAFETY":
      return "Building Automation & Fire/Life Safety";
    default:
      return "Building Systems & Mechanical Services";
  }
}

export function formatBldgSysMoney(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CHF"
          ? "CHF "
          : currency === "JPY"
            ? "¥"
            : currency === "SEK"
              ? "SEK "
              : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return (
    s === "#REF!" ||
    s === "#DIV/0!" ||
    s === "#VALUE!" ||
    s === "#NAME?" ||
    s === "#N/A" ||
    s === "#NUM!" ||
    s === "#NULL!" ||
    s === "#ERR!" ||
    s === "NAN" ||
    s === "INFINITY" ||
    s === "-INFINITY"
  );
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bUSD\b|\bUS\$|\$/i.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)?\s*(?:bn|b)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)\s*(?:bn|b)\b/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)?\s*(?:mm|mn|m)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)\s*(?:mm|mn|m)\b/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)?\s*(?:k|'000s?|000s?)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)\s*(?:k|'000s?|000s?)\b/i.test(low)) return 1e3;
  return undefined;
}

function detectUnitScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\(\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+billions?\b/i.test(low)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+millions?\b/i.test(low)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000s?|000s?)\s*\)|\bin\s+thousands?\b/i.test(low)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(label: string, key: FieldKey, sectionScale: number, volSectionScale = 1): number | undefined {
  if (key === "BEG_UNITS" || key === "UNITS_ADDED" || key === "UNITS_LOST" || key === "END_UNITS") {
    return detectUnitScaleFromText(label) ?? (volSectionScale !== 1 ? volSectionScale : undefined);
  }
  if (VOLUME_OR_UNIT_KEYS.has(key)) return undefined;
  const low = label.toLowerCase();
  if (/\b(?:in\s+actual|exact\s+(?:dollars?|usd|eur|chf))\b/i.test(low)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined) return explicit;
  if (sectionScale !== 1) return sectionScale;
  return undefined;
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === "—" || trimmed === "–" || trimmed === "-" || trimmed === "N/A" || trimmed === "n/a") return null;
  if (isErrorToken(trimmed)) return null;
  const ccy = detectCurrencyFromText(trimmed);
  const fromPctString = /%$/.test(trimmed);
  const stripLeadingCcy = (txt: string) => txt.replace(/^(?:US\$|CHF|EUR|GBP|SEK|USD|JPY|\$|€|£|¥)\s*/i, "").trim();
  let s = trimmed
    .replace(/^[\u2212\u2013](?=\s*(?:US\$|CHF|EUR|GBP|SEK|USD|JPY|\$|€|£|¥|\d))/i, "-")
    .replace(/\s*(?:USD|EUR|GBP|CHF|SEK|JPY)$/i, "")
    .replace(/[×xX]$/i, "")
    .replace(/\s*(?:per\s+|\/)\s*(?:unit|elevator|chiller|yr|year)$/i, "")
    .replace(/\s*(?:units?|elevators?|chillers?|systems?)$/i, "")
    .replace(/%$/, "")
    .trim();

  s = stripLeadingCcy(s);

  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1, -1).trim());
  } else if (s.startsWith("-") || s.startsWith("\u2212")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1).trim());
  } else if (s.startsWith("+")) {
    s = stripLeadingCcy(s.slice(1).trim());
  }

  let mult = 1;
  let hasInlineMult = false;
  if (/\s*(?:bn|b)$/i.test(s)) {
    mult = 1e9;
    hasInlineMult = true;
    s = s.replace(/\s*(?:bn|b)$/i, "").trim();
  } else if (/\s*(?:mm|mn|m)$/i.test(s)) {
    mult = 1e6;
    hasInlineMult = true;
    s = s.replace(/\s*(?:mm|mn|m)$/i, "").trim();
  } else if (/\s*k$/i.test(s)) {
    mult = 1e3;
    hasInlineMult = true;
    s = s.replace(/\s*k$/i, "").trim();
  }

  if (isEuLocale && /^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
    s = s.replace(",", ".");
  } else {
    s = s.replace(/,/g, "");
  }

  if (!/^\d+(?:\.\d+)?$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const out = (neg ? -num : num) * mult;
  return { value: out === 0 ? 0 : out, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;

  let m = /^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEF])?$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^(\d{4})\s*(?:FY|Full\s*Year|Annual)?(?:[AEF])?$/i.exec(s);
  if (m && Number(m[1]!) >= 1995 && Number(m[1]!) <= 2099) {
    const yr = Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^Q([1-4])\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*Q([1-4])(?:[AEF])?$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const q = Number(isYrFirst ? m[2]! : m[1]!);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = /^(?:([12])H|H([12]))\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*(?:([12])H|H([12]))$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const h = Number(isYrFirst ? m[2] || m[3] : m[1] || m[2]);
    const yrRaw = isYrFirst ? m[1]! : m[3]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `H${h} ${yr}`, ann: 2, seq: yr * 100 + (h === 1 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = /^(9M|6M|3M)\s*['’]?(?:FY)?(\d{2,4})$/i.exec(s);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : 4;
    const seqOff = tag === "9M" ? 35 : tag === "6M" ? 25 : 10;
    return {
      label: `${tag} ${yr}`,
      ann,
      seq: yr * 100 + seqOff,
      seriesKey: tag === "6M" ? "H" : tag === "3M" ? "Q" : "YTD",
      seqStep: tag === "6M" ? yr * 2 : tag === "3M" ? yr * 4 : yr * 12 + 9,
      isYtdOrPartial: true,
    };
  }
  m = /^(?:LTM|TTM)(?:\s+(?:Q([1-4])\s*)?['’]?(\d{2,4}))?$/i.exec(s);
  if (m) {
    const yr = m[2] ? (m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2])) : 2026;
    const q = m[1] ? Number(m[1]) : 4;
    return { label: s, ann: 1, seq: yr * 100 + q * 10 + 5, seriesKey: "LTM", seqStep: yr * 4 + q, isYtdOrPartial: false };
  }
  m = /^YTD\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 48, seriesKey: "YTD", seqStep: yr * 100, isYtdOrPartial: true };
  }
  m = /^(?:(?:Year|Twelve\s+Months|Nine\s+Months|Six\s+Months|Three\s+Months)\s+Ended\s+)?(?:(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+)?(\d{4})$/i.exec(
    s,
  );
  if (m && Number(m[2]!) >= 1995 && Number(m[2]!) <= 2099) {
    const yr = Number(m[2]!);
    const low = s.toLowerCase();
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = m[1] ? (moMap[m[1].slice(0, 3).toLowerCase()] ?? 12) : 12;
    if (/three\s+months/.test(low)) {
      const q = Math.max(1, Math.min(4, Math.ceil(moNum / 3)));
      return { label: s, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
    }
    if (/six\s+months/.test(low)) {
      const halfIdx = moNum > 6 ? 1 : 0;
      return { label: s, ann: 2, seq: yr * 100 + (halfIdx === 0 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + halfIdx, isYtdOrPartial: true };
    }
    if (/nine\s+months/.test(low)) {
      return { label: s, ann: 12 / 9, seq: yr * 100 + 35, seriesKey: "YTD", seqStep: yr * 12 + 9, isYtdOrPartial: true };
    }
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  negateIfPositive?: boolean;
}

function classifyBldgSysRow(label: string): RowClass | null {
  const low = label.trim().toLowerCase();
  if (!low) return null;
  if (/\b(?:per\s+share|\beps\b|diluted\s+shares|share\s+count|dividend\s+per\s+share|stock\s+price)\b/i.test(low)) return null;

  // Require an explicit currency/monetary tag (NOT bare "(thousands)"/"(millions)", which are standard unit-count scales!)
  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|chf|eur|gbp|sek|usd|jpy|\$|€|£|¥)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|chf|jpy|yen|amount|value)\b/i.test(
      low,
    );

  // 1. Organic Revenue Growth Bridge (reject monetary FX/M&A lines!)
  if (/\borganic(?:\s+constant\s+currency)?\s+(?:revenue\s+|sales\s+)?growth\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance|target|guidance)\b/i.test(low)) {
    return { key: "ORGANIC_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:m&a|acquisition|divestiture|acquisitions?\s*\/\s*divestitures?|scope)\s+(?:growth|impact|effect|contribution)\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance)\b/i.test(low)) {
    return { key: "MA_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:fx|foreign\s+exchange|currency)\s+(?:growth|impact|effect|translation|contribution)\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:backlog|bps|variance)\b/i.test(low)) {
    return { key: "FX_IMPACT_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:reported|total)\s+(?:revenue|sales)\s+growth\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance)\b/i.test(low)) {
    return { key: "REPORTED_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }

  // 2. Maintenance Portfolio Rollforward, Retention % & Revenue per Unit (exclude monetary rows on unit count!)
  if (/\b(?:maintenance\s+|service\s+|portfolio\s+)?retention(?:\s+rate)?\b/i.test(low) && !/\b(?:change|yoy|bps|customer\s+net\s+dollar)\b/i.test(low)) {
    return { key: "RETENTION_PCT", priority: 5, isStrongSignal: /\b(?:maintenance|portfolio|elevator)\b/i.test(low) };
  }
  if (/\b(?:annual(?:ized)?\s+|quarterly\s+)?(?:revenue|rev\.?|service\s+revenue)\s+per\s+(?:maintenance\s+|maintained\s+|elevator\s+|service\s+)?unit\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_UNIT", priority: 5, isStrongSignal: true };
  }
  if (
    /\b(?:units?\s+under\s+maintenance|maintenance\s+(?:portfolio(?:\s+units?)?|units?)|maintained\s+(?:elevator\s+|hvac\s+)?units?|elevator\s+portfolio\s+units?|installed\s+(?:service\s+units?|base(?:\s+units?)?))\b/i.test(
      low,
    ) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|per\s+unit|retention|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_UNITS", priority: 5, isStrongSignal: true };
    if (/\b(?:added|additions?|conversions?|new\s+units?|acquired)\b/i.test(low)) return { key: "UNITS_ADDED", priority: 5, isStrongSignal: true };
    if (/\b(?:lost|cancellations?|cancelled|attrition|churned|retired)\b/i.test(low)) return { key: "UNITS_LOST", priority: 5, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_UNITS", priority: 5, isStrongSignal: true };
    return { key: "END_UNITS", priority: 4, isStrongSignal: true };
  }
  if (
    /\b(?:new\s+equipment\s+conversions?|portfolio\s+(?:additions?|conversions?)|net\s+(?:unit\s+additions?|conversions?))\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:rate|revenue|sales)\b/i.test(low)
  ) {
    return { key: "UNITS_ADDED", priority: 4, isStrongSignal: true };
  }
  if (
    /\b(?:portfolio\s+(?:cancellations?|attrition|lost\s+units?)|maintenance\s+(?:cancellations?|lost\s+units?)|units?\s+lost(?:\s*\/\s*attrition)?)\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:rate|revenue|sales|backlog)\b/i.test(low)
  ) {
    return { key: "UNITS_LOST", priority: 4, isStrongSignal: true };
  }

  // 3. Book-to-Bill, New Equipment / Total Orders & Backlog Rollforward
  if (/\bbook-?to-?bill(?:\s+ratio)?\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "BOOK_TO_BILL", priority: 5, isStrongSignal: false };
  }
  if (
    /\b(?:new\s+equipment\s+orders?|total\s+orders?|order\s+intake|orders?\s+(?:received|booked)|equipment\s+bookings?|new\s+orders?)\b/i.test(low) &&
    !/%|\/|\b(?:ratio|book-?to-?bill|backlog|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "NEW_ORDERS", priority: /\btotal\b/i.test(low) ? 5 : 4, isStrongSignal: /\bnew\s+equipment\s+orders?\b/i.test(low) };
  }
  if (/\b(?:backlog\s+revenue\s+recognized|revenue\s+recognized\s+from\s+backlog|backlog\s+burn)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "BACKLOG_REV_REC", priority: 4, isStrongSignal: false };
  }
  if (/\bbacklog\b/i.test(low) && /\b(?:fx|foreign\s+exchange|adjustments?|revaluations?|cancellations?)\b/i.test(low) && !/%/.test(low)) {
    const isCancelOnly = /\bcancellations?\b/i.test(low) && !/\b(?:fx|foreign\s+exchange|adjustments?|revaluations?)\b/i.test(low);
    return { key: "BACKLOG_FX_ADJ", priority: 4, additive: true, isStrongSignal: false, negateIfPositive: isCancelOnly };
  }
  if (
    (/\b(?:new\s+equipment|modernization|equipment|hvac|building|order|contract|project)\s+backlog\b/i.test(low) ||
      /^\s*(?:beginning|opening|beg\.?|ending|closing|end\.?|total)\s+backlog\b/i.test(low)) &&
    !/%|\b(?:capex|additions?|bookings?|burn|recognized|fx|cancellations?|change|growth|yoy)\b/i.test(low)
  ) {
    const isBldgBl = /\b(?:new\s+equipment|modernization|hvac|building)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: isBldgBl };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_BACKLOG", priority: 4, isStrongSignal: isBldgBl };
    return { key: "END_BACKLOG", priority: 3, isStrongSignal: isBldgBl };
  }

  // 4. Service Segment Margin % & Service Operating Profit & Service Mix % (match BEFORE Revenue!)
  if (/\b(?:service|maintenance)(?:\s+segment)?\s+(?:operating\s+(?:profit\s+|income\s+)?)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "SERVICE_MARGIN_PCT", priority: 5, isStrongSignal: /\b(?:maintenance|elevator|hvac|service\s+segment)\b/i.test(low) };
  }
  if (/\b(?:service|maintenance)(?:\s+segment)?\s+(?:operating\s+(?:profit|income)|ebit)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "SERVICE_OP_PROFIT", priority: 5, isStrongSignal: /\b(?:maintenance|elevator|hvac|service\s+segment)\b/i.test(low) };
  }
  if (
    /\b(?:service|maintenance|aftermarket)(?:\s*(?:&|and)\s*(?:maintenance|modernization|repair))?(?:\s+(?:revenue|sales))?\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share)\b/i.test(
      low,
    ) ||
    (/\b(?:service|maintenance)\s+(?:revenues?|sales)\b/i.test(low) && /%|\(\s*%/.test(low))
  ) {
    if (!/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)) {
      return { key: "SERVICE_MIX_PCT", priority: 5, isStrongSignal: /\b(?:maintenance|modernization|aftermarket|elevator|hvac)\b/i.test(low) };
    }
    return null;
  }

  // 5. Cost of Sales (match BEFORE Revenue!)
  if (/\b(?:cost\s+of\s+(?:products?\s+and\s+services?|sales|goods\s+sold|revenues?|services?)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }

  // 6. Revenue Mix (Total Revenue first, then Service / Modernization / New Equipment!)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|backlog|capex|per\s+unit|recognized\s+from\s+backlog|cost\s+of|orders?|bookings?)\b/i;
  if (
    (/\b(?:total\s+(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales|group\s+revenues?|total\s+(?:equipment\s*(?:&|and)\s*service|service\s*(?:&|and)\s*equipment)\s+(?:revenues?|sales))\b/i.test(
      low,
    ) ||
      /^\s*(?:revenues?|net\s+sales)\s*(?:\([^)]*\))?$/i.test(low)) &&
    (!/%|\b(?:service|maintenance|modernization|new\s+equipment|margin|growth|change|yoy|bps|cost\s+of|per\s+unit|backlog)\b/i.test(low) ||
      /\btotal\s+(?:equipment\s*(?:&|and)\s*service|service\s*(?:&|and)\s*equipment)\s+(?:revenues?|sales)\b/i.test(low))
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesService =
    /\b(?:maintenance\s*(?:&|and)\s*repair|service\s*(?:&|and)\s*(?:maintenance|repair|modernization)|equipment\s*(?:&|and)\s*service|aftermarket\s+service|hvac\s+service|fire\s*(?:&|and)\s*life\s+safety\s+service|service\s+segment|maintenance\s+(?:revenues?|sales)|service\s+(?:revenues?|sales))\b/i.test(
      low,
    );
  const matchesMod = /\b(?:modernization|retrofit|controls?\s*(?:&|and)\s*building\s+automation|building\s+automation|controls)\b/i.test(low);
  const matchesNewEquip =
    /\b(?:new\s+equipment|equipment\s*(?:&|and)\s*(?:installation|service)|hvac\s+equipment|commercial\s+hvac|residential\s+hvac|chiller\s*(?:&|and)\s*applied|access\s+hardware|fire\s+suppression\s+systems?|equipment\s+(?:revenues?|sales))\b/i.test(
      low,
    );
  const segHitCount = (matchesService ? 1 : 0) + (matchesMod ? 1 : 0) + (matchesNewEquip ? 1 : 0);
  if (segHitCount === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isSpecificSub = /\b(?:commercial\s+hvac|residential\s+hvac|chiller|fire\s+suppression|access\s+hardware|retrofit)\b/i.test(low) && !isTotalSub;
    const prio = isTotalSub ? 5 : isSpecificSub ? 3 : 4;
    if (matchesService) return { key: "SERVICE_REV", priority: prio, additive: isSpecificSub, isStrongSignal: /\b(?:maintenance|hvac\s+service|fire|aftermarket|service\s*(?:&|and)\s*repair)\b/i.test(low) };
    if (matchesMod) return { key: "MOD_REV", priority: prio, additive: isSpecificSub, isStrongSignal: /\b(?:modernization|retrofit|building\s+automation)\b/i.test(low) };
    if (matchesNewEquip) return { key: "NEW_EQUIP_REV", priority: prio, additive: isSpecificSub, isStrongSignal: /\b(?:new\s+equipment|hvac|chiller|fire\s+suppression|access\s+hardware|equipment\s*(?:&|and)\s*installation)\b/i.test(low) };
  }

  // 7. Gross Profit, R&D, SG&A, EBIT, Adj. EBITDA, NOPAT
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/%/.test(low) && hasMoneyUnitTag) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)\b/i.test(low) && /%|\(\s*%|\bintensity\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RD_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "RD_EXPENSE", priority: 4 };
  }
  if (/\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:ratio|margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "SGA_EXPENSE", priority: 4 };
  }
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income\s+|profit\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:service|maintenance|change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "OP_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?|restructuring\s*(?:&|and)\s*non-?recurring)\b/i.test(low) && !/%/.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|adjustments?|conversion|capex|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+operating\s+income)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NOPAT", priority: 4 };
  }
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|service|maintenance|ebitda|margin|cash\s+flow|cfo|after-?tax|nopat|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "DA", priority: 4 };
  }

  // 8. Cash Flow, Adj. NI, ROIC & Leverage
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|additions?\s+to\s+(?:pp&e|property))\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "CAPEX", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?net\s+(?:income|earnings?)\b/i.test(low) && !/%|\b(?:margin|per\s+share|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_NI", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:return\s+on\s+(?:average\s+)?(?:invested\s+)?capital(?:\s+employed)?|\broic\b|\broce\b)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "ROIC_PCT", priority: 4 };
  }
  if (/\b(?:invested\s+capital|capital\s+employed|average\s+(?:invested\s+capital|capital\s+employed))\b/i.test(low) && !/%|\b(?:return|roic|roce|change|growth|yoy)\b/i.test(low)) {
    return { key: "INVESTED_CAPITAL", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:ltm\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_BLDG_ISSUER_OR_TERM_RE =
  /\b(?:otis(?:\s+worldwide)?|kone(?:\s+oyj|\s+corp)?|schindler|tk\s+elevator|fujitec|carrier\s+global|trane\s+technologies|lennox(?:\s+international)?|daikin|aaon\b|modine|comfort\s+systems|watsco|johnson\s+controls|assa\s+abloy|allegion|api\s+group|msa\s+safety|halma\b|dormakaba|units?\s+under\s+maintenance|elevator\s+(?:&|and)\s+escalator|commercial\s+hvac|building\s+automation|fire\s*(?:&|and)\s*life\s+safety)\b/i;

const EXPLICIT_BLDG_ISSUER_ONLY_RE =
  /\b(?:otis(?:\s+worldwide)?|kone(?:\s+oyj|\s+corp)?|schindler|tk\s+elevator|fujitec|carrier\s+global|trane\s+technologies|lennox(?:\s+international)?|daikin|aaon\b|modine|comfort\s+systems|watsco|johnson\s+controls|assa\s+abloy|allegion|api\s+group|msa\s+safety|halma\b|dormakaba)\b/i;

function detectBldgSysSubsector(bannerText: string, corpus: string): BldgSysSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[BldgSysSubsector, number]> = [
    ["ELEVATORS_VERTICAL_TRANSPORT", scoreFor(/\b(?:otis|kone|schindler|tk\s+elevator|fujitec|elevator|escalator|units?\s+under\s+maintenance|modernization)\b/i)],
    ["COMMERCIAL_HVAC_THERMAL", scoreFor(/\b(?:carrier|trane|lennox|daikin|aaon|modine|comfort\s+systems|watsco|hvac|chiller|heat\s+pump|thermal)\b/i)],
    ["BUILDING_AUTOMATION_FIRE_SAFETY", scoreFor(/\b(?:johnson\s+controls|assa\s+abloy|allegion|api\s+group|msa\s+safety|halma|dormakaba|building\s+automation|fire\s*(?:&|and)\s*life\s+safety|access\s+control)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_BUILDING_SYSTEMS";
}

function stripPeerBenchmarkText(text: string): string {
  return text
    .replace(/\(\s*(?:peer|peers|benchmark(?:ed)?|comp(?:arable)?s?|vs\.?|versus)\b[^)]*\)/gi, " ")
    .replace(/\b(?:note\s*:\s*)?(?:benchmarked\s+against|compared\s+(?:to|with|against)|peer\s*(?:group|comp)?s?\s*:|vs\.?\s+peer)[^|\n;]*/gi, " ");
}

function isNonBldgSysSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const cleanBanner = stripPeerBenchmarkText(bannerText).toLowerCase();
  const cleanTitle = stripPeerBenchmarkText(titleText || bannerText).toLowerCase();
  const cleanCorpus = stripPeerBenchmarkText(corpus).toLowerCase();
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const NON_BLDG_HARD_PATTERNS = [
    // TIC Labs (Pillar 85), Industrial Gases (Pillar 84), Aerospace MRO (Pillar 83)
    /\b(?:sgs\s+s\.?a\.?|bureau\s+veritas|intertek|eurofins|samples?\s+tested|accredited\s+laboratories|linde\b|air\s+liquide|air\s+products|sale-?of-?gas\s+backlog|ge\s+aerospace|safran|rolls-?royce|engine\s+flying\s+hours?|shop\s+visits?|ltsa\s+contract)\b/i,
    // Homebuilders / Home Improvement / Industrial Machinery Rental / EPC / Semis
    /\b(?:d\.?\s*r\.?\s*horton|lennar|pultegroup|home\s+depot|lowe'?s|comparable\s+store\s+sales|united\s+rentals|ashtead|caterpillar|deere\s*(?:&|and)\s*co|fleet\s+oec|dollar\s+utilization|jacobs\s+solutions|fluor\b|aecom|quanta\s+services|asml\b|wafer\s+starts|euv\s+lithography)\b/i,
    // REITs / Utilities / Banks / Airlines / Pharma
    /\b(?:self-?storage|ffo\s+per\s+share|same-?store\s+noi|regulated\s+utility|rate\s+base|cet1\b|naic\s+rbc|revpar\b|available\s+seat\s+miles|clinical\s+trials?)\b/i,
  ];
  const PRIMARY_NON_BLDG_RE =
    /^\s*(?:sgs|bureau\s+veritas|intertek|eurofins|linde|air\s+liquide|air\s+products|ge\s+aerospace|safran|rolls-?royce|home\s+depot|lowe'?s|lennar|united\s+rentals|caterpillar|deere|jacobs|fluor|aecom|asml|cloud\s+saas)\b/i;

  const hasBldgIssuer = EXPLICIT_BLDG_ISSUER_ONLY_RE.test(cleanBanner);
  const hasBldgTerm = EXPLICIT_BLDG_ISSUER_OR_TERM_RE.test(cleanBanner);

  // If title/banner leads with an explicit non-building-systems issuer (even with peer mention or generic term), reject!
  if ((PRIMARY_NON_BLDG_RE.test(cleanTitle) || PRIMARY_NON_BLDG_RE.test(cleanBanner)) && !hasBldgIssuer) {
    return true;
  }

  // SaaS / Software ARR guard: reject SaaS companies (e.g. "Cloud SaaS Inc — Building Automation Software" with ARR)
  // unless an explicit building-systems hardware OEM issuer (Otis, Carrier, Trane, JCI, etc.) is in the banner!
  if (/\b(?:annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|\bndrr?\b|saas)\b/i.test(combined)) {
    if (!hasBldgIssuer && !/\b(?:units?\s+under\s+maintenance|elevator\s+(?:&|and)\s+escalator|commercial\s+hvac|chiller|fire\s+suppression)\b/i.test(combined)) {
      return true;
    }
  }

  // Cold-storage REIT guard: reject cold-storage ONLY if it is a REIT (no HVAC/chiller OEM issuer or equipment terms, or has REIT metrics)
  if (/\bcold-?storage\b/i.test(combined)) {
    const isColdHvac = hasBldgIssuer || /\b(?:chiller|commercial\s+hvac|refrigeration\s+equipment|units?\s+under\s+maintenance)\b/i.test(combined);
    if (!isColdHvac || /\b(?:reit|ffo|affo|same-?store\s+noi|pallet\s+positions?)\b/i.test(combined)) {
      return true;
    }
  }

  if (hasBldgIssuer) return false;
  if (hasBldgTerm) {
    if (NON_BLDG_HARD_PATTERNS.some((re) => re.test(cleanBanner))) return true;
    return false;
  }
  return NON_BLDG_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  key: FieldKey,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (!rowHasUnambiguousScale && expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (key === "FCF_CONV_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) return entry.value * 100;
  const isGrowthKey =
    key === "ORGANIC_GROWTH_PCT" ||
    key === "MA_GROWTH_PCT" ||
    key === "FX_IMPACT_PCT" ||
    key === "REPORTED_GROWTH_PCT";
  if (isGrowthKey) return rowUsesPoints ? entry.value : entry.value * 100;
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeUnit(entry: RawCellEntry): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? 1;
  return entry.value * sc;
}

function colIndexToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function buildRowPctPointsMap(
  periods: Array<{ seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; fields: Map<FieldKey, RawCellEntry> }>,
  sheetScale: number,
): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "SERVICE_MIX_PCT",
    "ORGANIC_GROWTH_PCT",
    "MA_GROWTH_PCT",
    "FX_IMPACT_PCT",
    "REPORTED_GROWTH_PCT",
    "RETENTION_PCT",
    "GROSS_MARGIN_PCT",
    "RD_INTENSITY_PCT",
    "OP_MARGIN_PCT",
    "SERVICE_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "FCF_CONV_PCT",
    "ROIC_PCT",
  ];
  const growthBridgeKeys: FieldKey[] = [
    "ORGANIC_GROWTH_PCT",
    "MA_GROWTH_PCT",
    "FX_IMPACT_PCT",
    "REPORTED_GROWTH_PCT",
  ];
  for (const pk of pctKeys) {
    if (growthBridgeKeys.includes(pk)) continue;
    let hasPoints = false;
    const thresh = pk === "FCF_CONV_PCT" ? 3.0 : 1.0;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) >= thresh) {
        hasPoints = true;
        break;
      }
    }
    map.set(pk, hasPoints);
  }
  const gbVals: number[] = [];
  for (const pb of periods) {
    for (const gk of growthBridgeKeys) {
      const e = pb.fields.get(gk);
      if (e && !e.isPercentFmt && !e.fromPctString && Number.isFinite(e.value) && e.value !== 0) {
        gbVals.push(Math.abs(e.value));
      }
    }
  }
  let growthIsPoints = false;
  if (gbVals.length > 0) {
    const maxAbs = Math.max(...gbVals);
    if (maxAbs > 1.0) {
      growthIsPoints = true;
    } else {
      let yoyDecVotes = 0;
      let yoyPtsVotes = 0;
      for (const sk of ["FY", "H", "Q"] as const) {
        const stepDiff = sk === "FY" ? 1 : sk === "H" ? 2 : 4;
        const grp = periods.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
        for (let i = 1; i < grp.length; i++) {
          const curr = grp[i]!;
          const prev = grp.find((p) => p.seqStep === curr.seqStep - stepDiff);
          if (!prev) continue;
          const pRevE = prev.fields.get("TOTAL_REV");
          const cRevE = curr.fields.get("TOTAL_REV");
          const gE = curr.fields.get("REPORTED_GROWTH_PCT");
          if (pRevE && cRevE && gE && !gE.isPercentFmt && !gE.fromPctString && gE.value !== 0) {
            const pRev = normalizeMoney(pRevE, sheetScale);
            const cRev = normalizeMoney(cRevE, sheetScale);
            if (pRev > 0 && cRev > 0) {
              const yoyPct = ((cRev - pRev) / pRev) * 100;
              const errPts = Math.abs(gE.value - yoyPct);
              const errDec = Math.abs(gE.value * 100 - yoyPct);
              if (errPts < errDec * 0.5) yoyPtsVotes++;
              else if (errDec < errPts * 0.5) yoyDecVotes++;
            }
          }
        }
      }
      if (yoyPtsVotes > yoyDecVotes) growthIsPoints = true;
      else if (yoyDecVotes > yoyPtsVotes) growthIsPoints = false;
      else if (maxAbs <= 0.15) growthIsPoints = false;
      else {
        const smallDecCount = gbVals.filter((v) => v < 0.05).length;
        growthIsPoints = smallDecCount * 2 < gbVals.length;
      }
    }
  }
  for (const gk of growthBridgeKeys) map.set(gk, growthIsPoints);
  return map;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    const grid = new Map<number, Map<number, { raw: string; num?: number; isPercentFmt?: boolean; ccy?: string; addr: string; err?: boolean }>>();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      const rawStr = effVal !== undefined && effVal !== null ? String(effVal).trim() : "";
      if (rawStr) {
        allTexts.push(rawStr);
        if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:\.\d{3})+,\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+,\d{1,2}%?\)?$/.test(rawStr)) euHits++;
        if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:,\d{3})+\.\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+\.\d{1,2}%?\)?$/.test(rawStr)) usHits++;
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err:
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof effVal === "number" && !Number.isFinite(effVal)) ||
          isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 20); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let titleText = "";
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) titleText += (titleText ? " " : "") + cell.raw;
      }
    }
    const bannerText = `${sheet.name.replace(/[_-]+/g, " ")} ${titleText}`.trim();
    const corpus = allTexts.join(" | ");
    if (isNonBldgSysSheet(bannerText, corpus, titleText)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      seriesKey: pc.seriesKey,
      seqStep: pc.seqStep,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: BldgSysAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentVolScale = 1;
    let strongSignals = 0;
    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) label = c1.raw;
      else if (c2?.raw && !/^\d+$/.test(c2.raw)) label = c2.raw;
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isVolHeader =
          /\b(?:units?|portfolio|elevators?|chillers?|installed|volumes?|operational)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isVolHeader) {
          currentVolScale = detectUnitScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentVolScale = 1;
          } else if (
            /\b(?:income\s+statement|profit\s*(?:&|and)\s*loss|balance\s+sheet|cash\s+flow|revenue\s+mix|growth\s+bridge|margin|backlog|debt|leverage|financial\s+summary)\b/i.test(
              label,
            )
          ) {
            currentSectionScale = sheetScale;
            currentVolScale = 1;
          }
        }
        continue;
      }

      const cls = classifyBldgSysRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentVolScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: BldgSysAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const hasExplicitTitle = EXPLICIT_BLDG_ISSUER_OR_TERM_RE.test(stripPeerBenchmarkText(bannerText));
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectBldgSysSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods, sheetScale),
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const titleText = bannerParts.join("\n");
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${titleText}`.trim();
  const fullText = allParts.join("\n");
  const cleanPdfBanner = stripPeerBenchmarkText(bannerText);
  const cleanPdfFull = stripPeerBenchmarkText(fullText);
  if (!fullText || isNonBldgSysSheet(bannerText, fullText, titleText)) return [];
  if (!EXPLICIT_BLDG_ISSUER_OR_TERM_RE.test(cleanPdfBanner) && !EXPLICIT_BLDG_ISSUER_OR_TERM_RE.test(cleanPdfFull)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: BldgSysAuditRef }> }>();
  let strongSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const isUnitOnlyTblBanner =
      /\b(?:units?|portfolio|elevators?|chillers?|installed|volumes?|operational)\b/i.test(tblBanner) && !detectCurrencyFromText(tblBanner);
    const tblScale = isUnitOnlyTblBanner ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblVolInit = isUnitOnlyTblBanner ? (detectUnitScaleFromText(tblBanner) ?? 1) : 1;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentVolScale = tblVolInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const hasAnyNumericCell = row.cells.some(
        (c) => c.rawText && (parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") !== null || isErrorToken(c.rawText)),
      );
      if (!hasAnyNumericCell) {
        const isVolHeader =
          /\b(?:units?|portfolio|elevators?|chillers?|installed|volumes?|operational)\b/i.test(row.label) && !detectCurrencyFromText(row.label);
        if (isVolHeader) {
          currentVolScale = detectUnitScaleFromText(row.label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentVolScale = 1;
          } else if (
            /\b(?:income\s+statement|profit\s*(?:&|and)\s*loss|balance\s+sheet|cash\s+flow|revenue\s+mix|growth\s+bridge|margin|backlog|debt|leverage|financial\s+summary)\b/i.test(
              row.label,
            )
          ) {
            currentSectionScale = tblScale;
            currentVolScale = tblVolInit;
          }
        }
        continue;
      }
      const cls = classifyBldgSysRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentVolScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols
              .map((dc) => ({ dc, cellIdx: dc.idx - headerOffset }))
              .filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const cellText = cell.rawText ?? "";
        if (!cellText) continue;
        const ref: BldgSysAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, { period: dc.period, ann: dc.ann, seq: dc.seq, seriesKey: dc.seriesKey, seqStep: dc.seqStep, isYtdOrPartial: dc.isYtdOrPartial, fields: new Map(), formulaErrors: [] });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cellText)) {
          pb.formulaErrors.push({ label: row.label, raw: cellText, ref });
          continue;
        }
        const parsed = parseNumericToken(cellText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        const rawVal = cls.negateIfPositive && parsed.value > 0 ? -parsed.value : parsed.value;
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: rawVal,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          ccy: parsed.ccy || detectCurrencyFromText(row.label) || tblCcy,
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cellText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  const hasExplicitTitle = EXPLICIT_BLDG_ISSUER_OR_TERM_RE.test(cleanPdfBanner);
  const maxMatched = periods.length > 0 ? Math.max(...periods.map((pb) => pb.fields.size)) : 0;
  if (periods.length === 0 || (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3))) return [];

  return [
    {
      sheetName: "PDF_BuildingSys_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectBldgSysSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods, moneyScale),
      periods,
    },
  ];
}

export function runBuildingSystemsAudit(input: BldgSysAuditInput, opts?: BldgSysAuditOptions): BldgSysAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "building_systems_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  let tables: ParsedSheetTable[] = [];
  if (input.xlsxModel) tables = parseXlsxSheets(input.xlsxModel, opts?.currency);
  if (tables.length === 0 && input.pdfDoc) tables = parsePdfFallback(input.pdfDoc, opts?.currency);

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (opts?.currency || "USD").toUpperCase(),
        subsector: "GENERAL_BUILDING_SYSTEMS",
        subsectorLabel: formatBldgSysSubsectorLabel("GENERAL_BUILDING_SYSTEMS"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: BldgSysAuditCheck[] = [];
  const schedule: BldgSysPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `BLDG-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const unitTol = (mag: number): number => (explicitMat === 0 ? 1e-6 : Math.max(0.5, Math.abs(mag) * 0.0005));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const pushCheck = (chk: Omit<BldgSysAuditCheck, "id" | "currency">) => {
      checks.push({ id: nextId(), currency: ccy, ...chk });
    };

    const distinctCcys = new Set<string>([ccy]);
    for (const pb of tbl.periods) {
      for (const e of pb.fields.values()) if (e.ccy) distinctCcys.add(e.ccy.toUpperCase());
    }
    if (distinctCcys.size > 1) {
      warnings.push(`${tbl.sheetName}: Mixed currency tokens detected (${[...distinctCcys].join(", ")}); verify FX translation consistency.`);
    }

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const periodSchedulesForTable: Array<{
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      sched: BldgSysPeriodSchedule;
      begUnitsRef?: BldgSysAuditRef;
      endUnitsRef?: BldgSysAuditRef;
      begBacklogRef?: BldgSysAuditRef;
      endBacklogRef?: BldgSysAuditRef;
      invCapRef?: BldgSysAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): BldgSysAuditRef[] => {
        const out: BldgSysAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) out.push(...(e.sourceRefs ?? [e.ref]));
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, tbl.moneyScale) : undefined;
      };
      const getU = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeUnit(e) : undefined;
      };
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        const usesPts = tbl.rowPctUsesPoints.get(k) ?? false;
        return e ? normalizePct(e, k, usesPts, expPct, usesPts) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "BLDG_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent ROIC & Leverage proofs.`);
      }

      const serviceRevenue = getM("SERVICE_REV");
      const modernizationRevenue = getM("MOD_REV");
      const newEquipmentRevenue = getM("NEW_EQUIP_REV");
      const totalRevenue = getM("TOTAL_REV");

      const begMaintUnits = getU("BEG_UNITS");
      const unitsAdded = getU("UNITS_ADDED");
      const unitsLost = getU("UNITS_LOST");
      const endMaintUnits = getU("END_UNITS");
      const revPerMaintUnit = getU("REV_PER_UNIT");

      const newOrders = getM("NEW_ORDERS");
      const bookToBill = getU("BOOK_TO_BILL");
      const begBacklog = getM("BEG_BACKLOG");
      const backlogRevRecognized = getM("BACKLOG_REV_REC");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const rdExpense = getM("RD_EXPENSE");
      const sgaExpense = getM("SGA_EXPENSE");
      const operatingIncome = getM("OP_INCOME");
      const serviceOpProfit = getM("SERVICE_OP_PROFIT");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const operatingCashFlow = getM("CFO");
      const capex = getM("CAPEX");
      const freeCashFlow = getM("FCF");
      const adjNetIncome = getM("ADJ_NI");
      const nopat = getM("NOPAT");
      const investedCapital = getM("INVESTED_CAPITAL");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Strict non-negative domain guards (allow negative Net Unit Additions!)
      const isNetUnitsAdded = /\bnet\b/i.test(f.get("UNITS_ADDED")?.ref.label ?? "");
      const nonNegPairs: Array<[FieldKey, string, number | undefined, BldgSysAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["SERVICE_REV", "Service & Maintenance Revenue", serviceRevenue, "MONEY"],
        ["MOD_REV", "Modernization Revenue", modernizationRevenue, "MONEY"],
        ["NEW_EQUIP_REV", "New Equipment Revenue", newEquipmentRevenue, "MONEY"],
        ["BEG_UNITS", "Beginning Maintenance Units", begMaintUnits, "COUNT"],
        ...(isNetUnitsAdded ? [] : ([["UNITS_ADDED", "Maintenance Unit Additions", unitsAdded, "COUNT"]] as Array<[FieldKey, string, number | undefined, BldgSysAuditCheck["unit"]]>)),
        ["END_UNITS", "Ending Maintenance Units", endMaintUnits, "COUNT"],
        ["REV_PER_UNIT", "Revenue per Maintenance Unit", revPerMaintUnit, "RATE"],
        ["NEW_ORDERS", "New Orders / Bookings", newOrders, "MONEY"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "BLDG_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }

      // Disambiguate percentages
      const expSvcOnlyMix = serviceRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (serviceRevenue / totalRevenue) * 100 : undefined;
      const expSvcPlusModMix =
        serviceRevenue !== undefined && modernizationRevenue !== undefined && totalRevenue && totalRevenue > 0
          ? ((serviceRevenue + modernizationRevenue) / totalRevenue) * 100
          : undefined;
      const serviceMixPct = getP("SERVICE_MIX_PCT", expSvcOnlyMix ?? expSvcPlusModMix);

      const organicGrowthPct = getP("ORGANIC_GROWTH_PCT");
      const maGrowthPct = getP("MA_GROWTH_PCT");
      const fxImpactPct = getP("FX_IMPACT_PCT");
      const growthPartsCount = [organicGrowthPct, maGrowthPct, fxImpactPct].filter((x) => x !== undefined).length;
      const expGrowth = growthPartsCount >= 2 ? (organicGrowthPct ?? 0) + (maGrowthPct ?? 0) + (fxImpactPct ?? 0) : undefined;
      const reportedGrowthPct = getP("REPORTED_GROWTH_PCT", expGrowth);

      const portfolioRetentionPct = getP("RETENTION_PCT");
      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);
      const expRdPct = rdExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdExpense) / totalRevenue) * 100 : undefined;
      const rdIntensityPct = getP("RD_INTENSITY_PCT", expRdPct);
      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expSvcMargin = serviceOpProfit !== undefined && serviceRevenue && serviceRevenue > 0 ? (serviceOpProfit / serviceRevenue) * 100 : undefined;
      const serviceMarginPct = getP("SERVICE_MARGIN_PCT", expSvcMargin);
      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);
      const expFcfConvNi = freeCashFlow !== undefined && adjNetIncome && adjNetIncome > 0 ? (freeCashFlow / adjNetIncome) * 100 : undefined;
      const expFcfConvEb = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConvNi ?? expFcfConvEb);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgIc = investedCapital !== undefined && prevPeriod?.sched.investedCapital !== undefined ? (prevPeriod.sched.investedCapital + investedCapital) / 2 : undefined;
      const expRoicEnd = pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 ? ((nopat * pb.ann) / investedCapital) * 100 : undefined;
      const expRoicAvg = pb.ann > 0 && nopat !== undefined && avgIc && avgIc > 0 ? ((nopat * pb.ann) / avgIc) * 100 : undefined;
      const roicPct = getP("ROIC_PCT", expRoicEnd ?? expRoicAvg);

      const pctRangeGuards: Array<[FieldKey, string, number | undefined]> = [
        ["SERVICE_MIX_PCT", "Service & Maintenance Mix %", serviceMixPct],
        ["RETENTION_PCT", "Portfolio Retention %", portfolioRetentionPct],
        ["RD_INTENSITY_PCT", "R&D Intensity %", rdIntensityPct],
      ];
      for (const [k, nm, v] of pctRangeGuards) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "BLDG_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "BLDG_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Gross Margin > 100%`,
          detail: `Gross Margin cannot exceed 100% (reported ${fmtNum(grossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: grossMarginPct,
          variance: grossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT"),
        });
      }

      // 1. BLDG_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["SERVICE_REV", "MOD_REV", "NEW_EQUIP_REV"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalRevenue !== undefined && distinctRevBuckets >= 2) {
        const expRev = (serviceRevenue ?? 0) + (modernizationRevenue ?? 0) + (newEquipmentRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Building Systems Revenue Mix Cross-Foot`,
          detail: ok
            ? `Service + Modernization + New Equipment revenues sum to ${formatBldgSysMoney(expRev, ccy)}, tying Total Revenue ${formatBldgSysMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatBldgSysMoney(expRev, ccy)} vs Total Revenue ${formatBldgSysMoney(totalRevenue, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SERVICE_REV", "MOD_REV", "NEW_EQUIP_REV", "TOTAL_REV"),
        });
      }
      const newOrdersLbl = f.get("NEW_ORDERS")?.ref.label ?? "";
      const ordersScope: "NEW_EQUIP" | "TOTAL" | "UNSPEC" = /\b(?:new\s+equipment|equipment\s+orders?|equipment\s+bookings?|modernization\s+orders?)\b/i.test(
        newOrdersLbl,
      )
        ? "NEW_EQUIP"
        : /\b(?:total\s+orders?|order\s+intake|orders?\s+booked|orders?\s+received)\b/i.test(newOrdersLbl)
          ? "TOTAL"
          : "UNSPEC";

      if (serviceMixPct !== undefined && (expSvcOnlyMix !== undefined || expSvcPlusModMix !== undefined)) {
        const svcMixLbl = f.get("SERVICE_MIX_PCT")?.ref.label ?? "";
        const wantsModMix = /\b(?:mod(?:ernization)?|retrofit)\b/i.test(svcMixLbl);
        const wantsSvcOnlyMix = /\b(?:service|maintenance)\s+(?:only|standalone)\b/i.test(svcMixLbl);
        let chosenMix: number | undefined;
        if (wantsModMix && expSvcPlusModMix !== undefined) {
          chosenMix = expSvcPlusModMix;
        } else if (wantsSvcOnlyMix && expSvcOnlyMix !== undefined) {
          chosenMix = expSvcOnlyMix;
        } else if (expSvcOnlyMix !== undefined && expSvcPlusModMix !== undefined) {
          chosenMix =
            Math.abs(serviceMixPct - expSvcOnlyMix) <= Math.abs(serviceMixPct - expSvcPlusModMix)
              ? expSvcOnlyMix
              : expSvcPlusModMix;
        } else {
          chosenMix = expSvcOnlyMix ?? expSvcPlusModMix;
        }
        if (chosenMix !== undefined) {
          const mixLbl = chosenMix === expSvcPlusModMix ? "Service + Mod" : "Service";
          const diff = serviceMixPct - chosenMix;
          const ok = Math.abs(diff) <= pctTol();
          pushCheck({
            kind: "BLDG_REV_MIX_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: ${mixLbl} Revenue Mix % Proof`,
            detail: ok
              ? `${mixLbl} Mix ${fmtNum(serviceMixPct, 1)}% matches ${mixLbl} ÷ Total Revenue (${fmtNum(chosenMix, 1)}%).`
              : `Reported ${mixLbl} Mix ${fmtNum(serviceMixPct, 1)}% differs from implied ${fmtNum(chosenMix, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
            expectedValue: chosenMix,
            actualValue: serviceMixPct,
            variance: diff,
            unit: "PCT",
            refs: refsOf("SERVICE_REV", "MOD_REV", "TOTAL_REV", "SERVICE_MIX_PCT"),
          });
        }
      }

      // 2. BLDG_ORGANIC_BRIDGE_PROOF
      if (expGrowth !== undefined && reportedGrowthPct !== undefined) {
        const diff = reportedGrowthPct - expGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_ORGANIC_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Revenue Growth Bridge (Organic + M&A + FX)`,
          detail: ok
            ? `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% ties to Organic + M&A + FX (${fmtNum(expGrowth, 2)}%).`
            : `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% differs from bridge sum ${fmtNum(expGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGrowth,
          actualValue: reportedGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ORGANIC_GROWTH_PCT", "MA_GROWTH_PCT", "FX_IMPACT_PCT", "REPORTED_GROWTH_PCT"),
        });
      }

      // 3. BLDG_PORTFOLIO_ROLLFORWARD_PROOF
      if (begMaintUnits !== undefined && endMaintUnits !== undefined && (unitsAdded !== undefined || unitsLost !== undefined)) {
        const expEndU = begMaintUnits + (unitsAdded ?? 0) - Math.abs(unitsLost ?? 0);
        const diff = endMaintUnits - expEndU;
        const ok = Math.abs(diff) <= unitTol(Math.max(endMaintUnits, expEndU));
        pushCheck({
          kind: "BLDG_PORTFOLIO_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Maintenance Portfolio Units Rollforward`,
          detail: ok
            ? `Beg Units (${fmtNum(begMaintUnits, 0)}) + Additions (${fmtNum(unitsAdded ?? 0, 0)}) − Lost (${fmtNum(Math.abs(unitsLost ?? 0), 0)}) = Ending Units (${fmtNum(endMaintUnits, 0)}).`
            : `Implied Ending Units (${fmtNum(expEndU, 0)}) differs from reported (${fmtNum(endMaintUnits, 0)}) by ${fmtNum(diff, 0)}.`,
          expectedValue: expEndU,
          actualValue: endMaintUnits,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_UNITS", "UNITS_ADDED", "UNITS_LOST", "END_UNITS"),
        });
      }

      // 5. BLDG_MAINT_UNIT_ECON_PROOF (Avg or Ending Maintenance Units × Rev/Unit = Service Revenue)
      // RT105-08: Skip when pb.ann === 0 (unquantified YTD); for pb.ann > 1, divide by pb.ann ONLY when REV_PER_UNIT label specifies annual/annualized!
      if (pb.ann > 0 && revPerMaintUnit !== undefined && serviceRevenue !== undefined && (endMaintUnits !== undefined || begMaintUnits !== undefined)) {
        const revPerUnitLbl = f.get("REV_PER_UNIT")?.ref.label ?? "";
        const isExplicitAnnualRpu = /\b(?:annual(?:ized)?|per\s+year|\/yr|\/year)\b/i.test(revPerUnitLbl);
        const rpuDiv = pb.ann > 1 && isExplicitAnnualRpu ? pb.ann : 1;
        const avgUnits = begMaintUnits !== undefined && endMaintUnits !== undefined ? (begMaintUnits + endMaintUnits) / 2 : undefined;
        const expEndRev = endMaintUnits !== undefined ? (endMaintUnits * revPerMaintUnit) / rpuDiv : undefined;
        const expAvgRev = avgUnits !== undefined ? (avgUnits * revPerMaintUnit) / rpuDiv : undefined;
        const chosenExp =
          expAvgRev !== undefined && expEndRev !== undefined
            ? Math.abs(serviceRevenue - expAvgRev) <= Math.abs(serviceRevenue - expEndRev)
              ? expAvgRev
              : expEndRev
            : (expAvgRev ?? expEndRev)!;
        const diff = serviceRevenue - chosenExp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(serviceRevenue), Math.abs(chosenExp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_MAINT_UNIT_ECON_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Maintenance Unit Economics (Units × Rev/Unit = Service Rev)`,
          detail: ok
            ? `Maintained Units × ${formatBldgSysMoney(revPerMaintUnit, ccy)}/unit${rpuDiv > 1 ? ` ÷ ${rpuDiv}` : ""} = ${formatBldgSysMoney(chosenExp, ccy)}, tying Service Revenue ${formatBldgSysMoney(serviceRevenue, ccy)}.`
            : `Units × Rev/Unit (${formatBldgSysMoney(chosenExp, ccy)}) differs from Service Revenue ${formatBldgSysMoney(serviceRevenue, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: chosenExp,
          actualValue: serviceRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_UNITS", "END_UNITS", "REV_PER_UNIT", "SERVICE_REV"),
        });
      }

      // 6. BLDG_ORDERS_BTB_PROOF
      if (newOrders !== undefined && bookToBill !== undefined && ((totalRevenue && totalRevenue > 0) || (newEquipmentRevenue && newEquipmentRevenue > 0))) {
        const btbTotal = totalRevenue && totalRevenue > 0 ? newOrders / totalRevenue : undefined;
        const btbEquip = newEquipmentRevenue && newEquipmentRevenue > 0 ? newOrders / newEquipmentRevenue : undefined;
        const btbLbl = f.get("BOOK_TO_BILL")?.ref.label ?? "";
        const wantsEquipBtb = /\b(?:new\s+equipment|equipment)\b/i.test(btbLbl) || (ordersScope === "NEW_EQUIP" && !/\b(?:total|consolidated|company)\b/i.test(btbLbl));
        const wantsTotalBtb = /\b(?:total|consolidated|company)\b/i.test(btbLbl) || (ordersScope === "TOTAL" && !/\b(?:new\s+equipment|equipment)\b/i.test(btbLbl));
        const chosenBtb =
          wantsEquipBtb && btbEquip !== undefined
            ? btbEquip
            : wantsTotalBtb && btbTotal !== undefined
              ? btbTotal
              : btbTotal !== undefined && btbEquip !== undefined
                ? Math.abs(bookToBill - btbTotal) <= Math.abs(bookToBill - btbEquip)
                  ? btbTotal
                  : btbEquip
                : (btbTotal ?? btbEquip)!;
        const basisLbl = chosenBtb === btbEquip ? "New Equipment Rev" : "Total Rev";
        const diff = bookToBill - chosenBtb;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "BLDG_ORDERS_BTB_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Ratio (Orders ÷ ${basisLbl}) Proof`,
          detail: ok
            ? `Book-to-Bill ${fmtNum(bookToBill, 2)}× matches Orders ÷ ${basisLbl} (${fmtNum(chosenBtb, 2)}×).`
            : `Reported Book-to-Bill ${fmtNum(bookToBill, 2)}× differs from implied ${fmtNum(chosenBtb, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: chosenBtb,
          actualValue: bookToBill,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NEW_ORDERS", chosenBtb === btbEquip ? "NEW_EQUIP_REV" : "TOTAL_REV", "BOOK_TO_BILL"),
        });
      }

      // 7. BLDG_BACKLOG_ROLLFORWARD_PROOF
      const effBlRevRec =
        backlogRevRecognized ??
        (ordersScope === "TOTAL" && totalRevenue !== undefined ? totalRevenue : (newEquipmentRevenue ?? totalRevenue));
      const effBlRevKey: FieldKey =
        backlogRevRecognized !== undefined
          ? "BACKLOG_REV_REC"
          : ordersScope === "TOTAL" && totalRevenue !== undefined
            ? "TOTAL_REV"
            : newEquipmentRevenue !== undefined
              ? "NEW_EQUIP_REV"
              : "TOTAL_REV";
      if (begBacklog !== undefined && endBacklog !== undefined && newOrders !== undefined && effBlRevRec !== undefined) {
        const expEndBl = begBacklog + newOrders - Math.abs(effBlRevRec) + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_BACKLOG_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Equipment & Modernization Backlog Rollforward`,
          detail: ok
            ? `Ending Backlog ${formatBldgSysMoney(endBacklog, ccy)} ties to Beg + Orders − Rev Recognized${backlogFxAdj ? " + FX/Adj" : ""} (${formatBldgSysMoney(expEndBl, ccy)}).`
            : `Reported Ending Backlog ${formatBldgSysMoney(endBacklog, ccy)} differs from rollforward ${formatBldgSysMoney(expEndBl, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "NEW_ORDERS", effBlRevKey, "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 9. BLDG_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − COGS)`,
          detail: ok
            ? `Gross Profit ${formatBldgSysMoney(grossProfit, ccy)} ties to Revenue − Cost of Sales (${formatBldgSysMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatBldgSysMoney(grossProfit, ccy)} differs from implied ${formatBldgSysMoney(expGp, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 10. BLDG_RD_INTENSITY_PROOF
      if (rdExpense !== undefined && totalRevenue && totalRevenue > 0 && rdIntensityPct !== undefined) {
        const expRdi = (Math.abs(rdExpense) / totalRevenue) * 100;
        const diff = rdIntensityPct - expRdi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_RD_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D Intensity % of Revenue Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdIntensityPct, 2)}% matches R&D ÷ Revenue (${fmtNum(expRdi, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdIntensityPct, 2)}% differs from implied ${fmtNum(expRdi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRdi,
          actualValue: rdIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("RD_EXPENSE", "TOTAL_REV", "RD_INTENSITY_PCT"),
        });
      }

      // 11. BLDG_OP_PROFIT_PROOF
      if (grossProfit !== undefined && sgaExpense !== undefined && operatingIncome !== undefined) {
        const mixedRdSga = rdExpense !== undefined && rdExpense !== 0 && sgaExpense !== 0 && Math.sign(rdExpense) !== Math.sign(sgaExpense);
        const mixedCogsOpex =
          cogs !== undefined &&
          cogs !== 0 &&
          ((sgaExpense !== 0 && Math.sign(cogs) !== Math.sign(sgaExpense)) ||
            (rdExpense !== undefined && rdExpense !== 0 && Math.sign(cogs) !== Math.sign(rdExpense)));
        const mixedOpexSign = mixedRdSga || mixedCogsOpex;
        const rdDed = rdExpense !== undefined ? Math.abs(rdExpense) : 0;
        const expEbit = grossProfit - rdDed - Math.abs(sgaExpense);
        const diff = operatingIncome - expEbit;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(operatingIncome), Math.abs(expEbit)));
        const ok = !mixedOpexSign && Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: mixedOpexSign
            ? mixedRdSga
              ? `${pb.period}: Conflicting Sign Convention in R&D vs SG&A`
              : `${pb.period}: Conflicting Sign Convention in COGS vs OpEx`
            : `${pb.period}: Operating Income (EBIT) Bridge`,
          detail: mixedOpexSign
            ? mixedRdSga
              ? `R&D (${formatBldgSysMoney(rdExpense!, ccy)}) and SG&A (${formatBldgSysMoney(sgaExpense, ccy)}) carry opposite signs.`
              : `Cost of Sales (${formatBldgSysMoney(cogs!, ccy)}) and Operating Expenses carry opposite sign conventions.`
            : ok
              ? `Operating Income ${formatBldgSysMoney(operatingIncome, ccy)} ties to Gross Profit − ${rdDed > 0 ? "R&D − " : ""}SG&A (${formatBldgSysMoney(expEbit, ccy)}).`
              : `Reported Operating Income ${formatBldgSysMoney(operatingIncome, ccy)} differs from bridge ${formatBldgSysMoney(expEbit, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expEbit,
          actualValue: operatingIncome,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("COGS", "GROSS_PROFIT", "RD_EXPENSE", "SGA_EXPENSE", "OP_INCOME"),
        });
      }
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% matches EBIT ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }

      // 12. BLDG_SERVICE_MARGIN_PROOF
      if (serviceOpProfit !== undefined && serviceRevenue && serviceRevenue > 0 && serviceMarginPct !== undefined) {
        const expSm = (serviceOpProfit / serviceRevenue) * 100;
        const diff = serviceMarginPct - expSm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_SERVICE_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Service Segment Operating Margin % Proof`,
          detail: ok
            ? `Service Margin ${fmtNum(serviceMarginPct, 2)}% matches Service Op Profit ÷ Service Revenue (${fmtNum(expSm, 2)}%).`
            : `Reported Service Margin ${fmtNum(serviceMarginPct, 2)}% differs from implied ${fmtNum(expSm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSm,
          actualValue: serviceMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SERVICE_OP_PROFIT", "SERVICE_REV", "SERVICE_MARGIN_PCT"),
        });
      }

      // 13. BLDG_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatBldgSysMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatBldgSysMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatBldgSysMoney(adjEbitda, ccy)} differs from bridge ${formatBldgSysMoney(expEb, ccy)} (variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalRevenue && totalRevenue > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalRevenue) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Revenue (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 14. BLDG_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && capex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(capex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatBldgSysMoney(freeCashFlow, ccy)} ties to CFO − CapEx (${formatBldgSysMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatBldgSysMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatBldgSysMoney(expFcf, ccy)}, variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "FCF"),
        });
      }
      let fcfConvBasis: "NI" | "EBITDA" = "NI";
      const fcfConvLbl = f.get("FCF_CONV_PCT")?.ref.label ?? "";
      const wantsFcfEbitda = /\bebitda\b/i.test(fcfConvLbl);
      const wantsFcfNi = /\b(?:net\s+income|adj(?:usted)?\.?\s+ni|earnings?)\b/i.test(fcfConvLbl);
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfConvNi !== undefined || expFcfConvEb !== undefined)) {
        const chosenFcfExp =
          wantsFcfEbitda && expFcfConvEb !== undefined
            ? expFcfConvEb
            : wantsFcfNi && expFcfConvNi !== undefined
              ? expFcfConvNi
              : expFcfConvNi !== undefined && expFcfConvEb !== undefined
                ? Math.abs(fcfConversionPct - expFcfConvNi) <= Math.abs(fcfConversionPct - expFcfConvEb)
                  ? expFcfConvNi
                  : expFcfConvEb
                : (expFcfConvNi ?? expFcfConvEb)!;
        fcfConvBasis = chosenFcfExp === expFcfConvNi ? "NI" : "EBITDA";
        const basisLabel = fcfConvBasis === "NI" ? "Adj. Net Income" : "Adj. EBITDA";
        const diff = fcfConversionPct - chosenFcfExp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Conversion % (FCF ÷ ${basisLabel}) Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ ${basisLabel} (${fmtNum(chosenFcfExp, 1)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(chosenFcfExp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenFcfExp,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", fcfConvBasis === "NI" ? "ADJ_NI" : "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      } else if (wantsFcfEbitda || (expFcfConvNi === undefined && expFcfConvEb !== undefined)) {
        fcfConvBasis = "EBITDA";
      }

      // 15. BLDG_ROIC_PROOF
      if (pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 && roicPct !== undefined) {
        const useAvgIc =
          expRoicAvg !== undefined && expRoicEnd !== undefined && Math.abs(roicPct - expRoicAvg) < Math.abs(roicPct - expRoicEnd);
        const chosenRoic = useAvgIc ? expRoicAvg! : expRoicEnd!;
        const icBasisLbl = useAvgIc ? "Average Invested Capital" : "Invested Capital";
        const roicRefs = refsOf("NOPAT", "INVESTED_CAPITAL", "ROIC_PCT");
        if (useAvgIc && prevPeriod?.invCapRef) roicRefs.unshift(prevPeriod.invCapRef);
        const diff = roicPct - chosenRoic;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "BLDG_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Invested Capital (ROIC) Proof`,
          detail: ok
            ? `ROIC ${fmtNum(roicPct, 2)}% matches Annualized NOPAT ÷ ${icBasisLbl} (${fmtNum(chosenRoic, 2)}%).`
            : `Reported ROIC ${fmtNum(roicPct, 2)}% differs from implied Annualized NOPAT ÷ ${icBasisLbl} (${fmtNum(chosenRoic, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoic,
          actualValue: roicPct,
          variance: diff,
          unit: "PCT",
          refs: roicRefs,
        });
      }

      // 16. BLDG_NET_DEBT_PROOF & BLDG_LEVERAGE_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "BLDG_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatBldgSysMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatBldgSysMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatBldgSysMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatBldgSysMoney(expNd, ccy)}, variance ${formatBldgSysMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt > 0 && netDebtToEbitda !== undefined && netDebtToEbitda >= 0) {
        pushCheck({
          kind: "BLDG_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatBldgSysMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive.`,
          actualValue: netDebtToEbitda,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "BLDG_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Annualized Adj. EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× matches Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // ── 5 Independent Subsector-Tiered AMBER Watches ──
      if (portfolioRetentionPct !== undefined && portfolioRetentionPct < 92.0) {
        pushCheck({
          kind: "BLDG_WATCH_PORTFOLIO_RETENTION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Maintenance Portfolio Retention Erosion (< 92.0%)`,
          detail: `Portfolio Retention ${fmtNum(portfolioRetentionPct, 1)}% fell below the 92.0% institutional elevator/HVAC service retention floor.`,
          expectedValue: 92.0,
          actualValue: portfolioRetentionPct,
          variance: portfolioRetentionPct - 92.0,
          unit: "PCT",
          refs: refsOf("RETENTION_PCT"),
        });
      }
      if (organicGrowthPct !== undefined && organicGrowthPct < 2.0) {
        pushCheck({
          kind: "BLDG_WATCH_PORTFOLIO_RETENTION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Organic Revenue Growth Deceleration (< 2.0%)`,
          detail: `Organic Revenue Growth ${fmtNum(organicGrowthPct, 2)}% fell below the 2.0% building-systems service & equipment growth floor.`,
          expectedValue: 2.0,
          actualValue: organicGrowthPct,
          variance: organicGrowthPct - 2.0,
          unit: "PCT",
          refs: refsOf("ORGANIC_GROWTH_PCT"),
        });
      }

      const btbDenom =
        ordersScope === "NEW_EQUIP" && newEquipmentRevenue && newEquipmentRevenue > 0
          ? newEquipmentRevenue
          : totalRevenue && totalRevenue > 0
            ? totalRevenue
            : newEquipmentRevenue && newEquipmentRevenue > 0
              ? newEquipmentRevenue
              : undefined;
      const btbDenomKey: FieldKey =
        ordersScope === "NEW_EQUIP" && newEquipmentRevenue && newEquipmentRevenue > 0
          ? "NEW_EQUIP_REV"
          : totalRevenue && totalRevenue > 0
            ? "TOTAL_REV"
            : "NEW_EQUIP_REV";
      const effBtb = bookToBill ?? (newOrders !== undefined && btbDenom ? newOrders / btbDenom : undefined);
      if (effBtb !== undefined && effBtb < 0.95) {
        pushCheck({
          kind: "BLDG_WATCH_BOOK_TO_BILL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Below Replacement (< 0.95×)`,
          detail: `Book-to-Bill ${fmtNum(effBtb, 2)}× is below 0.95× — backlog is contracting.`,
          expectedValue: 0.95,
          actualValue: effBtb,
          variance: effBtb - 0.95,
          unit: "RATIO",
          refs: refsOf("BOOK_TO_BILL", "NEW_ORDERS", btbDenomKey),
        });
      }

      const effOpMargin = operatingMarginPct ?? expOpMargin;
      const opFloor =
        tbl.subsector === "ELEVATORS_VERTICAL_TRANSPORT"
          ? 14.0
          : tbl.subsector === "COMMERCIAL_HVAC_THERMAL"
            ? 12.0
            : 13.0;
      if (effOpMargin !== undefined && effOpMargin < opFloor) {
        pushCheck({
          kind: "BLDG_WATCH_OP_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating Margin Compression (< ${opFloor.toFixed(0)}%)`,
          detail: `Operating Margin ${fmtNum(effOpMargin, 1)}% is below the ${opFloor.toFixed(0)}% ${formatBldgSysSubsectorLabel(tbl.subsector)} benchmark.`,
          expectedValue: opFloor,
          actualValue: effOpMargin,
          variance: effOpMargin - opFloor,
          unit: "PCT",
          refs: refsOf("OP_MARGIN_PCT", "OP_INCOME", "TOTAL_REV"),
        });
      }

      const effFcfConv = fcfConversionPct ?? expFcfConvNi ?? expFcfConvEb;
      const fcfFloor = fcfConvBasis === "NI" ? 85.0 : 55.0;
      if (effFcfConv !== undefined && effFcfConv < fcfFloor) {
        pushCheck({
          kind: "BLDG_WATCH_FCF_CONV",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Soft FCF Conversion (< ${fcfFloor.toFixed(0)}%)`,
          detail: `FCF Conversion ${fmtNum(effFcfConv, 1)}% trails the ${fcfFloor.toFixed(0)}% ${fcfConvBasis === "NI" ? "Adj. NI" : "Adj. EBITDA"} cash conversion hurdle.`,
          expectedValue: fcfFloor,
          actualValue: effFcfConv,
          variance: effFcfConv - fcfFloor,
          unit: "PCT",
          refs: refsOf("FCF_CONV_PCT", "FCF", fcfConvBasis === "NI" ? "ADJ_NI" : "ADJ_EBITDA"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      if ((effLev !== undefined && effLev > 3.0) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "BLDG_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> 3.0×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the 3.0× investment-grade building-systems watch ceiling.`
              : `Positive Net Debt (${formatBldgSysMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: 3.0,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - 3.0 : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const effRoic = roicPct ?? expRoicEnd ?? expRoicAvg;
      const sched: BldgSysPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        serviceRevenue,
        modernizationRevenue,
        newEquipmentRevenue,
        totalRevenue,
        serviceMixPct: serviceMixPct ?? expSvcOnlyMix ?? expSvcPlusModMix,
        organicGrowthPct,
        maGrowthPct,
        fxImpactPct,
        reportedGrowthPct,
        begMaintUnits,
        unitsAdded,
        unitsLost,
        endMaintUnits,
        revPerMaintUnit,
        portfolioRetentionPct,
        newOrders,
        bookToBill: effBtb,
        begBacklog,
        backlogRevRecognized,
        backlogFxAdj,
        endBacklog,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        rdExpense,
        rdIntensityPct: rdIntensityPct ?? expRdPct,
        sgaExpense,
        operatingIncome,
        operatingMarginPct: effOpMargin,
        serviceOpProfit,
        serviceMarginPct: serviceMarginPct ?? expSvcMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: adjEbitdaMarginPct ?? expEbitdaMargin,
        operatingCashFlow,
        capex,
        freeCashFlow,
        adjNetIncome,
        fcfConversionPct: effFcfConv,
        nopat,
        investedCapital,
        roicPct: effRoic,
        totalDebt,
        cashAndEquivalents,
        netDebt: effNetDebt,
        netDebtToEbitda: effLev,
      };
      schedule.push(sched);
      periodSchedulesForTable.push({
        ann: pb.ann,
        seq: pb.seq,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        sched,
        begUnitsRef: f.get("BEG_UNITS")?.ref,
        endUnitsRef: f.get("END_UNITS")?.ref,
        begBacklogRef: f.get("BEG_BACKLOG")?.ref,
        endBacklogRef: f.get("END_BACKLOG")?.ref,
        invCapRef: f.get("INVESTED_CAPITAL")?.ref,
      });
    }

    // 4 & 8: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endMaintUnits !== undefined && curr.sched.begMaintUnits !== undefined) {
          const diff = curr.sched.begMaintUnits - prev.sched.endMaintUnits;
          const ok = Math.abs(diff) <= unitTol(Math.max(curr.sched.begMaintUnits, prev.sched.endMaintUnits));
          pushCheck({
            kind: "BLDG_PORTFOLIO_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Maintenance Units Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Units (${fmtNum(curr.sched.begMaintUnits, 0)}) matches ${prev.sched.period} Ending Units (${fmtNum(prev.sched.endMaintUnits, 0)}).`
              : `${curr.sched.period} Beginning Units (${fmtNum(curr.sched.begMaintUnits, 0)}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endMaintUnits, 0)}, variance ${fmtNum(diff, 0)}).`,
            expectedValue: prev.sched.endMaintUnits,
            actualValue: curr.sched.begMaintUnits,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endUnitsRef, curr.begUnitsRef].filter((r): r is BldgSysAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endBacklog !== undefined && curr.sched.begBacklog !== undefined) {
          const diff = curr.sched.begBacklog - prev.sched.endBacklog;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begBacklog), Math.abs(prev.sched.endBacklog)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "BLDG_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatBldgSysMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending Backlog (${formatBldgSysMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatBldgSysMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending (${formatBldgSysMoney(prev.sched.endBacklog, ccy)}, variance ${formatBldgSysMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBacklogRef, curr.begBacklogRef].filter((r): r is BldgSysAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: BldgSysAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial"].includes(k)) n++;
        }
      }
      return n;
    };
    const primaryPop = countPopulated(primarySheet);
    const fullerOther = tables.find((t) => t.sheetName !== primarySheet && countPopulated(t.sheetName) > primaryPop);
    if (fullerOther) {
      warnings.push(
        `Multi-sheet workbook: KPI summary anchored on latest-period sheet '${primarySheet}' (${primaryPop} metrics), which is sparser than '${fullerOther.sheetName}' (${countPopulated(fullerOther.sheetName)} metrics).`,
      );
    }
  }
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof BldgSysPeriodSchedule>(k: K): BldgSysPeriodSchedule[K] | undefined => {
    if (!primarySheet) return undefined;
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (s.sheetName !== primarySheet) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      subsector: primarySub,
      subsectorLabel: formatBldgSysSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue"),
      latestServiceMixPct: latestVal("serviceMixPct"),
      latestOrganicGrowthPct: latestVal("organicGrowthPct"),
      latestEndMaintUnits: latestVal("endMaintUnits"),
      latestPortfolioRetentionPct: latestVal("portfolioRetentionPct"),
      latestBookToBill: latestVal("bookToBill"),
      latestEndBacklog: latestVal("endBacklog"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestOperatingMarginPct: latestVal("operatingMarginPct"),
      latestServiceMarginPct: latestVal("serviceMarginPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestFreeCashFlow: latestVal("freeCashFlow"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestRoicPct: latestVal("roicPct"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function renderBuildingSystemsAuditMarkdown(report: BldgSysAuditReport, meta?: EngagementMetadata): string {
  const ccy = report.metrics.currency;
  const lines: string[] = [
    `# Crossfoot Elevators, HVAC, Building Automation & Fire/Life Safety Systems Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName)}\``,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(
    `- **Subsector:** ${mdCell(report.metrics.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  );
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatBldgSysMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestServiceMixPct !== undefined) lines.push(`- **Service & Maintenance Mix:** ${report.metrics.latestServiceMixPct.toFixed(1)}%`);
  if (report.metrics.latestOrganicGrowthPct !== undefined) lines.push(`- **Organic Revenue Growth:** ${report.metrics.latestOrganicGrowthPct.toFixed(2)}%`);
  if (report.metrics.latestEndMaintUnits !== undefined) lines.push(`- **Units Under Maintenance:** ${Math.round(report.metrics.latestEndMaintUnits).toLocaleString("en-US")}`);
  if (report.metrics.latestBookToBill !== undefined) lines.push(`- **Book-to-Bill:** ${report.metrics.latestBookToBill.toFixed(2)}×`);
  if (report.metrics.latestEndBacklog !== undefined) lines.push(`- **Equipment Backlog:** ${formatBldgSysMoney(report.metrics.latestEndBacklog, ccy)}`);
  if (report.metrics.latestOperatingMarginPct !== undefined) lines.push(`- **Operating (EBIT) Margin:** ${report.metrics.latestOperatingMarginPct.toFixed(1)}%`);
  if (report.metrics.latestServiceMarginPct !== undefined) lines.push(`- **Service Segment Margin:** ${report.metrics.latestServiceMarginPct.toFixed(1)}%`);
  if (report.metrics.latestFcfConversionPct !== undefined) lines.push(`- **FCF Conversion:** ${report.metrics.latestFcfConversionPct.toFixed(1)}%`);
  if (report.metrics.latestRoicPct !== undefined) lines.push(`- **ROIC:** ${report.metrics.latestRoicPct.toFixed(1)}%`);
  if (report.metrics.latestNetDebtToEbitda !== undefined) lines.push(`- **Net Debt / Adj. EBITDA:** ${report.metrics.latestNetDebtToEbitda.toFixed(2)}×`);

  lines.push(``, `## Verification Checks`, `| ID | Period | Status | Check | Detail |`, `| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n") + "\n";
}

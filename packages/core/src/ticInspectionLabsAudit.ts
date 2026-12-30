/**
 * Crossfoot v11.4.0 — Commercial Engine #92:
 * Institutional Testing, Inspection, Certification & Environmental Laboratories (TIC) Audit
 *
 * Covers Global TIC & Product Certification (SGS, Bureau Veritas, Intertek, UL Solutions,
 * Applus+, TÜV SÜD, DEKRA, Kiwa, DNV), Bioanalytical / Environmental / Food & Pharma Labs
 * (Eurofins Scientific, ALS Limited, Element Materials), and Engineering / NDT / Asset
 * Integrity Inspection (Mistras Group, Exponent, Tetra Tech, NV5, SOCOTEC).
 *
 * 16 Algebraic Proofs + 5 Subsector-Tiered AMBER Watches + Complete Domain & Error Guards:
 *  1. TIC_REV_MIX_PROOF               — Testing/Lab + Inspection/Verification + Certification/Advisory = Total Revenue; Testing Mix %
 *  2. TIC_ORGANIC_BRIDGE_PROOF        — Organic Growth % + M&A/Scope Growth % + FX Impact % = Reported Revenue Growth %
 *  3. TIC_LAB_THROUGHPUT_PROOF        — Samples Tested × Revenue per Sample = Testing / Lab Revenue
 *  4. TIC_STAFF_UTILIZATION_PROOF     — Billable Hours × Average Billing Rate = Inspection / Technical Services Revenue
 *  5. TIC_LAB_NETWORK_ROLLFORWARD     — Beg Labs + Labs Opened/Acquired − Labs Closed/Divested = Ending Labs
 *  6. TIC_LAB_NETWORK_CARRYFORWARD    — Consecutive seriesKey & seqStep - 1 Prev Ending Labs = Curr Beginning Labs
 *  7. TIC_BACKLOG_ROLLFORWARD_PROOF   — Beg Backlog + Order Intake/Bookings − Revenue Recognized + Backlog FX/Adj = Ending Backlog
 *  8. TIC_BACKLOG_CARRYFORWARD_PROOF  — Consecutive seriesKey & seqStep - 1 Prev Ending Backlog = Curr Beginning Backlog
 *  9. TIC_STAFF_COST_PROOF            — Staff & Lab Personnel Costs ÷ Total Revenue = Personnel Cost Ratio %
 * 10. TIC_GROSS_MARGIN_PROOF          — Gross Profit = Total Revenue − Cost of Services; Gross Margin %
 * 11. TIC_EBITA_BRIDGE_PROOF          — Adj. EBITA = Operating Income + Acquisition Intangibles Amort + Non-Recurring Adj; Adj. EBITA Margin %
 * 12. TIC_EBITDA_BRIDGE_PROOF         — Adj. EBITDA = Adj. EBITA + Depreciation & RoU Amort (or EBIT + D&A + Adj); Adj. EBITDA Margin %
 * 13. TIC_CAPEX_INTENSITY_PROOF       — Lab & Maintenance CapEx ÷ Total Revenue = CapEx Intensity %
 * 14. TIC_FCF_CONV_PROOF              — Free Cash Flow = CFO − CapEx (− Lease Principal if disclosed); FCF Conversion % (FCF ÷ Adj. EBITA or Adj. EBITDA)
 * 15. TIC_ROIC_PROOF                  — Annualized NOPAT ÷ Invested Capital (or Avg IC) = ROIC / ROCE %
 * 16. TIC_NET_DEBT_PROOF & TIC_LEVERAGE_PROOF — Net Debt = Total Debt − Cash; Net Debt / Annualized Adj. EBITDA
 *
 * 100% MIT/Apache-2.0, zero external dependencies, deterministic browser + CLI execution.
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type TicSubsector =
  | "GLOBAL_TIC_CERTIFICATION"
  | "BIOANALYTICAL_ENV_LABS"
  | "ENGINEERING_NDT_INSPECTION"
  | "GENERAL_TIC_SERVICES";

export type TicAuditCheckKind =
  | "TIC_REV_MIX_PROOF"
  | "TIC_ORGANIC_BRIDGE_PROOF"
  | "TIC_LAB_THROUGHPUT_PROOF"
  | "TIC_STAFF_UTILIZATION_PROOF"
  | "TIC_LAB_NETWORK_ROLLFORWARD_PROOF"
  | "TIC_LAB_NETWORK_CARRYFORWARD_PROOF"
  | "TIC_BACKLOG_ROLLFORWARD_PROOF"
  | "TIC_BACKLOG_CARRYFORWARD_PROOF"
  | "TIC_STAFF_COST_PROOF"
  | "TIC_GROSS_MARGIN_PROOF"
  | "TIC_EBITA_BRIDGE_PROOF"
  | "TIC_EBITDA_BRIDGE_PROOF"
  | "TIC_CAPEX_INTENSITY_PROOF"
  | "TIC_FCF_CONV_PROOF"
  | "TIC_ROIC_PROOF"
  | "TIC_NET_DEBT_PROOF"
  | "TIC_LEVERAGE_PROOF"
  | "TIC_DOMAIN_PROOF"
  | "TIC_EVAL_ERROR"
  | "TIC_WATCH_ORGANIC_GROWTH"
  | "TIC_WATCH_LAB_UTIL"
  | "TIC_WATCH_EBITA_MARGIN"
  | "TIC_WATCH_FCF_CONV"
  | "TIC_WATCH_LEVERAGE";

export interface TicAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface TicAuditCheck {
  id: string;
  kind: TicAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT" | "DAYS" | "RATE";
  currency: string;
  refs: TicAuditRef[];
}

export interface TicPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: TicSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  testingRevenue?: number;
  inspectionRevenue?: number;
  certificationRevenue?: number;
  totalRevenue?: number;
  testingMixPct?: number;
  organicGrowthPct?: number;
  maScopeGrowthPct?: number;
  fxImpactPct?: number;
  reportedGrowthPct?: number;
  samplesTested?: number;
  revPerSample?: number;
  billableHours?: number;
  avgBillingRate?: number;
  labUtilizationPct?: number;
  begLabs?: number;
  labsOpened?: number;
  labsClosed?: number;
  endLabs?: number;
  begBacklog?: number;
  orderIntake?: number;
  backlogRevRecognized?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  staffCost?: number;
  staffCostRatioPct?: number;
  costOfServices?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  acqIntangAmort?: number;
  ebitaAdjustments?: number;
  adjEbita?: number;
  adjEbitaMarginPct?: number;
  depreciationRou?: number;
  totalDa?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  capex?: number;
  capexIntensityPct?: number;
  leasePrincipal?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  dsoDays?: number;
  nopat?: number;
  investedCapital?: number;
  roicPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface TicAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: TicSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestTestingMixPct?: number;
  latestOrganicGrowthPct?: number;
  latestEndLabs?: number;
  latestEndBacklog?: number;
  latestLabUtilizationPct?: number;
  latestStaffCostRatioPct?: number;
  latestGrossMarginPct?: number;
  latestAdjEbitaMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestCapexIntensityPct?: number;
  latestFreeCashFlow?: number;
  latestFcfConversionPct?: number;
  latestRoicPct?: number;
  latestNetDebtToEbitda?: number;
}

export interface TicAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TicAuditMetrics;
  schedule: TicPeriodSchedule[];
  checks: TicAuditCheck[];
  warnings: string[];
}

export interface TicAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface TicAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "TESTING_REV"
  | "INSPECTION_REV"
  | "CERTIFICATION_REV"
  | "TOTAL_REV"
  | "TESTING_MIX_PCT"
  | "ORGANIC_GROWTH_PCT"
  | "MA_SCOPE_PCT"
  | "FX_IMPACT_PCT"
  | "REPORTED_GROWTH_PCT"
  | "SAMPLES_TESTED"
  | "REV_PER_SAMPLE"
  | "BILLABLE_HOURS"
  | "AVG_BILLING_RATE"
  | "LAB_UTIL_PCT"
  | "BEG_LABS"
  | "LABS_OPENED"
  | "LABS_CLOSED"
  | "END_LABS"
  | "BEG_BACKLOG"
  | "ORDER_INTAKE"
  | "BACKLOG_REV_REC"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "STAFF_COST"
  | "STAFF_COST_PCT"
  | "COST_OF_SERVICES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "ACQ_INTANG_AMORT"
  | "EBITA_ADJ"
  | "ADJ_EBITA"
  | "ADJ_EBITA_MARGIN_PCT"
  | "DEPR_ROU"
  | "TOTAL_DA"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "LEASE_PRINCIPAL"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "DSO_DAYS"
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
  ref: TicAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: TicAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: TicSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: TicAuditRef }>;
  }>;
}

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "TESTING_MIX_PCT",
  "ORGANIC_GROWTH_PCT",
  "MA_SCOPE_PCT",
  "FX_IMPACT_PCT",
  "REPORTED_GROWTH_PCT",
  "SAMPLES_TESTED",
  "REV_PER_SAMPLE",
  "BILLABLE_HOURS",
  "AVG_BILLING_RATE",
  "LAB_UTIL_PCT",
  "BEG_LABS",
  "LABS_OPENED",
  "LABS_CLOSED",
  "END_LABS",
  "STAFF_COST_PCT",
  "GROSS_MARGIN_PCT",
  "ADJ_EBITA_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "DSO_DAYS",
  "ROIC_PCT",
  "NET_DEBT_EBITDA",
]);

export function formatTicSubsectorLabel(sub: TicSubsector): string {
  switch (sub) {
    case "GLOBAL_TIC_CERTIFICATION":
      return "Global TIC & Product Certification";
    case "BIOANALYTICAL_ENV_LABS":
      return "Bioanalytical & Environmental Labs";
    case "ENGINEERING_NDT_INSPECTION":
      return "Engineering, NDT & Asset Integrity";
    default:
      return "Testing, Inspection & Certification";
  }
}

export function formatTicMoney(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CHF"
          ? "CHF "
          : currency === "AUD"
            ? "A$"
            : currency === "CAD"
              ? "C$"
              : currency === "JPY"
                ? "¥"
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
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bAUD\b|\bA\$|\bAU\$/i.test(text)) return "AUD";
  if (/\bCAD\b|\bC\$|\bCA\$/i.test(text)) return "CAD";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bUSD\b|\bUS\$|\$/i.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|chf|eur|gbp|usd|\$|€|£)?\s*(?:bn|b)\s*\)/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|chf|eur|gbp|usd|\$|€|£)?\s*(?:mm|m)\s*\)/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|chf|eur|gbp|usd|\$|€|£)?\s*(?:k|'000s?|000s?)\s*\)/i.test(low)) return 1e3;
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
  if (key === "SAMPLES_TESTED" || key === "BILLABLE_HOURS") {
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
  let s = trimmed
    .replace(/^(?:US\$|CA\$|AU\$|CHF|EUR|GBP|USD|CAD|AUD|JPY|C\$|A\$|\$|€|£|¥)\s*/i, "")
    .replace(/\s*(?:USD|EUR|GBP|CHF|CAD|AUD|JPY)$/i, "")
    .replace(/[×xX]$/i, "")
    .replace(/\s*(?:per\s+|\/)\s*(?:samples?|tests?|assays?|hrs?|hours?|days?)$/i, "")
    .replace(/\s*(?:days?|hrs?|hours?|labs?|sites?|samples?|tests?|assays?)$/i, "")
    .replace(/%$/, "")
    .trim();

  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
    s = s.replace(/^(?:US\$|CA\$|AU\$|CHF|EUR|GBP|USD|CAD|AUD|JPY|C\$|A\$|\$|€|£|¥)\s*/i, "").trim();
  } else if (s.startsWith("-")) {
    neg = true;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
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

  // Long-form SEC/IFRS headers: "Year Ended December 31, 2025", "Three/Six/Nine Months Ended ..."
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

function classifyTicRow(label: string): RowClass | null {
  const low = label.trim().toLowerCase();
  if (!low) return null;
  if (/\b(?:per\s+share|\beps\b|diluted\s+shares|share\s+count|dividend\s+per\s+share|stock\s+price)\b/i.test(low)) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:us\$|ca\$|au\$|chf|eur|gbp|usd|c\$|a\$|\$|€|£)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\b(?:dollars?|amount|value)\b/i.test(
      low,
    ) || detectMoneyScaleFromText(low) !== undefined;

  // 1. Organic Revenue Growth Bridge (handle BEFORE Revenue lines; reject monetary FX/M&A impact rows!)
  if (/\borganic(?:\s+constant\s+currency)?\s+(?:revenue\s+|sales\s+)?growth\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance|target|guidance)\b/i.test(low)) {
    return { key: "ORGANIC_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:m&a|acquisition|scope|net\s+acquisitions?)\s+(?:growth|impact|effect|contribution)\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance)\b/i.test(low)) {
    return { key: "MA_SCOPE_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:fx|foreign\s+exchange|currency)\s+(?:growth|impact|effect|translation|contribution)\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:backlog|bps|variance)\b/i.test(low)) {
    return { key: "FX_IMPACT_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:reported|total)\s+(?:revenue|sales)\s+growth\b/i.test(low) && !hasMoneyUnitTag && !/\b(?:bps|variance)\b/i.test(low)) {
    return { key: "REPORTED_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }

  // 2. Lab Sample Throughput & Billable Hours / Billing Rate / Lab Utilization
  if (/\b(?:revenue|rev\.?)\s+per\s+(?:sample|test|assay)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_SAMPLE", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:samples?\s+(?:tested|processed|analyzed|volume)|(?:tests?|assays?)\s+performed|lab(?:oratory)?\s+(?:samples?|tests?\s+performed))\b/i.test(low) && !/%|\b(?:revenue|per\s+sample|change|growth|yoy)\b/i.test(low)) {
    return { key: "SAMPLES_TESTED", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:average\s+)?(?:billing|billable|inspector)\s+rate\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "AVG_BILLING_RATE", priority: 4, isStrongSignal: /\binspector\b/i.test(low) };
  }
  if (/\b(?:billable|inspector|inspection)\s+hours\b/i.test(low) && !/%|\b(?:rate|revenue|change|growth|yoy)\b/i.test(low)) {
    return { key: "BILLABLE_HOURS", priority: 4, isStrongSignal: /\binspector|inspection\b/i.test(low) };
  }
  if (/\b(?:lab(?:oratory)?|testing\s+facility|inspector|technical\s+staff|staff)\s+utilization\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "LAB_UTIL_PCT", priority: 5, isStrongSignal: /\b(?:lab|laboratory|testing\s+facility|inspector)\b/i.test(low) };
  }

  // 3. Laboratory / Testing Facility Network Rollforward (exclude monetary/currency-tagged rows!)
  if (
    /\b(?:accredited\s+)?(?:laboratories|labs|testing\s+facilities|testing\s+labs|tic\s+sites)\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|backlog|capex|cost|utilization|samples?|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_LABS", priority: 5, isStrongSignal: true };
    if (/\b(?:opened|added|acquired|new|start-?ups?)\b/i.test(low)) return { key: "LABS_OPENED", priority: 5, isStrongSignal: true };
    if (/\b(?:closed|divested|consolidated|retired|exited)\b/i.test(low)) return { key: "LABS_CLOSED", priority: 5, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_LABS", priority: 5, isStrongSignal: true };
    return { key: "END_LABS", priority: 4, isStrongSignal: true };
  }

  // 4. Inspection / Testing Backlog Rollforward (reject Order Intake / Revenue ratio!)
  if (
    /\b(?:new\s+)?(?:order\s+intake|tic\s+bookings?|contract\s+bookings?|backlog\s+additions?)\b/i.test(low) &&
    !/%|\/|\b(?:ratio|book-?to-?bill|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "ORDER_INTAKE", priority: 4, isStrongSignal: /\btic\b/i.test(low) };
  }
  if (/\b(?:backlog\s+revenue\s+recognized|revenue\s+recognized\s+from\s+backlog|backlog\s+burn)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "BACKLOG_REV_REC", priority: 4, isStrongSignal: false };
  }
  if (/\bbacklog\b/i.test(low) && /\b(?:fx|foreign\s+exchange|adjustments?|revaluations?|cancellations?)\b/i.test(low) && !/%/.test(low)) {
    const isCancelOnly = /\bcancellations?\b/i.test(low) && !/\b(?:fx|foreign\s+exchange|adjustments?|revaluations?)\b/i.test(low);
    return { key: "BACKLOG_FX_ADJ", priority: 4, additive: true, isStrongSignal: false, negateIfPositive: isCancelOnly };
  }
  if (
    (/\b(?:inspection|testing|certification|contract|project|order)\s+backlog\b/i.test(low) ||
      /^\s*(?:beginning|opening|beg\.?|ending|closing|end\.?)\s+backlog\b/i.test(low)) &&
    !/%|\b(?:capex|additions?|bookings?|burn|recognized|fx|cancellations?|change|growth|yoy)\b/i.test(low)
  ) {
    const isTicBl = /\b(?:inspection|testing|certification)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: isTicBl };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_BACKLOG", priority: 4, isStrongSignal: isTicBl };
    return { key: "END_BACKLOG", priority: 3, isStrongSignal: isTicBl };
  }

  // 5. Testing & Lab Mix %
  if (
    /\b(?:testing|laboratory|lab\s+services?)(?:\s+(?:&|and)\s+(?:lab|analytical))?(?:\s+(?:revenue|sales))?\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share)\b/i.test(low) ||
    (/\b(?:testing|lab(?:oratory)?)\s+(?:revenues?|sales)\b/i.test(low) && /%/.test(low))
  ) {
    if (!/\b(?:software\s+testing|change|growth|yoy|bps|margin)\b/i.test(low)) {
      return { key: "TESTING_MIX_PCT", priority: 5, isStrongSignal: true };
    }
    return null;
  }

  // 6. Staff / Lab Personnel Costs & Cost of Services (match BEFORE Revenue!)
  if (
    /\b(?:staff|personnel|lab(?:oratory)?\s+staff|employee(?:\s+benefits)?)\s+(?:cost|expense)s?\b/i.test(low) &&
    (/%|\(\s*%|\b(?:ratio|as\s+a?\s*%)\b/i.test(low)) &&
    !/\b(?:change|yoy|bps)\b/i.test(low)
  ) {
    return { key: "STAFF_COST_PCT", priority: 4 };
  }
  if (
    (/\b(?:staff|personnel|lab(?:oratory)?\s+personnel|technical\s+staff|employee\s+benefits)\s+(?:costs?|expenses?)\b/i.test(low) ||
      /\bwages\s+(?:and|&)\s+salaries\b/i.test(low)) &&
    !/%|\b(?:ratio|margin|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "STAFF_COST", priority: 4 };
  }
  if (
    /\b(?:cost\s+of\s+(?:services?|sales|revenues?|testing|operations?|goods\s+sold)|direct\s+costs?|\bcogs\b)\b/i.test(low) &&
    !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "COST_OF_SERVICES", priority: 4 };
  }

  // 7. Revenue Mix (handle Total TIC / Total Testing, Inspection & Certification Revenue FIRST!)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebita|ebitda|growth|change|yoy|bps|backlog|capex|per\s+sample|per\s+hour|recognized\s+from\s+backlog|cost\s+of)\b/i;
  if (
    (/\b(?:total\s+(?:testing,?\s+inspection\s*(?:&|and)\s*certification|tic|operating|net)?\s*(?:revenues?|sales|turnover)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|group\s+(?:revenues?|turnover)|net\s+revenues?|revenues?\s+from\s+contracts?\s+with\s+customers?)\b/i.test(
      low,
    ) ||
      /^\s*(?:revenues?|turnover)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !/%|\b(?:margin|growth|change|yoy|bps|cost\s+of|per\s+sample|backlog)\b/i.test(low)
  ) {
    // Allow "Total Testing, Inspection & Certification Revenue" as TOTAL_REV, while NOT stealing single-segment "Total Testing Revenue"!
    const hasSingleSegOnly =
      /\b(?:testing|inspection|certification)\b/i.test(low) &&
      !/\btesting\b.*\binspection\b|\binspection\b.*\bcertification\b|\btic\b/i.test(low);
    if (!hasSingleSegOnly) {
      return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
    }
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  // Route Non-Destructive Testing (NDT) & Asset Integrity to INSPECTION_REV (NOT TESTING_REV!)
  const isNdt = /\b(?:non-?destructive\s+testing|\bndt\b|asset\s+integrity|engineering\s*(?:&|and)\s*environmental\s+consulting)\b/i.test(low);
  const matchesTesting =
    !isNdt &&
    !/\bsoftware\s+testing\b/i.test(low) &&
    /\b(?:testing(?:\s*(?:&|and)\s*lab(?:oratory)?)?|bioanalytical|environmental\s+testing|food\s*(?:&|and)\s*pharma\s+testing|analytical\s+lab(?:oratory)?|lab(?:oratory)?\s+services?)\b/i.test(
      low,
    );
  const matchesInspection =
    isNdt ||
    /\b(?:inspection(?:\s*(?:&|and)\s*verification)?|field\s+inspection|commodity\s+inspection|marine\s*(?:&|and)\s*offshore|technical\s+inspection)\b/i.test(
      low,
    );
  const matchesCertification =
    /\b(?:certification(?:\s*(?:&|and)\s*(?:advisory|assurance|audit))?|iso\s+certification|product\s+certification|assurance\s*(?:&|and)\s*advisory|compliance\s+certification)\b/i.test(
      low,
    );
  const segHitCount = (matchesTesting ? 1 : 0) + (matchesInspection ? 1 : 0) + (matchesCertification ? 1 : 0);
  if (segHitCount === 1 && /\b(?:revenues?|sales|turnover)\b/i.test(low) && !revExcl.test(low)) {
    const isSpecificSubLine =
      /\b(?:bioanalytical|environmental\s+testing|food\s*(?:&|and)\s*pharma|field\s+inspection|commodity\s+inspection|marine\s*(?:&|and)\s*offshore|iso\s+certification|product\s+certification|compliance\s+certification)\b/i.test(
        low,
      ) && !isTotalSub;
    const prio = isTotalSub ? 5 : isSpecificSubLine ? 3 : 4;
    const add = isSpecificSubLine;
    const strongSeg = !/\b(?:software|cybersecurity|it\s+compliance)\b/i.test(low) && !/^\s*compliance\s+certification\b/i.test(low);
    if (matchesTesting) return { key: "TESTING_REV", priority: prio, additive: add, isStrongSignal: strongSeg };
    if (matchesInspection) return { key: "INSPECTION_REV", priority: prio, additive: add, isStrongSignal: strongSeg };
    if (matchesCertification) return { key: "CERTIFICATION_REV", priority: prio, additive: add, isStrongSignal: strongSeg };
  }

  // 8. Gross Profit, EBIT, Adj. EBITA, Adj. EBITDA, NOPAT
  if (
    /\bgross\s+(?:profit\s+)?margin\b/i.test(low) &&
    !/%/.test(low) &&
    hasMoneyUnitTag
  ) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };

  if (/\b(?:adj(?:usted)?\.?\s+)?ebita\s+margin\b/i.test(low) && !/\b(?:ebitda|change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITA_MARGIN_PCT", priority: 5, isStrongSignal: false };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  }
  if (
    /\b(?:ebit\s+before|operating\s+(?:income|profit)\s+(?:before|excl(?:uding)?\.?))\s+amort(?:ization)?\b/i.test(low) &&
    !/%|\/|\b(?:margin|ratio|multiple|capex)\b/i.test(low)
  ) {
    return { key: "ADJ_EBITA", priority: 4 };
  }
  if (
    /\b(?:amortization\s+of\s+(?:acquisition|acquired)\s+intangibles?|acquisition\s+intangibles?\s+amort(?:ization)?|ppa\s+amort(?:ization)?)\b/i.test(low) &&
    !/%|\b(?:ebit\s+before|operating\s+(?:income|profit)\s+(?:before|excl))\b/i.test(low)
  ) {
    return { key: "ACQ_INTANG_AMORT", priority: 4 };
  }
  if (
    /\b(?:ebita\s+adj(?:ustments?)?|restructuring\s*(?:&|and)\s*non-?recurring|non-?recurring\s+(?:items?|adj(?:ustments?)?)|separately\s+disclosed\s+items?|ebitda\s+adj(?:ustments?)?)\b/i.test(
      low,
    ) &&
    !/%/.test(low)
  ) {
    return { key: "EBITA_ADJ", priority: 4 };
  }
  if (
    /\b(?:adj(?:usted)?\.?\s+)?ebita\b/i.test(low) &&
    !/%|\/|\b(?:ev|multiple|ebitda|margin|ratio|debt|leverage|adjustments?|conversion|capex|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "ADJ_EBITA", priority: /\badj/i.test(low) ? 5 : 4 };
  }
  if (
    /\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) &&
    !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|adjustments?|conversion|ebitdar|less\s+capex|capex|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  // RT104-02: Never let "Depreciation & Amortization" hijack DEPR_ROU (exclude `(?:&|and)\s+amort`)!
  if (
    (/\b(?:depreciation(?:\s*(?:&|and)\s*(?:rou|right-?of-?use))?(?:\s+amort(?:ization)?)?)\b/i.test(low) ||
      /\bamort(?:ization)?\s+of\s+(?:rou|right-?of-?use)(?:\s+assets?)?\b/i.test(low)) &&
    !/\bintangibles?\b|(?:&|and)\s+amort(?:ization|\.)?\b/i.test(low) &&
    !/%/.test(low)
  ) {
    return { key: "DEPR_ROU", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation\s*(?:&|and)\s*amort(?:ization|\.)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DA", priority: 4 };
  }
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+operating\s+income)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NOPAT", priority: 4 };
  }
  if (
    /\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) &&
    !/%|\/|\b(?:ev|multiple|ebita|ebitda|margin|cash\s+flow|cfo|after-?tax|nopat|capex|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "OP_INCOME", priority: 4 };
  }

  // 9. CapEx, Cash Flow, DSO, ROIC & Balance Sheet
  if (
    /\b(?:capex|capital\s+expenditures?)\b/i.test(low) &&
    (/%|\(\s*%|\b(?:intensity|as\s+a?\s*%)\b/i.test(low)) &&
    !/\b(?:change|yoy|bps)\b/i.test(low)
  ) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (
    (/\b(?:total\s+)?(?:lab(?:oratory)?\s+|growth\s+|maintenance\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) ||
      /\badditions?\s+to\s+(?:pp&e|property,?\s+plant)\b/i.test(low)) &&
    !/%|\b(?:intensity|ratio|incl(?:uding)?\.?\s+lease|change|growth|yoy)\b/i.test(low)
  ) {
    const isSubCapex = /\b(?:growth|maintenance|sustaining)\b/i.test(low) && !/\btotal\b/i.test(low);
    return { key: "CAPEX", priority: /\btotal\b/i.test(low) ? 5 : isSubCapex ? 3 : 4, additive: isSubCapex };
  }
  if (
    /\b(?:lease\s+principal(?:\s+payments?)?|principal\s+(?:payments?\s+on|repayments?\s+of|portion\s+of)\s+lease|(?:payment|repayment)s?\s+of\s+lease\s+liabilities?|ifrs\s*16\s+lease\s+payments?)\b/i.test(
      low,
    ) &&
    !/%/.test(low)
  ) {
    return { key: "LEASE_PRINCIPAL", priority: 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:days?\s+sales?\s+outstanding|\bdso\b)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "DSO_DAYS", priority: 4 };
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

const EXPLICIT_TIC_ISSUER_OR_TERM_RE =
  /\b(?:sgs(?:\s+s\.?a\.?|\s+group)?|bureau\s+veritas|intertek(?:\s+group)?|eurofins(?:\s+scientific)?|als\s+(?:limited|ltd\.?)|ul\s+solutions|applus\+?|mistras(?:\s+group)?|exponent(?:,?\s+inc)?|tetra\s+tech|nv5(?:\s+global)?|t[uü]v\s+s[uü]d|dekra|element\s+materials|socotec|kiwa|dnv|testing,?\s+inspection\s*(?:&|and)\s*certification|\btic\s+(?:services?|schedule|group|sector)|accredited\s+laboratories|samples?\s+tested|iso\s+certification)\b/i;

const EXPLICIT_TIC_ISSUER_ONLY_RE =
  /\b(?:sgs(?:\s+s\.?a\.?|\s+group)?|bureau\s+veritas|intertek(?:\s+group)?|eurofins(?:\s+scientific)?|als\s+(?:limited|ltd\.?)|ul\s+solutions|applus\+?|mistras(?:\s+group)?|exponent(?:,?\s+inc)?|tetra\s+tech|nv5(?:\s+global)?|t[uü]v\s+s[uü]d|dekra|element\s+materials|socotec|kiwa|dnv)\b/i;

function detectTicSubsector(bannerText: string, corpus: string): TicSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[TicSubsector, number]> = [
    ["GLOBAL_TIC_CERTIFICATION", scoreFor(/\b(?:sgs|bureau\s+veritas|intertek|ul\s+solutions|applus|t[uü]v|dekra|dnv|kiwa|certification|assurance|commodity\s+inspection)\b/i)],
    ["BIOANALYTICAL_ENV_LABS", scoreFor(/\b(?:eurofins|als\s+(?:limited|ltd\.?)|element\s+materials|bioanalytical|environmental\s+testing|food\s*(?:&|and)\s*pharma\s+testing|samples?\s+tested|laboratories)\b/i)],
    ["ENGINEERING_NDT_INSPECTION", scoreFor(/\b(?:mistras|exponent|tetra\s+tech|nv5|socotec|ndt|asset\s+integrity|billable\s+hours|billing\s+rate)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_TIC_SERVICES";
}

function isNonTicSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const bannerLow = bannerText.toLowerCase();
  const titleLow = (titleText || bannerText).toLowerCase();
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  const NON_TIC_PATTERNS = [
    // Healthcare Hospitals & Clinical CRO / Diagnostics (avoid hijacking IQVIA/Labcorp/Quest/Charles River/Medpace/HCA!)
    /\b(?:iqvia|labcorp|quest\s+diagnostics|charles\s+river|wuxi\s+apptec|medpace|icon\s+plc|syneos|clinical\s+trials?|patient\s+visits?|inpatient|admissions?|hca\s+healthcare|tenet\s+healthcare)\b/i,
    // Industrial Gases / Specialty Chemicals (Pillar 84) & Commodity Refining (Pillar 49)
    /\b(?:linde\b|air\s+liquide|air\s+products|sale-?of-?gas\s+backlog|on-?site\s+tonnage|energy\s+cost\s+pass-?through|crack\s+spread|ethylene\s+cracker|valero|lyondellbasell)\b/i,
    // Aerospace MRO & Defense (Pillar 83)
    /\b(?:ge\s+aerospace|safran|rolls-?royce|transdigm|heico|engine\s+flying\s+hours?|shop\s+visits?|ltsa\s+contract|lockheed\s+martin)\b/i,
    // Pure EPC / Aggregates (Pillar 73) & IT Consulting / Staffing (Pillar 54)
    /\b(?:jacobs\s+solutions|fluor\b|quanta\s+services|aecom|mastec|vulcan\s+materials|martin\s+marietta|accenture|manpowergroup|robert\s+half|adecco|randstad|epc\s+backlog)\b/i,
    // Home Improvement / Retail / Storage / OFS / Banks / SaaS / Semis / Cybersecurity
    /\b(?:home\s+depot|lowe'?s|comparable\s+store\s+sales|self-?storage|cold-?storage|revpaf|ffo\s+per\s+share|active\s+rig\s+days|sawlog|timberland|wafer\s+starts|cet1\b|naic\s+rbc|revpar\b|annual\s+recurring\s+revenue|\barr\b|cybersecurity)\b/i,
  ];
  const PRIMARY_NON_TIC_ISSUER_RE =
    /^\s*(?:iqvia|labcorp|quest\s+diagnostics|charles\s+river|wuxi\s+apptec|medpace|icon\s+plc|syneos|hca\s+healthcare|tenet\s+healthcare|linde|air\s+liquide|air\s+products|valero|lyondellbasell|ge\s+aerospace|safran|rolls-?royce|transdigm|heico|lockheed\s+martin|jacobs(?:\s+solutions)?|fluor|quanta\s+services|aecom|mastec|vulcan\s+materials|martin\s+marietta|accenture|manpowergroup|robert\s+half|adecco|randstad|home\s+depot|lowe'?s)\b/i;

  const explicitBannerTic = EXPLICIT_TIC_ISSUER_OR_TERM_RE.test(bannerLow);
  if (explicitBannerTic) {
    const hasTicIssuerInBanner = EXPLICIT_TIC_ISSUER_ONLY_RE.test(bannerLow);
    const titleStartsNonTic = PRIMARY_NON_TIC_ISSUER_RE.test(titleLow);
    const bannerStartsNonTic = PRIMARY_NON_TIC_ISSUER_RE.test(bannerLow);
    // Allow explicit TIC JV (e.g. "Jacobs / Tetra Tech Joint Venture — TIC") when a named TIC issuer is present,
    // while rejecting pure non-TIC issuers (e.g. "Medpace Holdings — Clinical Trials & Accredited Laboratories" or tab "Summary" + "IQVIA ...")!
    if ((titleStartsNonTic || bannerStartsNonTic) && !hasTicIssuerInBanner) return true;
    return false;
  }
  return NON_TIC_PATTERNS.some((re) => re.test(combined));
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
  // RT104-07: Never silently self-heal a 100x typo inside a row whose scale is already unambiguously points!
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
    key === "MA_SCOPE_PCT" ||
    key === "FX_IMPACT_PCT" ||
    key === "REPORTED_GROWTH_PCT";
  if (isGrowthKey) {
    return rowUsesPoints ? entry.value : entry.value * 100;
  }
  // RT104-07: When the row unambiguously uses percentage points, keep small values (< 0.25) in points!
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
    "TESTING_MIX_PCT",
    "ORGANIC_GROWTH_PCT",
    "MA_SCOPE_PCT",
    "FX_IMPACT_PCT",
    "REPORTED_GROWTH_PCT",
    "LAB_UTIL_PCT",
    "STAFF_COST_PCT",
    "GROSS_MARGIN_PCT",
    "ADJ_EBITA_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "CAPEX_INTENSITY_PCT",
    "FCF_CONV_PCT",
    "ROIC_PCT",
  ];
  const growthBridgeKeys: FieldKey[] = [
    "ORGANIC_GROWTH_PCT",
    "MA_SCOPE_PCT",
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
      else if (maxAbs <= 0.25 && gbVals.some((v) => v <= 0.08)) growthIsPoints = false;
      else {
        const smallDecCount = gbVals.filter((v) => v <= 0.05).length;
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
    if (isNonTicSheet(bannerText, corpus, titleText)) continue;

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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: TicAuditRef }>,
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
          /\b(?:labs?|laboratories|samples?|hours|headcount|units?|volumes?|operational)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isVolHeader) {
          const vScale = detectUnitScaleFromText(label);
          currentVolScale = vScale ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentVolScale = 1;
          } else if (
            /\b(?:income\s+statement|profit\s*(?:&|and)\s*loss|balance\s+sheet|cash\s+flow|revenue\s+mix|growth\s+bridge|margin|capex|capital\s+allocation|backlog|debt|leverage|financial\s+summary)\b/i.test(
              label,
            )
          ) {
            currentSectionScale = sheetScale;
            currentVolScale = 1;
          }
        }
        continue;
      }

      const cls = classifyTicRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentVolScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: TicAuditRef = { sheet: sheet.name, address: cell.addr, label };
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

    const hasExplicitTitle = EXPLICIT_TIC_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectTicSubsector(bannerText, corpus),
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
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${bannerParts.join("\n")}`.trim();
  const titleText = bannerParts.join("\n");
  const fullText = allParts.join("\n");
  if (!fullText || isNonTicSheet(bannerText, fullText, titleText)) return [];
  if (!EXPLICIT_TIC_ISSUER_OR_TERM_RE.test(bannerText) && !EXPLICIT_TIC_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: TicAuditRef }> }>();
  let strongSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectMoneyScaleFromText(tblBanner) ?? moneyScale;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyTicRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, tblScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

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
        const ref: TicAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
  const hasExplicitTitle = EXPLICIT_TIC_ISSUER_OR_TERM_RE.test(bannerText);
  const maxMatched = periods.length > 0 ? Math.max(...periods.map((pb) => pb.fields.size)) : 0;
  if (periods.length === 0 || (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3))) return [];

  return [
    {
      sheetName: "PDF_TIC_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectTicSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods, moneyScale),
      periods,
    },
  ];
}

export function runTicInspectionLabsAudit(input: TicAuditInput, opts?: TicAuditOptions): TicAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "tic_schedule.xlsx";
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
        subsector: "GENERAL_TIC_SERVICES",
        subsectorLabel: formatTicSubsectorLabel("GENERAL_TIC_SERVICES"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: TicAuditCheck[] = [];
  const schedule: TicPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `TIC-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const countTol = (): number => (explicitMat === 0 ? 1e-6 : 0.5);

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const pushCheck = (chk: Omit<TicAuditCheck, "id" | "currency">) => {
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
      sched: TicPeriodSchedule;
      begLabsRef?: TicAuditRef;
      endLabsRef?: TicAuditRef;
      begBacklogRef?: TicAuditRef;
      endBacklogRef?: TicAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): TicAuditRef[] => {
        const out: TicAuditRef[] = [];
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
          kind: "TIC_EVAL_ERROR",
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

      const testingRevenue = getM("TESTING_REV");
      const inspectionRevenue = getM("INSPECTION_REV");
      const certificationRevenue = getM("CERTIFICATION_REV");
      const totalRevenue = getM("TOTAL_REV");

      const samplesTested = getU("SAMPLES_TESTED");
      const revPerSample = getU("REV_PER_SAMPLE");
      const billableHours = getU("BILLABLE_HOURS");
      const avgBillingRate = getU("AVG_BILLING_RATE");

      const begLabs = getU("BEG_LABS");
      const labsOpened = getU("LABS_OPENED");
      const labsClosed = getU("LABS_CLOSED");
      const endLabs = getU("END_LABS");

      const begBacklog = getM("BEG_BACKLOG");
      const orderIntake = getM("ORDER_INTAKE");
      const backlogRevRecognized = getM("BACKLOG_REV_REC");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");

      const staffCost = getM("STAFF_COST");
      const costOfServices = getM("COST_OF_SERVICES");
      const grossProfit = getM("GROSS_PROFIT");
      const operatingIncome = getM("OP_INCOME");
      const acqIntangAmort = getM("ACQ_INTANG_AMORT");
      const ebitaAdjustments = getM("EBITA_ADJ");
      const adjEbita = getM("ADJ_EBITA");
      const depreciationRou = getM("DEPR_ROU");
      const totalDa = getM("TOTAL_DA");
      const adjEbitda = getM("ADJ_EBITDA");

      const capex = getM("CAPEX");
      const leasePrincipal = getM("LEASE_PRINCIPAL");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");
      const dsoDays = getU("DSO_DAYS");
      const nopat = getM("NOPAT");
      const investedCapital = getM("INVESTED_CAPITAL");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, TicAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["TESTING_REV", "Testing & Lab Revenue", testingRevenue, "MONEY"],
        ["INSPECTION_REV", "Inspection Revenue", inspectionRevenue, "MONEY"],
        ["CERTIFICATION_REV", "Certification Revenue", certificationRevenue, "MONEY"],
        ["SAMPLES_TESTED", "Samples Tested", samplesTested, "COUNT"],
        ["REV_PER_SAMPLE", "Revenue per Sample", revPerSample, "RATE"],
        ["BILLABLE_HOURS", "Billable Hours", billableHours, "COUNT"],
        ["AVG_BILLING_RATE", "Average Billing Rate", avgBillingRate, "RATE"],
        ["BEG_LABS", "Beginning Laboratories", begLabs, "COUNT"],
        ["LABS_OPENED", "Laboratories Opened / Acquired", labsOpened, "COUNT"],
        ["END_LABS", "Ending Laboratories", endLabs, "COUNT"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["ORDER_INTAKE", "Order Intake / Bookings", orderIntake, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["DSO_DAYS", "Days Sales Outstanding (DSO)", dsoDays, "DAYS"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "TIC_DOMAIN_PROOF",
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
      const expTestingMix = testingRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (testingRevenue / totalRevenue) * 100 : undefined;
      const testingMixPct = getP("TESTING_MIX_PCT", expTestingMix);

      const organicGrowthPct = getP("ORGANIC_GROWTH_PCT");
      const maScopeGrowthPct = getP("MA_SCOPE_PCT");
      const fxImpactPct = getP("FX_IMPACT_PCT");
      const growthPartsCount = [organicGrowthPct, maScopeGrowthPct, fxImpactPct].filter((x) => x !== undefined).length;
      const expGrowth = growthPartsCount >= 2 ? (organicGrowthPct ?? 0) + (maScopeGrowthPct ?? 0) + (fxImpactPct ?? 0) : undefined;
      const reportedGrowthPct = getP("REPORTED_GROWTH_PCT", expGrowth);

      const labUtilizationPct = getP("LAB_UTIL_PCT");
      const expStaffPct = staffCost !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(staffCost) / totalRevenue) * 100 : undefined;
      const staffCostRatioPct = getP("STAFF_COST_PCT", expStaffPct);
      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);
      const expEbitaMargin = adjEbita !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbita / totalRevenue) * 100 : undefined;
      const adjEbitaMarginPct = getP("ADJ_EBITA_MARGIN_PCT", expEbitaMargin);
      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);
      const expCapexInt = capex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(capex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfConvEbita = freeCashFlow !== undefined && adjEbita && adjEbita > 0 ? (freeCashFlow / adjEbita) * 100 : undefined;
      const expFcfConvEbitda = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConvEbita ?? expFcfConvEbitda);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgIc = investedCapital !== undefined && prevPeriod?.sched.investedCapital !== undefined ? (prevPeriod.sched.investedCapital + investedCapital) / 2 : undefined;
      const expRoicEnd = pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 ? ((nopat * pb.ann) / investedCapital) * 100 : undefined;
      const expRoicAvg = pb.ann > 0 && nopat !== undefined && avgIc && avgIc > 0 ? ((nopat * pb.ann) / avgIc) * 100 : undefined;
      const roicPct = getP("ROIC_PCT", expRoicEnd ?? expRoicAvg);

      // Percentage range domain guards
      const pctRangeGuards: Array<[FieldKey, string, number | undefined]> = [
        ["TESTING_MIX_PCT", "Testing & Lab Mix %", testingMixPct],
        ["LAB_UTIL_PCT", "Laboratory Utilization %", labUtilizationPct],
        ["STAFF_COST_PCT", "Staff Cost Ratio %", staffCostRatioPct],
        ["CAPEX_INTENSITY_PCT", "CapEx Intensity %", capexIntensityPct],
      ];
      for (const [k, nm, v] of pctRangeGuards) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "TIC_DOMAIN_PROOF",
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
          kind: "TIC_DOMAIN_PROOF",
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

      // 1. TIC_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["TESTING_REV", "INSPECTION_REV", "CERTIFICATION_REV"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalRevenue !== undefined && distinctRevBuckets >= 2) {
        const expRev = (testingRevenue ?? 0) + (inspectionRevenue ?? 0) + (certificationRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: TIC Service Line Revenue Mix Cross-Foot`,
          detail: ok
            ? `Testing + Inspection + Certification revenues sum to ${formatTicMoney(expRev, ccy)}, tying Total Revenue ${formatTicMoney(totalRevenue, ccy)}.`
            : `Service line revenues sum to ${formatTicMoney(expRev, ccy)} vs Total Revenue ${formatTicMoney(totalRevenue, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TESTING_REV", "INSPECTION_REV", "CERTIFICATION_REV", "TOTAL_REV"),
        });
      }
      if (testingRevenue !== undefined && totalRevenue && totalRevenue > 0 && testingMixPct !== undefined) {
        const expTm = (testingRevenue / totalRevenue) * 100;
        const diff = testingMixPct - expTm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Testing & Lab Revenue Mix % Proof`,
          detail: ok
            ? `Testing Mix ${fmtNum(testingMixPct, 1)}% matches Testing Revenue ÷ Total Revenue (${fmtNum(expTm, 1)}%).`
            : `Reported Testing Mix ${fmtNum(testingMixPct, 1)}% differs from implied ${fmtNum(expTm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expTm,
          actualValue: testingMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TESTING_REV", "TOTAL_REV", "TESTING_MIX_PCT"),
        });
      }

      // 2. TIC_ORGANIC_BRIDGE_PROOF
      if (expGrowth !== undefined && reportedGrowthPct !== undefined) {
        const diff = reportedGrowthPct - expGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_ORGANIC_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: TIC Revenue Growth Bridge (Organic + M&A/Scope + FX)`,
          detail: ok
            ? `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% ties to Organic + M&A/Scope + FX (${fmtNum(expGrowth, 2)}%).`
            : `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% differs from bridge sum ${fmtNum(expGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGrowth,
          actualValue: reportedGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ORGANIC_GROWTH_PCT", "MA_SCOPE_PCT", "FX_IMPACT_PCT", "REPORTED_GROWTH_PCT"),
        });
      }

      // 3. TIC_LAB_THROUGHPUT_PROOF (Samples Tested × Revenue per Sample = Testing Revenue)
      if (samplesTested !== undefined && revPerSample !== undefined && testingRevenue !== undefined) {
        const expTestRev = samplesTested * revPerSample;
        const diff = testingRevenue - expTestRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(testingRevenue), Math.abs(expTestRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_LAB_THROUGHPUT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Lab Throughput Proof (Samples Tested × Rev/Sample = Testing Rev)`,
          detail: ok
            ? `${samplesTested.toLocaleString("en-US")} samples × ${formatTicMoney(revPerSample, ccy)}/sample = ${formatTicMoney(expTestRev, ccy)}, tying Testing Revenue ${formatTicMoney(testingRevenue, ccy)}.`
            : `Samples × Rev/Sample (${formatTicMoney(expTestRev, ccy)}) differs from Testing Revenue ${formatTicMoney(testingRevenue, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expTestRev,
          actualValue: testingRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SAMPLES_TESTED", "REV_PER_SAMPLE", "TESTING_REV"),
        });
      }

      // 4. TIC_STAFF_UTILIZATION_PROOF (Billable Hours × Average Billing Rate = Inspection Revenue)
      if (billableHours !== undefined && avgBillingRate !== undefined && inspectionRevenue !== undefined) {
        const expInspRev = billableHours * avgBillingRate;
        const diff = inspectionRevenue - expInspRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(inspectionRevenue), Math.abs(expInspRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_STAFF_UTILIZATION_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Inspector Billing Proof (Billable Hours × Avg Rate = Inspection Rev)`,
          detail: ok
            ? `${billableHours.toLocaleString("en-US")} hrs × ${formatTicMoney(avgBillingRate, ccy)}/hr = ${formatTicMoney(expInspRev, ccy)}, tying Inspection Revenue ${formatTicMoney(inspectionRevenue, ccy)}.`
            : `Hours × Billing Rate (${formatTicMoney(expInspRev, ccy)}) differs from Inspection Revenue ${formatTicMoney(inspectionRevenue, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expInspRev,
          actualValue: inspectionRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BILLABLE_HOURS", "AVG_BILLING_RATE", "INSPECTION_REV"),
        });
      }

      // 5. TIC_LAB_NETWORK_ROLLFORWARD_PROOF
      if (begLabs !== undefined && endLabs !== undefined && (labsOpened !== undefined || labsClosed !== undefined)) {
        const expEndLabs = begLabs + (labsOpened ?? 0) - Math.abs(labsClosed ?? 0);
        const diff = endLabs - expEndLabs;
        const ok = Math.abs(diff) <= countTol();
        pushCheck({
          kind: "TIC_LAB_NETWORK_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Accredited Laboratory Network Rollforward`,
          detail: ok
            ? `Beg Labs (${fmtNum(begLabs, 0)}) + Opened/Acquired (${fmtNum(labsOpened ?? 0, 0)}) − Closed (${fmtNum(Math.abs(labsClosed ?? 0), 0)}) = Ending Labs (${fmtNum(endLabs, 0)}).`
            : `Implied Ending Labs (${fmtNum(expEndLabs, 0)}) differs from reported (${fmtNum(endLabs, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndLabs,
          actualValue: endLabs,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_LABS", "LABS_OPENED", "LABS_CLOSED", "END_LABS"),
        });
      }

      // 7. TIC_BACKLOG_ROLLFORWARD_PROOF
      const effBlRevRec = backlogRevRecognized ?? totalRevenue;
      if (begBacklog !== undefined && endBacklog !== undefined && orderIntake !== undefined && effBlRevRec !== undefined) {
        const expEndBl = begBacklog + orderIntake - Math.abs(effBlRevRec) + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_BACKLOG_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Inspection & Testing Backlog Rollforward`,
          detail: ok
            ? `Ending Backlog ${formatTicMoney(endBacklog, ccy)} ties to Beg + Order Intake − Revenue Recognized${backlogFxAdj ? " + FX/Adj" : ""} (${formatTicMoney(expEndBl, ccy)}).`
            : `Reported Ending Backlog ${formatTicMoney(endBacklog, ccy)} differs from rollforward ${formatTicMoney(expEndBl, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "ORDER_INTAKE", backlogRevRecognized !== undefined ? "BACKLOG_REV_REC" : "TOTAL_REV", "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 9. TIC_STAFF_COST_PROOF
      if (staffCost !== undefined && totalRevenue && totalRevenue > 0 && staffCostRatioPct !== undefined) {
        const expScr = (Math.abs(staffCost) / totalRevenue) * 100;
        const diff = staffCostRatioPct - expScr;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_STAFF_COST_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Staff & Lab Personnel Cost Ratio % Proof`,
          detail: ok
            ? `Staff Cost Ratio ${fmtNum(staffCostRatioPct, 2)}% matches Staff Cost ÷ Revenue (${fmtNum(expScr, 2)}%).`
            : `Reported Staff Cost Ratio ${fmtNum(staffCostRatioPct, 2)}% differs from implied ${fmtNum(expScr, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expScr,
          actualValue: staffCostRatioPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("STAFF_COST", "TOTAL_REV", "STAFF_COST_PCT"),
        });
      }

      // 10. TIC_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && costOfServices !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(costOfServices);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − Cost of Services)`,
          detail: ok
            ? `Gross Profit ${formatTicMoney(grossProfit, ccy)} ties to Revenue − Cost of Services (${formatTicMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatTicMoney(grossProfit, ccy)} differs from implied ${formatTicMoney(expGp, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COST_OF_SERVICES", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_GROSS_MARGIN_PROOF",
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

      // 11. TIC_EBITA_BRIDGE_PROOF (Operating Income + Acq Intangibles Amort + Non-Recurring Adj = Adj. EBITA)
      if (operatingIncome !== undefined && adjEbita !== undefined && (acqIntangAmort !== undefined || ebitaAdjustments !== undefined)) {
        const expEbita = operatingIncome + Math.abs(acqIntangAmort ?? 0) + (ebitaAdjustments ?? 0);
        const diff = adjEbita - expEbita;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbita), Math.abs(expEbita)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_EBITA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITA Bridge (EBIT + PPA Amort + Adj)`,
          detail: ok
            ? `Adjusted EBITA ${formatTicMoney(adjEbita, ccy)} ties to EBIT + Acq. Intangibles Amort${ebitaAdjustments ? " + Adj" : ""} (${formatTicMoney(expEbita, ccy)}).`
            : `Reported Adjusted EBITA ${formatTicMoney(adjEbita, ccy)} differs from bridge ${formatTicMoney(expEbita, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expEbita,
          actualValue: adjEbita,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "ACQ_INTANG_AMORT", "EBITA_ADJ", "ADJ_EBITA"),
        });
      }
      if (adjEbita !== undefined && totalRevenue && totalRevenue > 0 && adjEbitaMarginPct !== undefined) {
        const expEm = (adjEbita / totalRevenue) * 100;
        const diff = adjEbitaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_EBITA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITA Margin % Proof`,
          detail: ok
            ? `Adj. EBITA Margin ${fmtNum(adjEbitaMarginPct, 2)}% matches Adj. EBITA ÷ Revenue (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITA Margin ${fmtNum(adjEbitaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITA", "TOTAL_REV", "ADJ_EBITA_MARGIN_PCT"),
        });
      }

      // 12. TIC_EBITDA_BRIDGE_PROOF (Adj. EBITA + Depr/RoU = Adj. EBITDA, OR EBIT + Total D&A + Adj = Adj. EBITDA)
      if (adjEbitda !== undefined && adjEbita !== undefined && depreciationRou !== undefined) {
        const expEbitda = adjEbita + Math.abs(depreciationRou);
        const diff = adjEbitda - expEbitda;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEbitda)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (Adj. EBITA + Depr & RoU)`,
          detail: ok
            ? `Adjusted EBITDA ${formatTicMoney(adjEbitda, ccy)} ties to Adj. EBITA + Depr & RoU (${formatTicMoney(expEbitda, ccy)}).`
            : `Reported Adjusted EBITDA ${formatTicMoney(adjEbitda, ccy)} differs from bridge ${formatTicMoney(expEbitda, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expEbitda,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ADJ_EBITA", "DEPR_ROU", "ADJ_EBITDA"),
        });
      } else if (adjEbitda !== undefined && operatingIncome !== undefined && totalDa !== undefined) {
        const expEbitda = operatingIncome + Math.abs(totalDa) + (ebitaAdjustments ?? 0);
        const diff = adjEbitda - expEbitda;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEbitda)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatTicMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitaAdjustments ? " + Adj" : ""} (${formatTicMoney(expEbitda, ccy)}).`
            : `Reported Adjusted EBITDA ${formatTicMoney(adjEbitda, ccy)} differs from bridge ${formatTicMoney(expEbitda, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expEbitda,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "TOTAL_DA", "EBITA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalRevenue && totalRevenue > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalRevenue) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_EBITDA_BRIDGE_PROOF",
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

      // 13. TIC_CAPEX_INTENSITY_PROOF
      if (capex !== undefined && totalRevenue && totalRevenue > 0 && capexIntensityPct !== undefined) {
        const expCi = (Math.abs(capex) / totalRevenue) * 100;
        const diff = capexIntensityPct - expCi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_CAPEX_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Lab CapEx Intensity % of Revenue Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% matches CapEx ÷ Revenue (${fmtNum(expCi, 2)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% differs from implied ${fmtNum(expCi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCi,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // 14. TIC_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && capex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(capex) - Math.abs(leasePrincipal ?? 0);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx${leasePrincipal !== undefined ? " − Lease Principal" : ""}) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatTicMoney(freeCashFlow, ccy)} ties to CFO − CapEx${leasePrincipal !== undefined ? " − Lease Principal" : ""} (${formatTicMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatTicMoney(freeCashFlow, ccy)} differs from implied ${formatTicMoney(expFcf, ccy)} (variance ${formatTicMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "LEASE_PRINCIPAL", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfConvEbita !== undefined || expFcfConvEbitda !== undefined)) {
        const chosenFcfExp =
          expFcfConvEbita !== undefined && expFcfConvEbitda !== undefined
            ? Math.abs(fcfConversionPct - expFcfConvEbita) <= Math.abs(fcfConversionPct - expFcfConvEbitda)
              ? expFcfConvEbita
              : expFcfConvEbitda
            : (expFcfConvEbita ?? expFcfConvEbitda)!;
        const basisLabel = chosenFcfExp === expFcfConvEbita ? "Adj. EBITA" : "Adj. EBITDA";
        const diff = fcfConversionPct - chosenFcfExp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_FCF_CONV_PROOF",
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
          refs: refsOf("FCF", "ADJ_EBITA", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }

      // 15. TIC_ROIC_PROOF
      if (pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 && roicPct !== undefined) {
        const chosenRoic =
          expRoicAvg !== undefined && expRoicEnd !== undefined && Math.abs(roicPct - expRoicAvg) < Math.abs(roicPct - expRoicEnd)
            ? expRoicAvg
            : expRoicEnd!;
        const diff = roicPct - chosenRoic;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "TIC_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Invested Capital (ROIC / ROCE) Proof`,
          detail: ok
            ? `ROIC ${fmtNum(roicPct, 2)}% matches Annualized NOPAT ÷ Invested Capital (${fmtNum(chosenRoic, 2)}%).`
            : `Reported ROIC ${fmtNum(roicPct, 2)}% differs from implied ${fmtNum(chosenRoic, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoic,
          actualValue: roicPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NOPAT", "INVESTED_CAPITAL", "ROIC_PCT"),
        });
      }

      // 16. TIC_NET_DEBT_PROOF & TIC_LEVERAGE_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIC_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatTicMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatTicMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatTicMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatTicMoney(expNd, ccy)}, variance ${formatTicMoney(diff, ccy)}).`,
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
          kind: "TIC_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatTicMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive.`,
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
          kind: "TIC_LEVERAGE_PROOF",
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

      // ── 5 Subsector-Tiered AMBER Watches ──
      if (organicGrowthPct !== undefined && organicGrowthPct < 3.0) {
        pushCheck({
          kind: "TIC_WATCH_ORGANIC_GROWTH",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sub-Benchmark Organic Growth (< 3.0%)`,
          detail: `Organic Revenue Growth ${fmtNum(organicGrowthPct, 2)}% trails the 3.0% TIC inflation-plus volume benchmark.`,
          expectedValue: 3.0,
          actualValue: organicGrowthPct,
          variance: organicGrowthPct - 3.0,
          unit: "PCT",
          refs: refsOf("ORGANIC_GROWTH_PCT"),
        });
      }

      const effStaffPct = staffCostRatioPct ?? expStaffPct;
      const staffCap =
        tbl.subsector === "BIOANALYTICAL_ENV_LABS"
          ? 52.0
          : tbl.subsector === "ENGINEERING_NDT_INSPECTION"
            ? 60.0
            : 55.0;
      if (labUtilizationPct !== undefined && labUtilizationPct < 75.0) {
        pushCheck({
          kind: "TIC_WATCH_LAB_UTIL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Laboratory / Staff Utilization (< 75.0%)`,
          detail: `Lab Utilization ${fmtNum(labUtilizationPct, 1)}% is below the 75.0% institutional TIC throughput floor.`,
          expectedValue: 75.0,
          actualValue: labUtilizationPct,
          variance: labUtilizationPct - 75.0,
          unit: "PCT",
          refs: refsOf("LAB_UTIL_PCT"),
        });
      }
      if (effStaffPct !== undefined && effStaffPct > staffCap) {
        pushCheck({
          kind: "TIC_WATCH_LAB_UTIL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Staff Cost Ratio (> ${staffCap.toFixed(0)}%)`,
          detail: `Staff Cost Ratio ${fmtNum(effStaffPct, 1)}% exceeds the ${staffCap.toFixed(0)}% ${formatTicSubsectorLabel(tbl.subsector)} benchmark.`,
          expectedValue: staffCap,
          actualValue: effStaffPct,
          variance: effStaffPct - staffCap,
          unit: "PCT",
          refs: refsOf("STAFF_COST_PCT", "STAFF_COST", "TOTAL_REV"),
        });
      }

      const effEbitaMargin = adjEbitaMarginPct ?? expEbitaMargin;
      const ebitaFloor =
        tbl.subsector === "GLOBAL_TIC_CERTIFICATION"
          ? 15.0
          : tbl.subsector === "BIOANALYTICAL_ENV_LABS"
            ? 14.0
            : 12.0;
      if (effEbitaMargin !== undefined && effEbitaMargin < ebitaFloor) {
        pushCheck({
          kind: "TIC_WATCH_EBITA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITA Margin Compression (< ${ebitaFloor.toFixed(0)}%)`,
          detail: `Adj. EBITA Margin ${fmtNum(effEbitaMargin, 1)}% is below the ${ebitaFloor.toFixed(0)}% ${formatTicSubsectorLabel(tbl.subsector)} floor.`,
          expectedValue: ebitaFloor,
          actualValue: effEbitaMargin,
          variance: effEbitaMargin - ebitaFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITA_MARGIN_PCT", "ADJ_EBITA", "TOTAL_REV"),
        });
      }

      const effFcfConv = fcfConversionPct ?? expFcfConvEbita ?? expFcfConvEbitda;
      if (effFcfConv !== undefined && effFcfConv < 70.0) {
        pushCheck({
          kind: "TIC_WATCH_FCF_CONV",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Soft FCF Conversion (< 70.0%)`,
          detail: `FCF Conversion ${fmtNum(effFcfConv, 1)}% is below the 70.0% cash-generative TIC hurdle.`,
          expectedValue: 70.0,
          actualValue: effFcfConv,
          variance: effFcfConv - 70.0,
          unit: "PCT",
          refs: refsOf("FCF_CONV_PCT", "FCF", "ADJ_EBITA"),
        });
      }
      if (dsoDays !== undefined && dsoDays > 85.0) {
        pushCheck({
          kind: "TIC_WATCH_FCF_CONV",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Stretched Receivables (DSO > 85 days)`,
          detail: `DSO ${fmtNum(dsoDays, 0)} days exceeds the 85-day TIC working-capital watch ceiling.`,
          expectedValue: 85.0,
          actualValue: dsoDays,
          variance: dsoDays - 85.0,
          unit: "DAYS",
          refs: refsOf("DSO_DAYS"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "BIOANALYTICAL_ENV_LABS" ? 3.5 : 3.0;
      if ((effLev !== undefined && effLev > levCap) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "TIC_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCap.toFixed(1)}×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the ${levCap.toFixed(1)}× ${formatTicSubsectorLabel(tbl.subsector)} watch ceiling.`
              : `Positive Net Debt (${formatTicMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - levCap : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const effRoic = roicPct ?? expRoicEnd ?? expRoicAvg;
      const sched: TicPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        testingRevenue,
        inspectionRevenue,
        certificationRevenue,
        totalRevenue,
        testingMixPct: testingMixPct ?? expTestingMix,
        organicGrowthPct,
        maScopeGrowthPct,
        fxImpactPct,
        reportedGrowthPct,
        samplesTested,
        revPerSample,
        billableHours,
        avgBillingRate,
        labUtilizationPct,
        begLabs,
        labsOpened,
        labsClosed,
        endLabs,
        begBacklog,
        orderIntake,
        backlogRevRecognized,
        backlogFxAdj,
        endBacklog,
        staffCost,
        staffCostRatioPct: effStaffPct,
        costOfServices,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        operatingIncome,
        acqIntangAmort,
        ebitaAdjustments,
        adjEbita,
        adjEbitaMarginPct: effEbitaMargin,
        depreciationRou,
        totalDa,
        adjEbitda,
        adjEbitdaMarginPct: adjEbitdaMarginPct ?? expEbitdaMargin,
        capex,
        capexIntensityPct: capexIntensityPct ?? expCapexInt,
        leasePrincipal,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: effFcfConv,
        dsoDays,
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
        begLabsRef: f.get("BEG_LABS")?.ref,
        endLabsRef: f.get("END_LABS")?.ref,
        begBacklogRef: f.get("BEG_BACKLOG")?.ref,
        endBacklogRef: f.get("END_BACKLOG")?.ref,
      });
    }

    // 6 & 8: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endLabs !== undefined && curr.sched.begLabs !== undefined) {
          const diff = curr.sched.begLabs - prev.sched.endLabs;
          const ok = Math.abs(diff) <= countTol();
          pushCheck({
            kind: "TIC_LAB_NETWORK_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Laboratory Network Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Labs (${fmtNum(curr.sched.begLabs, 0)}) matches ${prev.sched.period} Ending Labs (${fmtNum(prev.sched.endLabs, 0)}).`
              : `${curr.sched.period} Beginning Labs (${fmtNum(curr.sched.begLabs, 0)}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endLabs, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endLabs,
            actualValue: curr.sched.begLabs,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endLabsRef, curr.begLabsRef].filter((r): r is TicAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endBacklog !== undefined && curr.sched.begBacklog !== undefined) {
          const diff = curr.sched.begBacklog - prev.sched.endBacklog;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begBacklog), Math.abs(prev.sched.endBacklog)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "TIC_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: TIC Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatTicMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending Backlog (${formatTicMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatTicMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending (${formatTicMoney(prev.sched.endBacklog, ccy)}, variance ${formatTicMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBacklogRef, curr.begBacklogRef].filter((r): r is TicAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TicAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySheet = latestEntry?.sheetName;
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof TicPeriodSchedule>(k: K): TicPeriodSchedule[K] | undefined => {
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
      subsectorLabel: formatTicSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue"),
      latestTestingMixPct: latestVal("testingMixPct"),
      latestOrganicGrowthPct: latestVal("organicGrowthPct"),
      latestEndLabs: latestVal("endLabs"),
      latestEndBacklog: latestVal("endBacklog"),
      latestLabUtilizationPct: latestVal("labUtilizationPct"),
      latestStaffCostRatioPct: latestVal("staffCostRatioPct"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestAdjEbitaMarginPct: latestVal("adjEbitaMarginPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestCapexIntensityPct: latestVal("capexIntensityPct"),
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

export function renderTicInspectionLabsAuditMarkdown(report: TicAuditReport, meta?: EngagementMetadata): string {
  const ccy = report.metrics.currency;
  const lines: string[] = [
    `# Crossfoot Testing, Inspection, Certification & Environmental Labs (TIC) Audit Memo`,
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
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatTicMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestTestingMixPct !== undefined) lines.push(`- **Testing & Lab Mix:** ${report.metrics.latestTestingMixPct.toFixed(1)}%`);
  if (report.metrics.latestOrganicGrowthPct !== undefined) lines.push(`- **Organic Revenue Growth:** ${report.metrics.latestOrganicGrowthPct.toFixed(2)}%`);
  if (report.metrics.latestEndLabs !== undefined) lines.push(`- **Accredited Laboratories:** ${Math.round(report.metrics.latestEndLabs).toLocaleString("en-US")}`);
  if (report.metrics.latestEndBacklog !== undefined) lines.push(`- **Inspection & Testing Backlog:** ${formatTicMoney(report.metrics.latestEndBacklog, ccy)}`);
  if (report.metrics.latestAdjEbitaMarginPct !== undefined) lines.push(`- **Adj. EBITA Margin:** ${report.metrics.latestAdjEbitaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${report.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestFcfConversionPct !== undefined) lines.push(`- **FCF Conversion:** ${report.metrics.latestFcfConversionPct.toFixed(1)}%`);
  if (report.metrics.latestRoicPct !== undefined) lines.push(`- **ROIC / ROCE:** ${report.metrics.latestRoicPct.toFixed(1)}%`);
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

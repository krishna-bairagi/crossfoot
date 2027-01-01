/**
 * Crossfoot Institutional Pharma & Biotech Royalty Financing, Drug Pipeline Risk-Adjusted NPV (rNPV),
 * FDA Clinical PoS, Patent Cliff (LOE) & Synthetic Royalty Cap Engine
 * (v16.5.0 — Enterprise Super-Engine #43 · 1,780 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Biopharma Synthetic Royalty Acquisitions, Revenue Interest Financing
 * (RIF), Drug Pipeline rNPV Valuations, FDA Clinical Phase Probability-of-Success (PoS) & Patent Cliff LOE:
 *   1. Synthetic Royalty Cash Flow, Cap Multiple & Debt Service Coverage (`PHARMA_ROYALTY_FINANCING`):
 *      - Annual Royalty Payment Proof (Net Product Sales × Royalty Rate %)
 *      - Cumulative Royalty Cap Proof (Upfront Purchase Price × Royalty Cap Multiple)
 *      - Remaining Cap Headroom Bridge (Cumulative Royalty Cap − Cumulative Royalties Paid)
 *      - Royalty Cash Yield Gate (Annual Royalty / Upfront Purchase Price >= 10.0% PASS, WATCH 6..10%, non-overridable FAIL < 6.0%)
 *      - Royalty Debt Service Coverage (RDSCR) Proof & Gate (Annual Royalty / Annual Royalty Debt Service >= 1.50x PASS, WATCH 1.10..1.50x, non-overridable FAIL < 1.10x)
 *   2. Clinical Pipeline Risk-Adjusted NPV (rNPV) & Cumulative PoS (`PHARMA_PIPELINE_RNPV`):
 *      - Cumulative Phase PoS Proof (Phase I × Phase II × Phase III × NDA/BLA Approval PoS)
 *      - Risk-Adjusted Peak Sales Proof (Unadjusted Peak Sales × Cumulative PoS)
 *      - Pipeline rNPV Bridge (Unadjusted Commercial NPV × Cumulative PoS − Risk-Adjusted R&D Cost)
 *      - rNPV-to-Upfront Coverage Gate (Pipeline rNPV / Upfront Purchase Price >= 1.35x PASS, WATCH 1.00..1.35x, non-overridable FAIL < 1.00x)
 *   3. Patent Exclusivity Runway (LOE Cliff) & Biotech Cash Runway (`PHARMA_LOE_RUNWAY`):
 *      - Remaining Patent Exclusivity (LOE Runway) Gate (>= 7.0 yrs PASS, WATCH 3.0..7.0 yrs, non-overridable FAIL < 3.0 yrs)
 *      - Post-LOE Generic / Biosimilar Erosion Gate (<= 70.0% PASS, WATCH 70..85%, FAIL > 85.0%)
 *      - Biotech Cash Runway Proof & Gate (Unrestricted Cash / Monthly Cash Burn >= 18.0 mos PASS, WATCH 12..18 mos, non-overridable FAIL < 12.0 mos)
 *   4. Multi-Drug Royalty & Clinical Pipeline Schedule (`PHARMA_PIPELINE_SCHEDULE`):
 *      - Per-drug Risk-Adjusted Peak Sales proof & Annual Royalty proof, duplicate asset & range guards, footings & headline reconciliations
 *   5. Fail-Closed Formula Integrity Gate (`PHARMA_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type PharmaRoyaltyCheckKind =
  | "PHARMA_ROYALTY_FINANCING"
  | "PHARMA_PIPELINE_RNPV"
  | "PHARMA_LOE_RUNWAY"
  | "PHARMA_PIPELINE_SCHEDULE"
  | "PHARMA_EVAL_ERROR";

export type PharmaRoyaltyCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface PharmaRoyaltyCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface PharmaRoyaltyAuditCheck {
  id: string;
  kind: PharmaRoyaltyCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X" | "YRS" | "MOS";
  currency: string;
  status: PharmaRoyaltyCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: PharmaRoyaltyCellRef[];
}

export interface PharmaDrugRow {
  drugName: string;
  row: number;
  tableIdx: number;
  stage?: string;
  unadjustedPeakSales?: number;
  posPct?: number;
  riskAdjustedPeakSales?: number;
  royaltyRatePct?: number;
  annualRoyalty?: number;
  assetRnpv?: number;
  loeYears?: number;
  refs: {
    unadjustedPeakSales?: PharmaRoyaltyCellRef;
    riskAdjustedPeakSales?: PharmaRoyaltyCellRef;
    annualRoyalty?: PharmaRoyaltyCellRef;
    assetRnpv?: PharmaRoyaltyCellRef;
  };
}

export interface PharmaRoyaltyMetrics {
  currency: string;
  netProductSales?: number;
  royaltyRatePct?: number;
  annualRoyaltyPayment?: number;
  upfrontPurchasePrice?: number;
  royaltyCapMultipleX?: number;
  cumulativeRoyaltyCap?: number;
  cumulativeRoyaltiesPaid?: number;
  remainingCapHeadroom?: number;
  royaltyYieldPct?: number;
  annualRoyaltyDebtService?: number;
  royaltyDscrX?: number;
  phase1PosPct?: number;
  phase2PosPct?: number;
  phase3PosPct?: number;
  ndaApprovalPosPct?: number;
  cumulativePosPct?: number;
  unadjustedPeakSales?: number;
  riskAdjustedPeakSales?: number;
  unadjustedCommercialNpv?: number;
  riskAdjustedRdCost?: number;
  pipelineRnpv?: number;
  rnpvCoverageX?: number;
  patentExclusivityYears?: number;
  postLoeErosionPct?: number;
  biotechCash?: number;
  monthlyCashBurn?: number;
  cashRunwayMonths?: number;
  drugCount: number;
  scheduleTotalPeakSales?: number;
  scheduleTotalRadjPeakSales?: number;
  scheduleTotalAnnualRoyalty?: number;
  scheduleTotalRnpv?: number;
  royaltyScore: number;
  royaltyGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface PharmaRoyaltyAuditOptions {
  currency?: string;
  materiality?: number;
  minRoyaltyYieldPct?: number; // default 10.0% (non-overridable FAIL < 6.0%)
  minRdscrX?: number; // default 1.50x (non-overridable FAIL < 1.10x)
  minRnpvCoverageX?: number; // default 1.35x (non-overridable FAIL < 1.00x)
  minLoeYears?: number; // default 7.0 yrs (non-overridable FAIL < 3.0 yrs)
  minRunwayMonths?: number; // default 18.0 mos (non-overridable FAIL < 12.0 mos)
}

export interface PharmaRoyaltyAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PharmaRoyaltyMetrics;
  checks: PharmaRoyaltyAuditCheck[];
  drugs: PharmaDrugRow[];
  warnings: string[];
}

export interface PharmaRoyaltyAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: PharmaRoyaltyAuditOptions;
}

type FieldKey =
  | "netProductSales"
  | "royaltyRatePct"
  | "annualRoyaltyPayment"
  | "upfrontPurchasePrice"
  | "royaltyCapMultipleX"
  | "cumulativeRoyaltyCap"
  | "cumulativeRoyaltiesPaid"
  | "remainingCapHeadroom"
  | "royaltyYieldPct"
  | "annualRoyaltyDebtService"
  | "royaltyDscrX"
  | "phase1PosPct"
  | "phase2PosPct"
  | "phase3PosPct"
  | "ndaApprovalPosPct"
  | "cumulativePosPct"
  | "unadjustedPeakSales"
  | "riskAdjustedPeakSales"
  | "unadjustedCommercialNpv"
  | "riskAdjustedRdCost"
  | "pipelineRnpv"
  | "rnpvCoverageX"
  | "patentExclusivityYears"
  | "postLoeErosionPct"
  | "biotechCash"
  | "monthlyCashBurn"
  | "cashRunwayMonths";

interface ExtractedField {
  value: number;
  ref: PharmaRoyaltyCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "royaltyRatePct",
  "royaltyYieldPct",
  "phase1PosPct",
  "phase2PosPct",
  "phase3PosPct",
  "ndaApprovalPosPct",
  "cumulativePosPct",
  "postLoeErosionPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["royaltyCapMultipleX", "royaltyDscrX", "rnpvCoverageX"]);
const DURATION_FIELDS = new Set<FieldKey>(["patentExclusivityYears", "cashRunwayMonths"]);

const DISTINCTIVE_ROYALTY_ANCHORS = new Set<FieldKey>([
  "royaltyRatePct",
  "annualRoyaltyPayment",
  "cumulativeRoyaltyCap",
  "royaltyCapMultipleX",
  "pipelineRnpv",
  "riskAdjustedPeakSales",
  "unadjustedPeakSales",
  "cumulativePosPct",
  "patentExclusivityYears",
  "postLoeErosionPct",
  "royaltyDscrX",
]);

const CORE_ROYALTY_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_ROYALTY_ANCHORS,
  "netProductSales",
  "upfrontPurchasePrice",
  "cumulativeRoyaltiesPaid",
  "remainingCapHeadroom",
  "royaltyYieldPct",
  "annualRoyaltyDebtService",
  "phase1PosPct",
  "phase2PosPct",
  "phase3PosPct",
  "ndaApprovalPosPct",
  "unadjustedCommercialNpv",
  "riskAdjustedRdCost",
  "rnpvCoverageX",
  "biotechCash",
  "monthlyCashBurn",
  "cashRunwayMonths",
]);

const EXPLICIT_ROYALTY_SHEET_RE =
  /(?:^|[_\s\-/])(?:pharma[\s_-]*royalty|biotech[\s_-]*royalty|royalty[\s_-]*(?:financing|waterfall|cap|model|summary|audit)|drug[\s_-]*pipeline|pipeline[\s_-]*rnpv|rnpv[\s_-]*(?:model|valuation|summary)?|patent[\s_-]*cliff|loe[\s_-]*schedule|revenue[\s_-]*interest)(?:$|[_\s\-/])/i;

const NON_ROYALTY_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr|shipping|maritime|vessel|fleet|cre[\s_-]*debt|construction[\s_-]*loan|carbon|eu[\s_-]*ets|cbam|sbti|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|sub[\s_-]*line|trade[\s_-]*finance|factoring|basel|cet1|solvency|asc[\s_-]*715|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|lbo|mining[\s_-]*royalt|oil[\s_-]*royalt|gold|silver|copper|mineral|streaming|nsr|orri|timber|music|franchise)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const FORMAT_CCY_PREFIX: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", JPY: "¥", CAD: "C$", AUD: "A$", NZD: "NZ$", SGD: "S$", HKD: "HK$",
  INR: "₹", KRW: "₩", BRL: "R$", MXN: "MX$", TWD: "NT$",
};

const ROW_MONEY_EXACT_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*\)/i;
const ROW_MONEY_BILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:b|bn|billions?)\s*\)|\b(?:in\s+)?billions?\b|[$€£¥]\s*B\b/i;
const ROW_MONEY_MILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:m|mm|mn|millions?)\s*\)|\b(?:in\s+)?millions?\b|[$€£¥]\s*(?:M|MM|MN)\b/i;
const ROW_MONEY_THOUSAND_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:k|thousands?|\'000|000s?)\s*\)|\b(?:in\s+)?thousands?\b|[$€£¥]\s*K\b/i;
const NON_MONEY_QUANTITY_RE = /\b(?:millions?|billions?|thousands?)\s+of\s+(?:patients?|doses?|prescriptions?|scripts?|rx|units?|trials?)\b/i;
const PER_PATIENT_UNIT_RE = /\bper\s+(?:patient|dose|script|rx|vial|course|treatment)\b|\/\s*(?:patient|dose|script|rx|vial)\b/i;

function detectMoneyScaleMultiplier(label: string, fallbackBanner: number): number {
  if (NON_MONEY_QUANTITY_RE.test(label) || PER_PATIENT_UNIT_RE.test(label)) return 1;
  if (ROW_MONEY_BILLION_RE.test(label)) return 1_000_000_000;
  if (ROW_MONEY_MILLION_RE.test(label)) return 1_000_000;
  if (ROW_MONEY_THOUSAND_RE.test(label)) return 1_000;
  if (ROW_MONEY_EXACT_RE.test(label)) return 1;
  return fallbackBanner;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const codeM = text.match(/\b(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (codeM) return codeM[1]!.toUpperCase();
  if (/US\$/.test(text)) return "USD";
  if (/NZ\$/.test(text)) return "NZD";
  if (/HK\$/.test(text)) return "HKD";
  if (/C\$/.test(text)) return "CAD";
  if (/A\$/.test(text)) return "AUD";
  if (/S\$/.test(text)) return "SGD";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(nf?: string): string | undefined {
  if (!nf) return undefined;
  const bracketM = nf.match(/\[\$([^\-\]]+)/);
  if (bracketM) {
    const sym = bracketM[1]!.trim();
    if (CURRENCY_SYM_MAP[sym]) return CURRENCY_SYM_MAP[sym];
    if (sym === "$") return "USD";
  }
  const codeM = nf.match(/"(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)"/);
  if (codeM) return codeM[1]!;
  if (/€/.test(nf)) return "EUR";
  if (/£/.test(nf)) return "GBP";
  if (/¥/.test(nf)) return "JPY";
  if (/\$/.test(nf)) return "USD";
  return undefined;
}

function isPercentFormat(nf?: string): boolean {
  if (!nf) return false;
  return /%/.test(nf.replace(/"[^"]*"/g, ""));
}

function colIndexToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

function normalizeLabel(raw: string): string {
  return raw
    .replace(/[\x00-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  return "";
}

function cellHasError(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(v.trim())) {
    return v.trim();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR!";
  return null;
}

interface ParsedCellVal {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  isMultiple: boolean;
  isYears: boolean;
  isMonths: boolean;
  hasExplicitScale: boolean;
  hasCurrencySymbol: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): ParsedCellVal | null {
  if (!cell || cellHasError(cell)) return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return {
      value: v,
      isPercent: false,
      isBps: Boolean(cell.isBpsFmt),
      isMultiple: false,
      isYears: false,
      isMonths: false,
      hasExplicitScale: Boolean(cell.inlineSuffixScaled),
      hasCurrencySymbol: false,
      isZeroDash: Boolean(cell.isZeroDash),
    };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return null;
    if (/^[—–\-]+$/.test(trimmed)) {
      return {
        value: 0,
        isPercent: false,
        isBps: false,
        isMultiple: false,
        isYears: false,
        isMonths: false,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    if (/^(?:n\/a|na|tbd|none|nil|nm|n\.m\.)$/i.test(trimmed)) return null;
    const isBps = /\bbps\s*$/i.test(trimmed);
    const isMult = /\bx\s*$/i.test(trimmed) || /\d\s*x\s*$/i.test(trimmed);
    const isYrs = /\b(?:yrs?|years?)\s*$/i.test(trimmed);
    const isMos = /\b(?:mos?|months?)\s*$/i.test(trimmed);
    const hasCurr = /[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|\b(?:USD|EUR|GBP|JPY|CAD|AUD|CHF|SGD|INR|NOK|SEK|DKK)\b/.test(trimmed);
    const stripped = trimmed.replace(/\s*(?:\/mo|\/month|x|yrs?|years?|mos?|months?|bps)\s*$/i, "").trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return null;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      isPercent: p.isPercent,
      isBps,
      isMultiple: isMult,
      isYears: isYrs,
      isMonths: isMos,
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol: hasCurr,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatPharmaRoyaltyMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const code = (currency || "USD").toUpperCase();
  const sym = FORMAT_CCY_PREFIX[code] ?? `${code} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

interface FieldRule {
  key: FieldKey;
  score: number;
  re: RegExp;
  anti?: RegExp;
}

const FIELD_RULES: FieldRule[] = [
  // 1. Synthetic Royalty Financing & Cap Waterfall
  {
    key: "netProductSales",
    score: 14,
    re: /\b(?:net\s+(?:product|drug|commercial)\s+sales|commercial\s+net\s+sales|annual\s+net\s+product\s+sales)\b/i,
    anti: /%|\b(?:peak|risk[\s-]*adjusted|royalty|erosion|growth|pct|percent)\b/i,
  },
  {
    key: "royaltyRatePct",
    score: 14,
    re: /\b(?:synthetic\s+royalty\s+rate|effective\s+royalty\s+rate|blended\s+royalty\s+rate|contracted\s+royalty\s+rate|royalty\s+rate)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:cap|multiple|payment|debt|yield|min|max)\b/i,
  },
  {
    key: "annualRoyaltyPayment",
    score: 14,
    re: /\b(?:annual\s+royalty\s+(?:payment|receipts?|cash\s+flow|income|stream)|annual\s+synthetic\s+royalty)\b/i,
    anti: /%|\b(?:rate|cap|cumulative|paid|debt\s+service|dscr|yield|pct|percent)\b/i,
  },
  {
    key: "upfrontPurchasePrice",
    score: 14,
    re: /\b(?:upfront\s+(?:royalty\s+)?(?:purchase\s+price|consideration|investment|funding)|royalty\s+purchase\s+price)\b/i,
    anti: /%|\b(?:cap|multiple|yield|coverage|pct|percent)\b/i,
  },
  {
    key: "royaltyCapMultipleX",
    score: 14,
    re: /\b(?:royalty\s+cap\s+multiple|hard\s+cap\s+multiple|return\s+cap\s+multiple|cap\s+multiple)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /%|\b(?:cumulative\s+royalty\s+cap|headroom|remaining)\b/i,
  },
  {
    key: "cumulativeRoyaltyCap",
    score: 14,
    re: /\b(?:cumulative\s+royalty\s+cap|total\s+royalty\s+cap|hard\s+royalty\s+cap|maximum\s+royalty\s+cap)\b/i,
    anti: /%|\b(?:multiple|headroom|remaining|paid|pct|percent)\b/i,
  },
  {
    key: "cumulativeRoyaltiesPaid",
    score: 14,
    re: /\b(?:cumulative\s+royalties?\s+(?:paid|received|collected)|royalties?\s+paid\s+to\s+date)\b/i,
    anti: /%|\b(?:cap|headroom|remaining|pct|percent)\b/i,
  },
  {
    key: "remainingCapHeadroom",
    score: 14,
    re: /\b(?:remaining\s+(?:royalty\s+)?cap\s+(?:headroom|balance|capacity)|unpaid\s+royalty\s+cap)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "royaltyYieldPct",
    score: 14,
    re: /\b(?:royalty\s+(?:cash\s+)?yield(?:\s+on\s+cost)?|current\s+royalty\s+yield)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },
  {
    key: "annualRoyaltyDebtService",
    score: 14,
    re: /\b(?:annual\s+royalty\s+debt\s+service|royalty[\s-]*backed\s+debt\s+service|securitized\s+royalty\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|coverage|ratio)\b/i,
  },
  {
    key: "royaltyDscrX",
    score: 14,
    re: /\b(?:royalty\s+dscr|rdscr|royalty\s+debt\s+service\s+coverage(?:\s+ratio)?)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },

  // 2. Clinical Pipeline rNPV & FDA Phase PoS
  {
    key: "phase1PosPct",
    score: 14,
    re: /\b(?:phase\s*(?:1|i)\s*(?:pos|probability\s+of\s+success|transition\s+rate))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|max|maximum|floor|cap|benchmark|target|industry|historical|covenant)\b/i,
  },
  {
    key: "phase2PosPct",
    score: 14,
    re: /\b(?:phase\s*(?:2|ii)\s*(?:pos|probability\s+of\s+success|transition\s+rate))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|max|maximum|floor|cap|benchmark|target|industry|historical|covenant)\b/i,
  },
  {
    key: "phase3PosPct",
    score: 14,
    re: /\b(?:phase\s*(?:3|iii)\s*(?:pos|probability\s+of\s+success|transition\s+rate))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|max|maximum|floor|cap|benchmark|target|industry|historical|covenant)\b/i,
  },
  {
    key: "ndaApprovalPosPct",
    score: 14,
    re: /\b(?:(?:nda|bla|fda|regulatory)\s+(?:approval\s+)?(?:pos|probability\s+of\s+success))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|max|maximum|floor|cap|benchmark|target|industry|historical|covenant)\b/i,
  },
  {
    key: "cumulativePosPct",
    score: 14,
    re: /\b(?:cumulative\s+(?:clinical\s+|launch\s+|approval\s+)?pos|overall\s+(?:probability\s+of\s+success|pos)|loa\s+probability|likelihood\s+of\s+approval)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|max|maximum|floor|cap|benchmark|target|industry|historical|covenant)\b/i,
  },
  {
    key: "unadjustedPeakSales",
    score: 14,
    re: /\b(?:unadjusted\s+peak\s+(?:annual\s+)?sales|gross\s+peak\s+sales|peak\s+(?:annual\s+)?(?:drug|product)\s+sales)\b/i,
    anti: /%|\b(?:risk[\s-]*adjusted|probability[\s-]*adjusted|pct|percent)\b/i,
  },
  {
    key: "riskAdjustedPeakSales",
    score: 15,
    re: /\b(?:risk[\s-]*adjusted\s+peak\s+(?:annual\s+)?sales|probability[\s-]*adjusted\s+peak\s+sales)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "unadjustedCommercialNpv",
    score: 14,
    re: /\b(?:unadjusted\s+commercial\s+npv|unrisked\s+(?:commercial\s+)?npv|pre[\s-]*pos\s+npv)\b/i,
    anti: /%|\b(?:rnpv|risk[\s-]*adjusted|r&d|cost|pct|percent)\b/i,
  },
  {
    key: "riskAdjustedRdCost",
    score: 16,
    re: /\b(?:risk[\s-]*adjusted\s+(?:clinical\s+)?r&d\s+(?:cost|pv|npv)|risk[\s-]*adjusted\s+npv\s+of\s+(?:clinical\s+)?r&d\s+costs?|pv\s+of\s+(?:risk[\s-]*adjusted\s+)?clinical\s+r&d\s+costs?)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "pipelineRnpv",
    score: 15,
    re: /\b(?:pipeline\s+rnpv|total\s+(?:portfolio\s+)?rnpv|risk[\s-]*adjusted\s+npv|net\s+pipeline\s+rnpv)\b/i,
    anti: /%|\b(?:coverage|ratio|multiple|to[\s-]*upfront|upfront|r&d|pct|percent)\b|\/\s*upfront\b/i,
  },
  {
    key: "rnpvCoverageX",
    score: 16,
    re: /\b(?:rnpv[\s-]*(?:to[\s-]*upfront|coverage|asset\s+coverage)|rnpv\s*\/\s*upfront)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },

  // 3. Patent Exclusivity (LOE) & Biotech Cash Runway
  {
    key: "patentExclusivityYears",
    score: 14,
    re: /\b(?:remaining\s+patent\s+(?:exclusivity|life|runway)|patent\s+exclusivity\s+(?:runway|years)|loe\s+runway|years\s+to\s+loe)\b/i,
    anti: /%|\b(?:erosion|min|minimum|floor|pct|percent)\b/i,
  },
  {
    key: "postLoeErosionPct",
    score: 14,
    re: /\b(?:post[\s-]*loe\s+(?:revenue\s+|sales\s+)?erosion|generic\s+erosion\s+rate|biosimilar\s+erosion\s+rate|patent\s+cliff\s+erosion)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|cap)\b/i,
  },
  {
    key: "biotechCash",
    score: 13,
    re: /\b(?:biotech\s+unrestricted\s+cash|unrestricted\s+cash\s*(?:&|and)\s*marketable\s+securities|cash\s*(?:&|and)\s*investments\s+for\s+runway)\b/i,
    anti: /%|\b(?:burn|runway|months|pct|percent)\b/i,
  },
  {
    key: "monthlyCashBurn",
    score: 14,
    re: /\b(?:monthly\s+(?:net\s+)?(?:cash\s+|r&d\s+)?burn|net\s+cash\s+burn\s*(?:per\s+month|\/mo))\b/i,
    anti: /%|\b(?:runway|annual|pct|percent)\b/i,
  },
  {
    key: "cashRunwayMonths",
    score: 14,
    re: /\b(?:biotech\s+cash\s+runway|cash\s+runway\s*\(?months?\)?|liquidity\s+runway\s*\(?months?\)?)\b/i,
    anti: /%|\b(?:min|minimum|covenant|floor|pct|percent)\b/i,
  },
];

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  const isPerPatient = PER_PATIENT_UNIT_RE.test(lbl);
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (isPerPatient && !PCT_FIELDS.has(r.key) && !MULT_FIELDS.has(r.key) && !DURATION_FIELDS.has(r.key)) continue;
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

const DRUG_SUBTOTAL_SKIP_RE =
  /(?:\bsub[\s-]*totals?\b|^(?:oncology|immunology|rare\s+disease|cns|cardiovascular|commercial|clinical|phase\s*[1-3]|pre[\s-]*clinical)\b.*\btotals?\b|^total\s+(?:oncology|immunology|rare\s+disease|commercial|clinical|phase\s*[1-3])\b)/i;
const DRUG_TOTAL_STOP_RE =
  /^(?:grand\s+total|consolidated\s+total|totals?|total\s+(?:pipeline|portfolio|drugs?|assets?|programs?|royalt(?:y|ies)|rnpv)|all\s+(?:drugs?|assets?|programs?))(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface DrugFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  peak?: ExtractedField;
  radjPeak?: ExtractedField;
  royalty?: ExtractedField;
  rnpv?: ExtractedField;
}

function parseSheetFieldsAndDrugs(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  drugs: PharmaDrugRow[],
  footings: DrugFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  const rowHasNonYearNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2) {
      const pv = getParsedCellVal(cell);
      if (pv) {
        rowHasNumericCol2Plus.add(cell.row);
        const isStandaloneYear =
          !pv.hasCurrencySymbol &&
          !pv.hasExplicitScale &&
          !pv.isPercent &&
          !pv.isBps &&
          !pv.isMultiple &&
          Number.isInteger(pv.value) &&
          pv.value >= 1900 &&
          pv.value <= 2100;
        if (!isStandaloneYear) rowHasNonYearNumericCol2Plus.add(cell.row);
      }
    }
  }
  if (maxRow === 0 || maxCol === 0) return;

  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseDrugHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      drug?: number;
      stage?: number;
      peak?: number;
      pos?: number;
      radjPeak?: number;
      royRate?: number;
      annRoy?: number;
      rnpv?: number;
      loe?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      if (cur.drug !== undefined && (cur.peak !== undefined || cur.rnpv !== undefined || cur.annRoy !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.drug !== undefined || cur.peak !== undefined || cur.rnpv !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isDrugHdr = /\b(?:drug(?:\s+name)?|product(?:\s+name)?|compound|asset(?:\s+name)?|therapy|molecule|program)\b/i.test(h) && !/\b(?:stage|phase|sales|pos|rnpv|royalty|loe)\b/i.test(h);
      if (isDrugHdr && cur.drug !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.drug === undefined && cur.peak === undefined && cur.rnpv === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.drug === undefined && isDrugHdr) cur.drug = c;
      else if (cur.stage === undefined && /\b(?:stage|phase|indication|status)\b/i.test(h) && !/\bpos\b/i.test(h)) cur.stage = c;
      else if (cur.radjPeak === undefined && /\b(?:risk[\s-]*adjusted|prob(?:ability)?[\s-]*adjusted)\s+peak\s+sales\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.radjPeak = c;
      else if (cur.peak === undefined && /\b(?:unadjusted\s+peak\s+sales|peak\s+sales|net\s+sales)\b/i.test(h) && !/%|\bpct\b|\b(?:risk|prob(?:ability)?)[\s-]*adjusted\b/i.test(h)) cur.peak = c;
      else if (cur.pos === undefined && /\b(?:pos|prob(?:ability)?\s+of\s+success|loa)\b/i.test(h)) cur.pos = c;
      else if (cur.royRate === undefined && /\broyalty\s+rate\b/i.test(h)) cur.royRate = c;
      else if (cur.annRoy === undefined && (/\b(?:annual\s+royalty|royalty\s+payment|royalty\s+income)\b/i.test(h) || /\broyalty\s*\(/i.test(h)) && !/%|\bpct\b|\brate\b/i.test(h)) cur.annRoy = c;
      else if (cur.rnpv === undefined && /\b(?:rnpv|risk[\s-]*adjusted\s+npv)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.rnpv = c;
      else if (cur.loe === undefined && /\b(?:loe|patent\s+life|exclusivity)\b/i.test(h) && !/%|\berosion\b/i.test(h)) cur.loe = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseDrugHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      const allowRow1Year = cell.row === 1 && cnt <= 2 && !rowHasNonYearNumericCol2Plus.has(cell.row);
      if (rowHasNumericCol2Plus.has(cell.row) && !allowRow1Year) continue;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt && !NON_MONEY_QUANTITY_RE.test(txt)) {
        const ms = Math.max(Number(detectScaleBanner(txt)) || 1, detectMoneyScaleMultiplier(txt, 1));
        if (ms > moneyBannerScale) moneyBannerScale = ms;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseDrugHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.drug === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = drugs.length;
        const curTableIdx = tableCounter.next;
        const hdrMoneyScale = (col?: number) => {
          if (col === undefined) return moneyBannerScale;
          return detectMoneyScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)), moneyBannerScale);
        };
        const peakScale = hdrMoneyScale(cand.peak);
        const radjScale = hdrMoneyScale(cand.radjPeak);
        const royScale = hdrMoneyScale(cand.annRoy);
        const rnpvScale = hdrMoneyScale(cand.rnpv);
        const posHdrPct = cand.pos !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.pos)}${rScan}`)));
        const royHdrPct = cand.royRate !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.royRate)}${rScan}`)));

        let totPeak: ExtractedField | undefined, totRadj: ExtractedField | undefined, totRoy: ExtractedField | undefined, totRnpv: ExtractedField | undefined;
        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const overlapHdr = parseDrugHeaderBlocks(rr).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (overlapHdr) { rr--; break; }
          const rawDrug = getCellText(sheet.cells.get(`${colIndexToLetter(cand.drug)}${rr}`));
          if (!rawDrug) {
            let anyIn = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyIn = true; break; }
            }
            if (!anyIn) break;
            continue;
          }
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          const hasNextRow =
            rr < maxRow &&
            Boolean(getCellText(sheet.cells.get(`${colIndexToLetter(cand.drug)}${rr + 1}`))) &&
            !parseDrugHeaderBlocks(rr + 1).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (DRUG_SUBTOTAL_SKIP_RE.test(rawDrug) && (!DRUG_TOTAL_STOP_RE.test(rawDrug) || hasNextRow)) continue;

          const readMoney = (col: number | undefined, colScale: number): { val: number; ref: PharmaRoyaltyCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            const sc = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawDrug, sourceKind: "xlsx" } };
          };
          const readNum = (col: number | undefined): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            return p.value;
          };
          const readPct = (col: number | undefined, hdrHasPct: boolean): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isMultiple || p.isYears || p.isMonths) return undefined;
            if (!p.isPercent && !p.isBps && !isPercentFormat(cell?.numFmt) && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(cell?.numFmt)))) return undefined;
            if (p.isBps) return p.value / 100;
            if (p.isPercent) return p.value;
            if (isPercentFormat(cell?.numFmt)) return p.value * 100;
            if (!hdrHasPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };

          if (DRUG_TOTAL_STOP_RE.test(rawDrug)) {
            const pM = readMoney(cand.peak, peakScale);
            const rM = readMoney(cand.radjPeak, radjScale);
            const yM = readMoney(cand.annRoy, royScale);
            const nM = readMoney(cand.rnpv, rnpvScale);
            if (pM) totPeak = { value: pM.val, ref: pM.ref, score: 10 };
            if (rM) totRadj = { value: rM.val, ref: rM.ref, score: 10 };
            if (yM) totRoy = { value: yM.val, ref: yM.ref, score: 10 };
            if (nM) totRnpv = { value: nM.val, ref: nM.ref, score: 10 };
            break;
          }

          const pM = readMoney(cand.peak, peakScale);
          const rM = readMoney(cand.radjPeak, radjScale);
          const yM = readMoney(cand.annRoy, royScale);
          const nM = readMoney(cand.rnpv, rnpvScale);
          const posV = readPct(cand.pos, posHdrPct);
          const royRateV = readPct(cand.royRate, royHdrPct);
          const loeV = readNum(cand.loe);
          const stgTxt = cand.stage !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.stage)}${rr}`))) : undefined;

          if (pM || rM || yM || nM) {
            drugs.push({
              drugName: normalizeLabel(rawDrug),
              row: rr,
              tableIdx: curTableIdx,
              stage: stgTxt || undefined,
              unadjustedPeakSales: pM?.val,
              posPct: posV,
              riskAdjustedPeakSales: rM?.val,
              royaltyRatePct: royRateV,
              annualRoyalty: yM?.val,
              assetRnpv: nM?.val,
              loeYears: loeV,
              refs: {
                unadjustedPeakSales: pM?.ref,
                riskAdjustedPeakSales: rM?.ref,
                annualRoyalty: yM?.ref,
                assetRnpv: nM?.ref,
              },
            });
          }
        }
        if (drugs.length > start) {
          tableCounter.next++;
          if (totPeak || totRadj || totRoy || totRnpv) {
            footings.push({ sheet: sheet.name, tableIdx: curTableIdx, start, end: drugs.length, peak: totPeak, radjPeak: totRadj, royalty: totRoy, rnpv: totRnpv });
          }
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  let bestCol: number | undefined;
  let bestColScore = -Infinity;
  const projectedCols = new Set<number>();
  const varianceCols = new Set<number>();
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    for (let c = 2; c <= maxCol; c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const h = normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`)));
      if (!h) continue;
      if (/\b(?:variance|delta|diff(?:erence)?|chg|change|covenant|limit|threshold|target|notes?)\b/i.test(h)) {
        varianceCols.add(c);
        continue;
      }
      if (/\b(?:stress|downside|bear|prior)\b/i.test(h)) {
        projectedCols.add(c);
        continue;
      }
      let score = 0;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) score += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|base\s+case|as\s+of|latest|fy|q[1-4])\b/i.test(h)) score += 500;
      if (score > bestColScore) {
        bestColScore = score;
        bestCol = c;
      }
    }
  }

  for (let r = 1; r <= maxRow; r++) {
    let labelCol: number | undefined;
    let labelTxt = "";
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`));
      if (txt && /[A-Za-z]/.test(txt)) {
        labelCol = c;
        labelTxt = txt;
        break;
      }
    }
    if (!labelTxt || labelCol === undefined) continue;
    const matched = matchFieldKey(labelTxt);
    if (!matched) continue;

    const candidateCols: number[] = [];
    if (bestCol !== undefined && bestCol > labelCol && !occupiedCells.has(`${r},${bestCol}`)) candidateCols.push(bestCol);
    for (let c = maxCol; c > labelCol; c--) {
      if (c === bestCol || projectedCols.has(c) || varianceCols.has(c) || occupiedCells.has(`${r},${c}`)) continue;
      candidateCols.push(c);
    }
    if (candidateCols.length === 0) {
      for (let c = maxCol; c > labelCol; c--) {
        if ((projectedCols.has(c) || varianceCols.has(c)) && !occupiedCells.has(`${r},${c}`)) candidateCols.push(c);
      }
    }

    for (const c of candidateCols) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const nf = cell?.numFmt ?? "";
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      const isMoney = !isPct && !isMult && !isDur;

      if ((isMoney || isDur) && (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple)) continue;
      if (isDur && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) continue;
      if (isMult && (isPercentFormat(nf) || p.isPercent || p.isBps || p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) continue;
      if (isPct && (p.isMultiple || p.isYears || p.isMonths)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPercentFormat(nf) && (p.hasExplicitScale || p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))) continue;

      let finalVal: number;
      if (p.isZeroDash) {
        finalVal = 0;
      } else if (isPct) {
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt);
        if (p.isBps) finalVal = p.value / 100;
        else if (p.isPercent) finalVal = p.value;
        else if (isPercentFormat(nf)) finalVal = p.value * 100;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isDur) {
        const lblInYears = /\(\s*(?:yrs?|years?)\s*\)|\bin\s+years\b/i.test(labelTxt);
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(labelTxt);
        if (matched.key === "cashRunwayMonths" && (p.isYears || (!p.isMonths && lblInYears))) {
          finalVal = p.value * 12;
        } else if (matched.key === "patentExclusivityYears" && (p.isMonths || (!p.isYears && lblInMonths))) {
          finalVal = p.value / 12;
        } else {
          finalVal = p.value;
        }
      } else if (isMult) {
        finalVal = p.value;
      } else {
        const scale = p.hasExplicitScale ? 1 : detectMoneyScaleMultiplier(labelTxt, moneyBannerScale);
        finalVal = p.value * scale;
      }

      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: addr, label: normalizeLabel(labelTxt), sourceKind: "xlsx" },
          score: matched.score,
        });
      }
      break;
    }
  }
}

function pdfCellScaledMoney(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], tableScale: number, rowLabel: string): number {
  const base = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return base;
  if (cell.appliedScale > 1n) return base * Number(cell.appliedScale);
  return base * detectMoneyScaleMultiplier(rowLabel, tableScale);
}

function pdfCellUnscaled(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfPharmaRoyalty(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  drugs: PharmaDrugRow[],
  footings: DrugFooting[],
  tableCounter: { next: number },
): void {
  const classifyDrugHdr = (h: string): "peak" | "pos" | "radjPeak" | "royRate" | "annRoy" | "rnpv" | "loe" | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:risk[\s-]*adjusted|prob(?:ability)?[\s-]*adjusted)\s+peak\s+sales\b/i.test(n) && !/%|\bpct\b/i.test(n)) return "radjPeak";
    if (/\b(?:unadjusted\s+peak\s+sales|peak\s+sales|net\s+sales)\b/i.test(n) && !/%|\bpct\b|\b(?:risk|prob(?:ability)?)[\s-]*adjusted\b/i.test(n)) return "peak";
    if (/\b(?:pos|prob(?:ability)?\s+of\s+success|loa)\b/i.test(n)) return "pos";
    if (/\broyalty\s+rate\b/i.test(n)) return "royRate";
    if ((/\b(?:annual\s+royalty|royalty\s+payment|royalty\s+income)\b/i.test(n) || /\broyalty\s*\(/i.test(n)) && !/%|\bpct\b|\brate\b/i.test(n)) return "annRoy";
    if (/\b(?:rnpv|risk[\s-]*adjusted\s+npv)\b/i.test(n) && !/%|\bpct\b/i.test(n)) return "rnpv";
    if (/\b(?:loe|patent\s+life|exclusivity)\b/i.test(n) && !/%|\berosion\b/i.test(n)) return "loe";
    return null;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasDrugHdr = hdrs.length > 0 && /\b(?:drug|product|compound|asset|therapy|molecule|program)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: "peak" | "pos" | "radjPeak" | "royRate" | "annRoy" | "rnpv" | "loe" | null; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      numericRoles.push({ role: classifyDrugHdr(hdrs[i]!), hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    if (hasDrugHdr && numericRoles.some((x) => x.role === "peak" || x.role === "rnpv" || x.role === "annRoy")) {
      const start = drugs.length;
      const curTableIdx = tableCounter.next;
      let totPeak: ExtractedField | undefined, totRadj: ExtractedField | undefined, totRoy: ExtractedField | undefined, totRnpv: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        const hasNextRow = ri + 1 < tbl.rows.length && Boolean(normalizeLabel(tbl.rows[ri + 1]!.label));
        if (!lbl || (DRUG_SUBTOTAL_SKIP_RE.test(lbl) && (!DRUG_TOTAL_STOP_RE.test(lbl) || hasNextRow))) continue;
        type PdfC = PdfExtractionResult["tables"][number]["rows"][number]["cells"][number];
        let pC: PdfC | undefined, posC: PdfC | undefined, rC: PdfC | undefined, rrC: PdfC | undefined, arC: PdfC | undefined, npvC: PdfC | undefined, loeC: PdfC | undefined;
        let posPctFlag = false, rrPctFlag = false;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const hdrTxt = (cell.colHeader ?? "").trim();
          const role = hdrTxt ? classifyDrugHdr(hdrTxt) : (numericRoles[ci]?.role ?? null);
          if (role === "peak" && !pC) pC = cell;
          else if (role === "pos" && !posC) { posC = cell; posPctFlag = /%|\bpct\b/i.test(hdrTxt || hdrs[ci + 1] || ""); }
          else if (role === "radjPeak" && !rC) rC = cell;
          else if (role === "royRate" && !rrC) { rrC = cell; rrPctFlag = /%|\bpct\b/i.test(hdrTxt || hdrs[ci + 1] || ""); }
          else if (role === "annRoy" && !arC) arC = cell;
          else if (role === "rnpv" && !npvC) npvC = cell;
          else if (role === "loe" && !loeC) loeC = cell;
        }
        const pdfAddr = `${tbl.id}:R${row.rowIndex}`;
        const hasNonMoneySuf = (raw: string) => /\b(?:bps|yrs?|years?|mos?|months?)\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw);
        const readM = (c?: PdfC) => (c && !c.parsed.isPercent && !hasNonMoneySuf(c.rawText.trim()) ? pdfCellScaledMoney(c, bannerScale, c.colHeader ?? lbl) : undefined);
        const readN = (c?: PdfC) => (c && !c.parsed.isZeroDash && !c.parsed.isPercent && !/\bbps\s*$/i.test(c.rawText.trim()) ? pdfCellUnscaled(c) : undefined);
        const readP = (c: PdfC | undefined, hf: boolean) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          const raw = c.rawText.trim();
          const isBps = /\bbps\s*$/i.test(raw);
          if (!c.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || c.parsed.scaleMultiplier > 1n || /\d\s*x\s*$/i.test(raw) || /\b(?:yrs?|years?|mos?|months?)\s*$/i.test(raw))) return undefined;
          const u = pdfCellUnscaled(c);
          if (isBps) return u / 100;
          if (c.parsed.isPercent) return u;
          return !hf && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
        };
        if (DRUG_TOTAL_STOP_RE.test(lbl)) {
          const pv = readM(pC), rv = readM(rC), yv = readM(arC), nv = readM(npvC);
          if (pv !== undefined) totPeak = { value: pv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (rv !== undefined) totRadj = { value: rv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (yv !== undefined) totRoy = { value: yv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (nv !== undefined) totRnpv = { value: nv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const pv = readM(pC), rv = readM(rC), yv = readM(arC), nv = readM(npvC);
        if (pv !== undefined || rv !== undefined || yv !== undefined || nv !== undefined) {
          drugs.push({
            drugName: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            unadjustedPeakSales: pv,
            posPct: readP(posC, posPctFlag),
            riskAdjustedPeakSales: rv,
            royaltyRatePct: readP(rrC, rrPctFlag),
            annualRoyalty: yv,
            assetRnpv: nv,
            loeYears: readN(loeC),
            refs: {
              unadjustedPeakSales: pv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              riskAdjustedPeakSales: rv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              annualRoyalty: yv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              assetRnpv: nv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (drugs.length > start) {
        tableCounter.next++;
        if (totPeak || totRadj || totRoy || totRnpv) {
          footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: drugs.length, peak: totPeak, radjPeak: totRadj, royalty: totRoy, rnpv: totRnpv });
        }
      }
      continue;
    }

    let bestPdfCol = -1;
    let bestPdfScore = -Infinity;
    for (let i = 1; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      let sc = 0;
      if (/\b(?:variance|delta|diff|target|limit)\b/i.test(h)) sc -= 10000;
      if (/\b(?:stress|downside|bear|prior)\b/i.test(h)) sc -= 5000;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) sc += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|base\s+case|latest)\b/i.test(h)) sc += 500;
      if (sc > bestPdfScore) { bestPdfScore = sc; bestPdfCol = i - 1; }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = cell.rawText.trim();
      const isBps = /\bbps\s*$/i.test(raw);
      const isMultSuf = /\d\s*x\s*$/i.test(raw) || /\bx\s*$/i.test(raw);
      const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(raw);
      const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(raw);
      const isDurSuf = isYearsSuf || isMonthsSuf;
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps)) continue;
      if (!isMult && isMultSuf) continue;
      if (isPct && isDurSuf) continue;
      if (isPct && !cell.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if ((isMult || isDur) && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !/%|\bpct\b|\bpercent/i.test(row.label) && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
      } else if (isDur) {
        const u = pdfCellUnscaled(cell);
        const lblInYears = /\(\s*(?:yrs?|years?)\s*\)|\bin\s+years\b/i.test(row.label);
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(row.label);
        if (matched.key === "cashRunwayMonths" && (isYearsSuf || (!isMonthsSuf && lblInYears))) val = u * 12;
        else if (matched.key === "patentExclusivityYears" && (isMonthsSuf || (!isYearsSuf && lblInMonths))) val = u / 12;
        else val = u;
      } else if (isMult) {
        val = pdfCellUnscaled(cell);
      } else {
        val = pdfCellScaledMoney(cell, bannerScale, row.label);
      }
      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: val,
          ref: { sheet: `PDF p.${tbl.page}`, address: `${tbl.id}:R${row.rowIndex}`, label: normalizeLabel(row.label), sourceKind: "pdf" },
          score: matched.score,
        });
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const matched = matchFieldKey(nc.label);
    if (!matched || fields.has(matched.key) || nc.parsed.isZeroDash) continue;
    const rawNc = nc.rawText.trim();
    const isBps = /\bbps\s*$/i.test(rawNc);
    const isMultSuf = /\d\s*x\s*$/i.test(rawNc) || /\bx\s*$/i.test(rawNc);
    const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(rawNc);
    const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(rawNc);
    const isDurSuf = isYearsSuf || isMonthsSuf;
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    const isDur = DURATION_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (!isMult && isMultSuf) continue;
    if (isPct && isDurSuf) continue;
    if ((isPct || isMult || isDur) && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    else if (isPct && !nc.parsed.isPercent && !/%|\bpct\b|\bpercent/i.test(nc.label) && base !== 0 && Math.abs(base) <= 1) base = base * 100;
    else if (isDur) {
      const lblInYears = /\(\s*(?:yrs?|years?)\s*\)|\bin\s+years\b/i.test(nc.label);
      const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(nc.label);
      if (matched.key === "cashRunwayMonths" && (isYearsSuf || (!isMonthsSuf && lblInYears))) base = base * 12;
      else if (matched.key === "patentExclusivityYears" && (isMonthsSuf || (!isYearsSuf && lblInMonths))) base = base / 12;
    }
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runPharmaRoyaltyRnpvAudit(input: PharmaRoyaltyAuditInput): PharmaRoyaltyAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "pharma_royalty_rnpv";
  const sourceKind: PharmaRoyaltyAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const minRoyaltyYieldPct = fin(opt.minRoyaltyYieldPct, 10.0, 6.0, 40.0);
  const minRdscrX = fin(opt.minRdscrX, 1.5, 1.1, 10.0);
  const minRnpvCoverageX = fin(opt.minRnpvCoverageX, 1.35, 1.0, 10.0);
  const minLoeYears = fin(opt.minLoeYears, 7.0, 3.0, 20.0);
  const minRunwayMonths = fin(opt.minRunwayMonths, 18.0, 12.0, 60.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const drugs: PharmaDrugRow[] = [];
  const footings: DrugFooting[] = [];
  const checks: PharmaRoyaltyAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "Pharma_Royalty_Summary";
  let hasNonRoyaltyActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: PharmaDrugRow[];
      sFootings: DrugFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_ROYALTY_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: PharmaDrugRow[] = [];
      const sFootings: DrugFooting[] = [];
      parseSheetFieldsAndDrugs(sheet, sFields, sRows, sFootings, tableCounter);
      const yrM = sheet.name.match(/20(\d{2})/);
      parsedSheets.push({ sheet, isExplicit: isExp, sFields, sRows, sFootings, sRank: yrM ? 2000 + Number(yrM[1]) : 0 });
    }

    parsedSheets.sort((a, b) => {
      if (a.isExplicit !== b.isExplicit) return a.isExplicit ? -1 : 1;
      if (a.sRank !== b.sRank) return b.sRank - a.sRank;
      return b.sFields.size + b.sRows.length - (a.sFields.size + a.sRows.length);
    });

    const primaryPs = parsedSheets[0];
    if (primaryPs) primarySheet = primaryPs.sheet.name;

    if (!currency) {
      for (const ps of parsedSheets) {
        for (const cell of ps.sheet.cells.values()) {
          if (cell.row <= 6) {
            const c = detectCurrencyFromText(getCellText(cell));
            if (c) { currency = c; break; }
          }
        }
        if (currency) break;
      }
      if (!currency) {
        for (const ps of parsedSheets) {
          for (const cell of ps.sheet.cells.values()) {
            const c = detectCurrencyFromNumFmt(cell.numFmt);
            if (c) { currency = c; break; }
          }
          if (currency) break;
        }
      }
    }

    const activeSheetNames = new Set<string>();
    const maxRank = parsedSheets
      .filter((p) => !/\b(?:prior|old|archive|historical|backup)\b/i.test(p.sheet.name))
      .reduce((mx, p) => Math.max(mx, p.sRank), 0);
    for (const ps of parsedSheets) {
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank && !ps.isExplicit) continue;
      if (primaryPs?.isExplicit && !ps.isExplicit && /\b(?:prior|old|archive|historical|backup)\b/i.test(ps.sheet.name)) continue;
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) { fields.set(k, v); contributed = true; }
      }
      const off = drugs.length;
      if (ps.sRows.length > 0) contributed = true;
      drugs.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_ROYALTY_EXCLUSION_RE.test(s.name) && !EXPLICIT_ROYALTY_SHEET_RE.test(s.name)) hasNonRoyaltyActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (NON_ROYALTY_EXCLUSION_RE.test(t) && !EXPLICIT_ROYALTY_SHEET_RE.test(t)) hasNonRoyaltyActive = true;
        }
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `PHARMA-ERR-${errIdx}`,
              kind: "PHARMA_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Royalty monetization & pipeline rNPV IC memos cannot be approved with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
  }

  if (input.pdfModel) {
    if (!currency) {
      for (const tbl of input.pdfModel.tables) {
        const c = detectCurrencyFromText(tbl.title) ?? detectCurrencyFromText(tbl.headers.join(" "));
        if (c) { currency = c; break; }
      }
    }
    parsePdfPharmaRoyalty(input.pdfModel, fields, drugs, footings, tableCounter);
  }
  if (!currency) currency = "USD";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_ROYALTY_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_ROYALTY_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdf = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_ROYALTY_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdf ? 1 : 0);
  const hasHardAnchor =
    fields.has("pipelineRnpv") ||
    fields.has("cumulativeRoyaltyCap") ||
    fields.has("patentExclusivityYears") ||
    fields.has("cumulativePosPct") ||
    fields.has("riskAdjustedPeakSales") ||
    fields.has("postLoeErosionPct") ||
    drugs.length > 0;

  if (
    (hasNonRoyaltyActive && !hasHardAnchor) ||
    (distinctiveCount === 0 && !(effectiveExplicit > 0 && drugs.length > 0)) ||
    (coreCount < 2 && drugs.length === 0)
  ) {
    warnings.push(
      "Insufficient Pharma / Biotech Royalty & Pipeline rNPV anchors detected (need >= 1 distinctive anchor among Royalty Rate/Payment, Royalty Cap, Pipeline rNPV, Risk-Adjusted Peak Sales, Cumulative PoS, or Patent LOE Runway + >= 1 supporting metric or Drug Pipeline Schedule).",
    );
    const hasRelevantErrors = (effectiveExplicit > 0 || distinctiveCount > 0) && checks.some((c) => c.status === "FAIL");
    const keptChecks = hasRelevantErrors ? checks : [];
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasRelevantErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: keptChecks.length,
      metrics: { currency, drugCount: 0, royaltyScore: 0, royaltyGrade: "F" },
      checks: keptChecks,
      drugs: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): PharmaRoyaltyCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): PharmaRoyaltyCellRef[] => keys.map((k) => getRef(k)).filter(Boolean) as PharmaRoyaltyCellRef[];
  const addCheck = (c: Omit<PharmaRoyaltyAuditCheck, "severity">) => {
    checks.push({
      ...c,
      severity: c.status === "PASS" ? "GREEN" : c.status === "WARNING" ? "AMBER" : "RED",
    });
  };

  const netSales = getVal("netProductSales");
  const royRate = getVal("royaltyRatePct");
  const annRoy = getVal("annualRoyaltyPayment");
  const upfront = getVal("upfrontPurchasePrice");
  const capMult = getVal("royaltyCapMultipleX");
  const cumCap = getVal("cumulativeRoyaltyCap");
  const cumPaid = getVal("cumulativeRoyaltiesPaid");
  const remCap = getVal("remainingCapHeadroom");
  const royYield = getVal("royaltyYieldPct");
  const royDs = getVal("annualRoyaltyDebtService");
  const rdscr = getVal("royaltyDscrX");
  const p1 = getVal("phase1PosPct");
  const p2 = getVal("phase2PosPct");
  const p3 = getVal("phase3PosPct");
  const nda = getVal("ndaApprovalPosPct");
  const cumPos = getVal("cumulativePosPct");
  const unadjPeak = getVal("unadjustedPeakSales");
  const radjPeak = getVal("riskAdjustedPeakSales");
  const unadjNpv = getVal("unadjustedCommercialNpv");
  const radjRd = getVal("riskAdjustedRdCost");
  const rnpv = getVal("pipelineRnpv");
  const rnpvCov = getVal("rnpvCoverageX");
  const loeYrs = getVal("patentExclusivityYears");
  const loeEros = getVal("postLoeErosionPct");
  const cash = getVal("biotechCash");
  const burn = getVal("monthlyCashBurn");
  const runway = getVal("cashRunwayMonths");

  // Input integrity guards
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: PharmaRoyaltyAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: strictPos ? 1 : 0,
        actualValue: v,
        unit,
        currency,
        status: "FAIL",
        detail: `${title} reported ${v} (must be ${strictPos ? "> 0" : ">= 0"}).`,
        refs: collectRefs(k),
      });
    }
  };
  checkNonNeg("netProductSales", "PHARMA-SALES-NEG", "Net Product Sales Non-Negative", "MONEY");
  checkNonNeg("annualRoyaltyPayment", "PHARMA-ROY-NEG", "Annual Royalty Payment Non-Negative", "MONEY");
  checkNonNeg("upfrontPurchasePrice", "PHARMA-UPFRONT-NONPOS", "Upfront Purchase Price Must Be Positive", "MONEY", true);
  checkNonNeg("royaltyCapMultipleX", "PHARMA-CAPMULT-NONPOS", "Royalty Cap Multiple Must Be Positive", "X", true);
  checkNonNeg("cumulativeRoyaltyCap", "PHARMA-CUMCAP-NONPOS", "Cumulative Royalty Cap Must Be Positive", "MONEY", true);
  checkNonNeg("cumulativeRoyaltiesPaid", "PHARMA-CUMPAID-NEG", "Cumulative Royalties Paid Non-Negative", "MONEY");
  checkNonNeg("annualRoyaltyDebtService", "PHARMA-ROYDS-NONPOS", "Annual Royalty Debt Service Must Be Positive", "MONEY", true);
  checkNonNeg("unadjustedPeakSales", "PHARMA-PEAK-NEG", "Unadjusted Peak Sales Non-Negative", "MONEY");
  checkNonNeg("riskAdjustedPeakSales", "PHARMA-RADJPEAK-NEG", "Risk-Adjusted Peak Sales Non-Negative", "MONEY");
  checkNonNeg("riskAdjustedRdCost", "PHARMA-RDCOST-NEG", "Risk-Adjusted R&D Cost Non-Negative", "MONEY");
  checkNonNeg("patentExclusivityYears", "PHARMA-LOE-NEG", "Patent Exclusivity Years Non-Negative", "YRS");
  checkNonNeg("biotechCash", "PHARMA-CASH-NEG", "Biotech Unrestricted Cash Non-Negative", "MONEY");
  checkNonNeg("monthlyCashBurn", "PHARMA-BURN-NONPOS", "Monthly Cash Burn Must Be Positive", "MONEY", true);
  checkNonNeg("cashRunwayMonths", "PHARMA-RUNWAY-NEG", "Cash Runway Months Non-Negative", "MOS");

  const checkPctRange = (k: FieldKey, id: string, title: string) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (v < 0 || v > 100) {
      addCheck({
        id,
        kind: "PHARMA_PIPELINE_RNPV",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: 100,
        actualValue: v,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${title} reported ${v.toFixed(2)}% (must be within [0%, 100%]).`,
        refs: collectRefs(k),
      });
    }
  };
  checkPctRange("royaltyRatePct", "PHARMA-ROYRATE-RANGE", "Royalty Rate % Within [0%, 100%]");
  checkPctRange("phase1PosPct", "PHARMA-P1POS-RANGE", "Phase I PoS % Within [0%, 100%]");
  checkPctRange("phase2PosPct", "PHARMA-P2POS-RANGE", "Phase II PoS % Within [0%, 100%]");
  checkPctRange("phase3PosPct", "PHARMA-P3POS-RANGE", "Phase III PoS % Within [0%, 100%]");
  checkPctRange("ndaApprovalPosPct", "PHARMA-NDAPOS-RANGE", "NDA/BLA Approval PoS % Within [0%, 100%]");
  checkPctRange("cumulativePosPct", "PHARMA-CUMPOS-RANGE", "Cumulative PoS % Within [0%, 100%]");
  checkPctRange("postLoeErosionPct", "PHARMA-EROSION-RANGE", "Post-LOE Erosion % Within [0%, 100%]");

  // ── 1. SYNTHETIC ROYALTY CASH FLOW, CAP MULTIPLE & RDSCR ──
  let computedAnnRoy: number | undefined;
  if (netSales !== undefined && netSales >= 0 && royRate !== undefined && royRate >= 0 && royRate <= 100) {
    computedAnnRoy = netSales * (royRate / 100);
    if (annRoy !== undefined) {
      const diff = annRoy - computedAnnRoy;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedAnnRoy) * 0.005);
      addCheck({
        id: "PHARMA-ROYALTY-PROOF",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("annualRoyaltyPayment")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Annual Royalty Payment Proof (Net Product Sales × Royalty Rate)",
        expectedValue: computedAnnRoy,
        actualValue: annRoy,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatPharmaRoyaltyMoney(netSales, currency)} × ${royRate.toFixed(2)}% = ${formatPharmaRoyaltyMoney(computedAnnRoy, currency)} vs Reported ${formatPharmaRoyaltyMoney(annRoy, currency)}.`,
        refs: collectRefs("netProductSales", "royaltyRatePct", "annualRoyaltyPayment"),
      });
    }
  }
  const effAnnRoy = annRoy ?? computedAnnRoy;

  let computedCumCap: number | undefined;
  if (upfront !== undefined && upfront > 0 && capMult !== undefined && capMult > 0) {
    computedCumCap = upfront * capMult;
    if (cumCap !== undefined) {
      const diff = cumCap - computedCumCap;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedCumCap) * 0.005);
      addCheck({
        id: "PHARMA-CAP-PROOF",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("cumulativeRoyaltyCap")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Cumulative Royalty Cap Proof (Upfront Purchase Price × Cap Multiple)",
        expectedValue: computedCumCap,
        actualValue: cumCap,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatPharmaRoyaltyMoney(upfront, currency)} × ${capMult.toFixed(2)}x = ${formatPharmaRoyaltyMoney(computedCumCap, currency)} vs Reported ${formatPharmaRoyaltyMoney(cumCap, currency)}.`,
        refs: collectRefs("upfrontPurchasePrice", "royaltyCapMultipleX", "cumulativeRoyaltyCap"),
      });
    }
  }
  const effCumCap = cumCap ?? computedCumCap;

  let computedRemCap: number | undefined;
  if (effCumCap !== undefined && cumPaid !== undefined && cumPaid >= 0) {
    computedRemCap = effCumCap - cumPaid;
    const capTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effCumCap) * 0.005);
    if (cumPaid > effCumCap + capTol) {
      addCheck({
        id: "PHARMA-CAP-OVERPAID",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("cumulativeRoyaltiesPaid")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Cumulative Royalties Paid Exceeds Hard Royalty Cap",
        expectedValue: effCumCap,
        actualValue: cumPaid,
        variance: cumPaid - effCumCap,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Cumulative Royalties Paid (${formatPharmaRoyaltyMoney(cumPaid, currency)}) exceeds Hard Cumulative Royalty Cap (${formatPharmaRoyaltyMoney(effCumCap, currency)}) by ${formatPharmaRoyaltyMoney(cumPaid - effCumCap, currency)}.`,
        refs: collectRefs("cumulativeRoyaltyCap", "cumulativeRoyaltiesPaid"),
      });
    }
    if (remCap !== undefined) {
      const diff = remCap - computedRemCap;
      addCheck({
        id: "PHARMA-CAP-HEADROOM-BRIDGE",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("remainingCapHeadroom")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Remaining Cap Headroom Bridge (Cumulative Cap − Royalties Paid)",
        expectedValue: computedRemCap,
        actualValue: remCap,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= capTol ? "PASS" : "FAIL",
        detail: `Cap (${formatPharmaRoyaltyMoney(effCumCap, currency)}) − Paid (${formatPharmaRoyaltyMoney(cumPaid, currency)}) = ${formatPharmaRoyaltyMoney(computedRemCap, currency)} vs Reported ${formatPharmaRoyaltyMoney(remCap, currency)}.`,
        refs: collectRefs("cumulativeRoyaltyCap", "cumulativeRoyaltiesPaid", "remainingCapHeadroom"),
      });
    }
  }
  if (remCap !== undefined && remCap < -(hasExplicitMat ? moneyTol : 1000)) {
    addCheck({
      id: "PHARMA-REM-CAP-NEG",
      kind: "PHARMA_ROYALTY_FINANCING",
      sheetName: getRef("remainingCapHeadroom")?.sheet ?? primarySheet,
      category: "Synthetic Royalty Financing",
      title: "Negative Remaining Royalty Cap Headroom (Cap Exhausted / Overpaid)",
      expectedValue: 0,
      actualValue: remCap,
      variance: remCap,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Remaining Royalty Cap Headroom is negative (${formatPharmaRoyaltyMoney(remCap, currency)}), indicating cap exhaustion or overpayment.`,
      refs: collectRefs("remainingCapHeadroom"),
    });
  }

  let computedRoyYield: number | undefined;
  if (effAnnRoy !== undefined && upfront !== undefined && upfront > 0) {
    computedRoyYield = (effAnnRoy / upfront) * 100;
    if (royYield !== undefined) {
      const diff = royYield - computedRoyYield;
      addCheck({
        id: "PHARMA-YIELD-PROOF",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("royaltyYieldPct")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Current Royalty Yield Proof (Annual Royalty / Upfront Price)",
        expectedValue: computedRoyYield,
        actualValue: royYield,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Royalty Yield = ${computedRoyYield.toFixed(2)}% vs Reported ${royYield.toFixed(2)}%.`,
        refs: collectRefs("annualRoyaltyPayment", "upfrontPurchasePrice", "royaltyYieldPct"),
      });
    }
  }
  const effRoyYield = computedRoyYield !== undefined && royYield !== undefined ? Math.min(computedRoyYield, royYield) : (royYield ?? computedRoyYield);
  if (effRoyYield !== undefined) {
    const status: PharmaRoyaltyCheckStatus = effRoyYield < 6.0 ? "FAIL" : effRoyYield < minRoyaltyYieldPct ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-YIELD-GATE",
      kind: "PHARMA_ROYALTY_FINANCING",
      sheetName: getRef("royaltyYieldPct")?.sheet ?? getRef("annualRoyaltyPayment")?.sheet ?? primarySheet,
      category: "Synthetic Royalty Financing",
      title: `Minimum Royalty Cash Yield Gate (>= ${minRoyaltyYieldPct.toFixed(1)}% PASS, non-overridable FAIL < 6.0%)`,
      expectedValue: minRoyaltyYieldPct,
      actualValue: effRoyYield,
      variance: effRoyYield - minRoyaltyYieldPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Current royalty cash yield (${effRoyYield.toFixed(2)}%) clears >= ${minRoyaltyYieldPct.toFixed(1)}% institutional hurdle.`
          : status === "WARNING"
            ? `WATCH: Royalty cash yield (${effRoyYield.toFixed(2)}%) trails ${minRoyaltyYieldPct.toFixed(1)}% target.`
            : `SUB-PAR ROYALTY YIELD: Cash yield (${effRoyYield.toFixed(2)}%) fell below 6.0% cost-of-capital floor!`,
      refs: collectRefs("royaltyYieldPct", "annualRoyaltyPayment", "upfrontPurchasePrice"),
    });
  }

  let computedRdscr: number | undefined;
  if (effAnnRoy !== undefined && royDs !== undefined && royDs > 0) {
    computedRdscr = effAnnRoy / royDs;
    if (rdscr !== undefined) {
      const diff = rdscr - computedRdscr;
      addCheck({
        id: "PHARMA-RDSCR-PROOF",
        kind: "PHARMA_ROYALTY_FINANCING",
        sheetName: getRef("royaltyDscrX")?.sheet ?? primarySheet,
        category: "Synthetic Royalty Financing",
        title: "Royalty Debt Service Coverage (RDSCR) Proof (Annual Royalty / Royalty Debt Service)",
        expectedValue: computedRdscr,
        actualValue: rdscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Computed RDSCR = ${computedRdscr.toFixed(2)}x vs Reported ${rdscr.toFixed(2)}x.`,
        refs: collectRefs("annualRoyaltyPayment", "annualRoyaltyDebtService", "royaltyDscrX"),
      });
    }
  }
  const effRdscr = computedRdscr !== undefined && rdscr !== undefined ? Math.min(computedRdscr, rdscr) : (rdscr ?? computedRdscr);
  if (effRdscr !== undefined) {
    const status: PharmaRoyaltyCheckStatus = effRdscr < 1.1 ? "FAIL" : effRdscr < minRdscrX ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-RDSCR-GATE",
      kind: "PHARMA_ROYALTY_FINANCING",
      sheetName: getRef("royaltyDscrX")?.sheet ?? primarySheet,
      category: "Synthetic Royalty Financing",
      title: `Royalty DSCR Covenant Gate (>= ${minRdscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.10x)`,
      expectedValue: minRdscrX,
      actualValue: effRdscr,
      variance: effRdscr - minRdscrX,
      unit: "X",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Royalty DSCR (${effRdscr.toFixed(2)}x) clears >= ${minRdscrX.toFixed(2)}x securitization covenant.`
          : status === "WARNING"
            ? `WATCH: Royalty DSCR (${effRdscr.toFixed(2)}x) is below ${minRdscrX.toFixed(2)}x target.`
            : `ROYALTY COVERAGE BREACH: RDSCR (${effRdscr.toFixed(2)}x) fell below 1.10x cash-trap floor!`,
      refs: collectRefs("royaltyDscrX", "annualRoyaltyPayment", "annualRoyaltyDebtService"),
    });
  }

  // ── 2. CLINICAL PIPELINE rNPV & CUMULATIVE FDA PoS ──
  const stagePosList = [p1, p2, p3, nda].filter((v): v is number => v !== undefined && v >= 0 && v <= 100);
  let computedCumPos: number | undefined;
  if (stagePosList.length >= 2) {
    computedCumPos = stagePosList.reduce((acc, p) => acc * (p / 100), 1) * 100;
    if (cumPos !== undefined) {
      const diff = cumPos - computedCumPos;
      addCheck({
        id: "PHARMA-POS-CHAIN-PROOF",
        kind: "PHARMA_PIPELINE_RNPV",
        sheetName: getRef("cumulativePosPct")?.sheet ?? primarySheet,
        category: "Pipeline rNPV & Clinical PoS",
        title: "Cumulative FDA Clinical PoS Chain Proof (Product of Phase Transition Probabilities)",
        expectedValue: computedCumPos,
        actualValue: cumPos,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.3 ? "PASS" : "FAIL",
        detail: `Stage-chain Cumulative PoS = ${computedCumPos.toFixed(2)}% vs Reported ${cumPos.toFixed(2)}%.`,
        refs: collectRefs("phase1PosPct", "phase2PosPct", "phase3PosPct", "ndaApprovalPosPct", "cumulativePosPct"),
      });
    }
  }
  const effCumPos = cumPos ?? computedCumPos;

  let computedRadjPeak: number | undefined;
  if (unadjPeak !== undefined && unadjPeak >= 0 && effCumPos !== undefined && effCumPos >= 0 && effCumPos <= 100) {
    computedRadjPeak = unadjPeak * (effCumPos / 100);
    if (radjPeak !== undefined) {
      const diff = radjPeak - computedRadjPeak;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedRadjPeak) * 0.01);
      addCheck({
        id: "PHARMA-RADJ-PEAK-PROOF",
        kind: "PHARMA_PIPELINE_RNPV",
        sheetName: getRef("riskAdjustedPeakSales")?.sheet ?? primarySheet,
        category: "Pipeline rNPV & Clinical PoS",
        title: "Risk-Adjusted Peak Sales Proof (Unadjusted Peak Sales × Cumulative PoS)",
        expectedValue: computedRadjPeak,
        actualValue: radjPeak,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatPharmaRoyaltyMoney(unadjPeak, currency)} × ${effCumPos.toFixed(2)}% = ${formatPharmaRoyaltyMoney(computedRadjPeak, currency)} vs Reported ${formatPharmaRoyaltyMoney(radjPeak, currency)}.`,
        refs: collectRefs("unadjustedPeakSales", "cumulativePosPct", "riskAdjustedPeakSales"),
      });
    }
  }

  let computedRnpv: number | undefined;
  if (unadjNpv !== undefined && effCumPos !== undefined && effCumPos >= 0 && effCumPos <= 100) {
    computedRnpv = unadjNpv * (effCumPos / 100) - (radjRd ?? 0);
    if (rnpv !== undefined) {
      const diff = rnpv - computedRnpv;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedRnpv) * 0.01);
      addCheck({
        id: "PHARMA-RNPV-BRIDGE",
        kind: "PHARMA_PIPELINE_RNPV",
        sheetName: getRef("pipelineRnpv")?.sheet ?? primarySheet,
        category: "Pipeline rNPV & Clinical PoS",
        title: "Pipeline rNPV Bridge (Unadjusted Commercial NPV × Cumulative PoS − Risk-Adjusted R&D Cost)",
        expectedValue: computedRnpv,
        actualValue: rnpv,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatPharmaRoyaltyMoney(unadjNpv, currency)} × ${effCumPos.toFixed(2)}% − ${formatPharmaRoyaltyMoney(radjRd ?? 0, currency)} = ${formatPharmaRoyaltyMoney(computedRnpv, currency)} vs Reported ${formatPharmaRoyaltyMoney(rnpv, currency)}.`,
        refs: collectRefs("unadjustedCommercialNpv", "cumulativePosPct", "riskAdjustedRdCost", "pipelineRnpv"),
      });
    }
  }
  const effRnpv = rnpv ?? computedRnpv;

  let computedRnpvCov: number | undefined;
  if (effRnpv !== undefined && upfront !== undefined && upfront > 0) {
    computedRnpvCov = effRnpv / upfront;
    if (rnpvCov !== undefined) {
      const diff = rnpvCov - computedRnpvCov;
      addCheck({
        id: "PHARMA-RNPV-COV-PROOF",
        kind: "PHARMA_PIPELINE_RNPV",
        sheetName: getRef("rnpvCoverageX")?.sheet ?? primarySheet,
        category: "Pipeline rNPV & Clinical PoS",
        title: "rNPV Asset Coverage Proof (Pipeline rNPV / Upfront Purchase Price)",
        expectedValue: computedRnpvCov,
        actualValue: rnpvCov,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Computed rNPV Coverage = ${computedRnpvCov.toFixed(2)}x vs Reported ${rnpvCov.toFixed(2)}x.`,
        refs: collectRefs("pipelineRnpv", "upfrontPurchasePrice", "rnpvCoverageX"),
      });
    }
  }
  const effRnpvCov = computedRnpvCov !== undefined && rnpvCov !== undefined ? Math.min(computedRnpvCov, rnpvCov) : (rnpvCov ?? computedRnpvCov);
  if (effRnpvCov !== undefined) {
    const status: PharmaRoyaltyCheckStatus = effRnpvCov < 1.0 ? "FAIL" : effRnpvCov < minRnpvCoverageX ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-RNPV-COV-GATE",
      kind: "PHARMA_PIPELINE_RNPV",
      sheetName: getRef("rnpvCoverageX")?.sheet ?? getRef("pipelineRnpv")?.sheet ?? primarySheet,
      category: "Pipeline rNPV & Clinical PoS",
      title: `rNPV-to-Upfront Coverage Gate (>= ${minRnpvCoverageX.toFixed(2)}x PASS, non-overridable FAIL < 1.00x)`,
      expectedValue: minRnpvCoverageX,
      actualValue: effRnpvCov,
      variance: effRnpvCov - minRnpvCoverageX,
      unit: "X",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Pipeline rNPV covers ${effRnpvCov.toFixed(2)}x of upfront purchase consideration.`
          : status === "WARNING"
            ? `WATCH: Thin rNPV safety margin (${effRnpvCov.toFixed(2)}x < ${minRnpvCoverageX.toFixed(2)}x target).`
            : `NEGATIVE-NPV ACQUISITION: Pipeline rNPV (${effRnpvCov.toFixed(2)}x) does not cover 1.00x of upfront purchase price!`,
      refs: collectRefs("pipelineRnpv", "upfrontPurchasePrice", "rnpvCoverageX"),
    });
  }

  // ── 3. PATENT CLIFF (LOE) & BIOTECH CASH RUNWAY ──
  if (loeYrs !== undefined && loeYrs >= 0) {
    const status: PharmaRoyaltyCheckStatus = loeYrs < 3.0 ? "FAIL" : loeYrs < minLoeYears ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-LOE-RUNWAY-GATE",
      kind: "PHARMA_LOE_RUNWAY",
      sheetName: getRef("patentExclusivityYears")?.sheet ?? primarySheet,
      category: "Patent Cliff (LOE) & Runway",
      title: `Patent Exclusivity Runway Gate (>= ${minLoeYears.toFixed(1)} yrs PASS, non-overridable FAIL < 3.0 yrs)`,
      expectedValue: minLoeYears,
      actualValue: loeYrs,
      variance: loeYrs - minLoeYears,
      unit: "YRS",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Remaining patent exclusivity (${loeYrs.toFixed(1)} yrs) clears >= ${minLoeYears.toFixed(1)} yrs institutional duration bar.`
          : status === "WARNING"
            ? `WATCH: Patent LOE cliff within ${loeYrs.toFixed(1)} years (< ${minLoeYears.toFixed(1)} yrs target).`
            : `IMMINENT PATENT CLIFF: Only ${loeYrs.toFixed(1)} years of patent exclusivity remaining (< 3.0 yrs floor)!`,
      refs: collectRefs("patentExclusivityYears"),
    });
  }

  if (loeEros !== undefined && loeEros >= 0 && loeEros <= 100) {
    const status: PharmaRoyaltyCheckStatus = loeEros > 85.0 ? "FAIL" : loeEros > 70.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-LOE-EROSION-GATE",
      kind: "PHARMA_LOE_RUNWAY",
      sheetName: getRef("postLoeErosionPct")?.sheet ?? primarySheet,
      category: "Patent Cliff (LOE) & Runway",
      title: "Post-LOE Generic / Biosimilar Erosion Gate (<= 70.0% PASS, FAIL > 85.0% Small-Molecule Cliff)",
      expectedValue: 70.0,
      actualValue: loeEros,
      variance: loeEros - 70.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Modeled post-LOE erosion (${loeEros.toFixed(1)}%) reflects durable biologic/orphan tail.`
          : status === "WARNING"
            ? `WATCH: Steep post-LOE erosion (${loeEros.toFixed(1)}%) leaves minimal terminal tail value.`
            : `CLIFF EROSION RISK: Post-LOE erosion (${loeEros.toFixed(1)}%) exceeds 85.0% — zero post-patent residual value!`,
      refs: collectRefs("postLoeErosionPct"),
    });
  }

  let computedRunway: number | undefined;
  if (cash !== undefined && cash >= 0 && burn !== undefined && burn > 0) {
    computedRunway = cash / burn;
    if (runway !== undefined) {
      const diff = runway - computedRunway;
      addCheck({
        id: "PHARMA-RUNWAY-PROOF",
        kind: "PHARMA_LOE_RUNWAY",
        sheetName: getRef("cashRunwayMonths")?.sheet ?? primarySheet,
        category: "Patent Cliff (LOE) & Runway",
        title: "Biotech Cash Runway Proof (Unrestricted Cash / Monthly Cash Burn)",
        expectedValue: computedRunway,
        actualValue: runway,
        variance: diff,
        unit: "MOS",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `${formatPharmaRoyaltyMoney(cash, currency)} / ${formatPharmaRoyaltyMoney(burn, currency)}/mo = ${computedRunway.toFixed(1)} mos vs Reported ${runway.toFixed(1)} mos.`,
        refs: collectRefs("biotechCash", "monthlyCashBurn", "cashRunwayMonths"),
      });
    }
  }
  const effRunway = computedRunway !== undefined && runway !== undefined ? Math.min(computedRunway, runway) : (runway ?? computedRunway);
  if (effRunway !== undefined) {
    const status: PharmaRoyaltyCheckStatus = effRunway < 12.0 ? "FAIL" : effRunway < minRunwayMonths ? "WARNING" : "PASS";
    addCheck({
      id: "PHARMA-RUNWAY-GATE",
      kind: "PHARMA_LOE_RUNWAY",
      sheetName: getRef("cashRunwayMonths")?.sheet ?? getRef("biotechCash")?.sheet ?? primarySheet,
      category: "Patent Cliff (LOE) & Runway",
      title: `Biotech Cash Runway Gate (>= ${minRunwayMonths.toFixed(1)} mos PASS, non-overridable FAIL < 12.0 mos)`,
      expectedValue: minRunwayMonths,
      actualValue: effRunway,
      variance: effRunway - minRunwayMonths,
      unit: "MOS",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Cash runway (${effRunway.toFixed(1)} mos) covers clinical readout horizon (>= ${minRunwayMonths.toFixed(1)} mos).`
          : status === "WARNING"
            ? `WATCH: Cash runway (${effRunway.toFixed(1)} mos) is below ${minRunwayMonths.toFixed(1)} mos — equity raise likely ahead of Phase readout.`
            : `GOING-CONCERN DILUTION RISK: Cash runway (${effRunway.toFixed(1)} mos) fell below 12.0-month ASC 205-40 floor!`,
      refs: collectRefs("biotechCash", "monthlyCashBurn", "cashRunwayMonths"),
    });
  }

  // ── 4. MULTI-DRUG ROYALTY & CLINICAL PIPELINE SCHEDULE ──
  let schedTotalPeak: number | undefined;
  let schedTotalRadj: number | undefined;
  let schedTotalRoy: number | undefined;
  let schedTotalRnpv: number | undefined;

  if (drugs.length > 0) {
    const primaryIdx = drugs[0]!.tableIdx;
    const distinctTables = new Set(drugs.map((d) => d.tableIdx));
    const multiTbl = distinctTables.size > 1;
    if (multiTbl) warnings.push(`Multiple Drug Pipeline tables (${distinctTables.size}) detected; headline reconciliation scoped to primary table.`);
    const tid = (t: number) => (multiTbl ? `-T${t}` : "");

    const seen = new Set<string>();
    let dupIdx = 0;
    for (const d of drugs) {
      const k = `${d.tableIdx}:${d.drugName.toLowerCase()}`;
      if (seen.has(k)) {
        dupIdx++;
        addCheck({
          id: dupIdx === 1 ? `PHARMA-PIPE-DUP${tid(d.tableIdx)}` : `PHARMA-PIPE-DUP-${dupIdx}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.unadjustedPeakSales?.sheet ?? d.refs.assetRnpv?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Duplicate Drug Asset in Pipeline Schedule (${d.drugName})`,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Drug asset "${d.drugName}" appears multiple times in the same pipeline schedule.`,
          refs: [d.refs.unadjustedPeakSales, d.refs.assetRnpv].filter(Boolean) as PharmaRoyaltyCellRef[],
        });
      }
      seen.add(k);

      if (d.unadjustedPeakSales !== undefined && d.unadjustedPeakSales < 0) {
        addCheck({
          id: `PHARMA-PIPE-NEG-PEAK-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.unadjustedPeakSales?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Negative Peak Sales — ${d.drugName}`,
          expectedValue: 0,
          actualValue: d.unadjustedPeakSales,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports negative peak sales (${formatPharmaRoyaltyMoney(d.unadjustedPeakSales, currency)}).`,
          refs: d.refs.unadjustedPeakSales ? [d.refs.unadjustedPeakSales] : [],
        });
      }
      if (d.riskAdjustedPeakSales !== undefined && d.riskAdjustedPeakSales < 0) {
        addCheck({
          id: `PHARMA-PIPE-NEG-RADJ-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.riskAdjustedPeakSales?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Negative Risk-Adjusted Peak Sales — ${d.drugName}`,
          expectedValue: 0,
          actualValue: d.riskAdjustedPeakSales,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports negative risk-adjusted peak sales (${formatPharmaRoyaltyMoney(d.riskAdjustedPeakSales, currency)}).`,
          refs: d.refs.riskAdjustedPeakSales ? [d.refs.riskAdjustedPeakSales] : [],
        });
      }
      if (d.annualRoyalty !== undefined && d.annualRoyalty < 0) {
        addCheck({
          id: `PHARMA-PIPE-NEG-ROY-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.annualRoyalty?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Negative Annual Royalty — ${d.drugName}`,
          expectedValue: 0,
          actualValue: d.annualRoyalty,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports negative annual royalty (${formatPharmaRoyaltyMoney(d.annualRoyalty, currency)}).`,
          refs: d.refs.annualRoyalty ? [d.refs.annualRoyalty] : [],
        });
      }
      if (d.posPct !== undefined && (d.posPct < 0 || d.posPct > 100)) {
        addCheck({
          id: `PHARMA-PIPE-POS-RANGE-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.unadjustedPeakSales?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Out-of-Range PoS % — ${d.drugName}`,
          expectedValue: 100,
          actualValue: d.posPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports PoS of ${d.posPct.toFixed(2)}% (must be within [0%, 100%]).`,
          refs: [d.refs.unadjustedPeakSales, d.refs.riskAdjustedPeakSales].filter(Boolean) as PharmaRoyaltyCellRef[],
        });
      }
      if (d.royaltyRatePct !== undefined && (d.royaltyRatePct < 0 || d.royaltyRatePct > 100)) {
        addCheck({
          id: `PHARMA-PIPE-ROYRATE-RANGE-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.annualRoyalty?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Out-of-Range Royalty Rate % — ${d.drugName}`,
          expectedValue: 100,
          actualValue: d.royaltyRatePct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports Royalty Rate of ${d.royaltyRatePct.toFixed(2)}% (must be within [0%, 100%]).`,
          refs: d.refs.annualRoyalty ? [d.refs.annualRoyalty] : [],
        });
      }
      if (d.loeYears !== undefined && d.loeYears < 0) {
        addCheck({
          id: `PHARMA-PIPE-NEG-LOE-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.assetRnpv?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Negative LOE Runway — ${d.drugName}`,
          expectedValue: 0,
          actualValue: d.loeYears,
          unit: "YRS",
          currency,
          status: "FAIL",
          detail: `Asset "${d.drugName}" reports negative patent exclusivity (${d.loeYears} yrs).`,
          refs: d.refs.assetRnpv ? [d.refs.assetRnpv] : [],
        });
      }
      if (d.unadjustedPeakSales !== undefined && d.posPct !== undefined && d.posPct >= 0 && d.posPct <= 100 && d.riskAdjustedPeakSales !== undefined) {
        const expRadj = d.unadjustedPeakSales * (d.posPct / 100);
        const diff = d.riskAdjustedPeakSales - expRadj;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expRadj) * 0.01);
        addCheck({
          id: `PHARMA-PIPE-RADJ-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.riskAdjustedPeakSales?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Asset Risk-Adjusted Peak Sales Proof — ${d.drugName}`,
          expectedValue: expRadj,
          actualValue: d.riskAdjustedPeakSales,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Peak (${formatPharmaRoyaltyMoney(d.unadjustedPeakSales, currency)}) × PoS (${d.posPct.toFixed(1)}%) = ${formatPharmaRoyaltyMoney(expRadj, currency)} vs Reported ${formatPharmaRoyaltyMoney(d.riskAdjustedPeakSales, currency)}.`,
          refs: [d.refs.unadjustedPeakSales, d.refs.riskAdjustedPeakSales].filter(Boolean) as PharmaRoyaltyCellRef[],
        });
      }
      const salesBase = d.riskAdjustedPeakSales ?? d.unadjustedPeakSales;
      if (salesBase !== undefined && d.royaltyRatePct !== undefined && d.royaltyRatePct >= 0 && d.royaltyRatePct <= 100 && d.annualRoyalty !== undefined) {
        const expRoy = salesBase * (d.royaltyRatePct / 100);
        const diff = d.annualRoyalty - expRoy;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expRoy) * 0.01);
        addCheck({
          id: `PHARMA-PIPE-ROY-${d.row}${tid(d.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: d.refs.annualRoyalty?.sheet ?? primarySheet,
          category: "Drug Pipeline Schedule",
          title: `Asset Annual Royalty Proof — ${d.drugName}`,
          expectedValue: expRoy,
          actualValue: d.annualRoyalty,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sales (${formatPharmaRoyaltyMoney(salesBase, currency)}) × Rate (${d.royaltyRatePct.toFixed(2)}%) = ${formatPharmaRoyaltyMoney(expRoy, currency)} vs Reported ${formatPharmaRoyaltyMoney(d.annualRoyalty, currency)}.`,
          refs: [d.refs.riskAdjustedPeakSales ?? d.refs.unadjustedPeakSales, d.refs.annualRoyalty].filter(Boolean) as PharmaRoyaltyCellRef[],
        });
      }
    }

    const pRows = drugs.filter((d) => d.tableIdx === primaryIdx);
    if (pRows.some((r) => r.unadjustedPeakSales !== undefined)) schedTotalPeak = pRows.reduce((a, r) => a + (r.unadjustedPeakSales ?? 0), 0);
    if (pRows.some((r) => r.riskAdjustedPeakSales !== undefined)) schedTotalRadj = pRows.reduce((a, r) => a + (r.riskAdjustedPeakSales ?? 0), 0);
    if (pRows.some((r) => r.annualRoyalty !== undefined)) schedTotalRoy = pRows.reduce((a, r) => a + (r.annualRoyalty ?? 0), 0);
    if (pRows.some((r) => r.assetRnpv !== undefined)) schedTotalRnpv = pRows.reduce((a, r) => a + (r.assetRnpv ?? 0), 0);

    for (const ft of footings) {
      const slice = drugs.slice(ft.start, ft.end);
      const chkFt = (ef: ExtractedField | undefined, sumVal: number, suf: string, label: string) => {
        if (!ef) return;
        const diff = ef.value - sumVal;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sumVal) * 0.005);
        addCheck({
          id: `PHARMA-PIPE-FOOT-${suf}${tid(ft.tableIdx)}`,
          kind: "PHARMA_PIPELINE_SCHEDULE",
          sheetName: ft.sheet,
          category: "Drug Pipeline Schedule",
          title: `Pipeline Schedule ${label} Footing Proof`,
          expectedValue: sumVal,
          actualValue: ef.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${label} (${formatPharmaRoyaltyMoney(sumVal, currency)}) vs Total Row (${formatPharmaRoyaltyMoney(ef.value, currency)}).`,
          refs: [ef.ref],
        });
      };
      chkFt(ft.peak, slice.reduce((a, r) => a + (r.unadjustedPeakSales ?? 0), 0), "PEAK", "Unadjusted Peak Sales");
      chkFt(ft.radjPeak, slice.reduce((a, r) => a + (r.riskAdjustedPeakSales ?? 0), 0), "RADJ", "Risk-Adjusted Peak Sales");
      chkFt(ft.royalty, slice.reduce((a, r) => a + (r.annualRoyalty ?? 0), 0), "ROY", "Annual Royalty");
      chkFt(ft.rnpv, slice.reduce((a, r) => a + (r.assetRnpv ?? 0), 0), "RNPV", "Asset rNPV");
    }

    if (schedTotalRnpv !== undefined && rnpv !== undefined) {
      const diff = schedTotalRnpv - rnpv;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(rnpv) * 0.005);
      addCheck({
        id: "PHARMA-PIPE-HEADLINE-RNPV",
        kind: "PHARMA_PIPELINE_SCHEDULE",
        sheetName: pRows[0]?.refs.assetRnpv?.sheet ?? primarySheet,
        category: "Drug Pipeline Schedule",
        title: "Pipeline Schedule Total rNPV Reconciles to Headline Pipeline rNPV",
        expectedValue: rnpv,
        actualValue: schedTotalRnpv,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule rNPV (${formatPharmaRoyaltyMoney(schedTotalRnpv, currency)}) vs Headline rNPV (${formatPharmaRoyaltyMoney(rnpv, currency)}).`,
        refs: collectRefs("pipelineRnpv"),
      });
    }
    if (schedTotalRoy !== undefined && annRoy !== undefined) {
      const diff = schedTotalRoy - annRoy;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(annRoy) * 0.005);
      addCheck({
        id: "PHARMA-PIPE-HEADLINE-ROY",
        kind: "PHARMA_PIPELINE_SCHEDULE",
        sheetName: pRows[0]?.refs.annualRoyalty?.sheet ?? primarySheet,
        category: "Drug Pipeline Schedule",
        title: "Pipeline Schedule Total Royalty Reconciles to Headline Annual Royalty",
        expectedValue: annRoy,
        actualValue: schedTotalRoy,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Annual Royalty (${formatPharmaRoyaltyMoney(schedTotalRoy, currency)}) vs Headline Annual Royalty (${formatPharmaRoyaltyMoney(annRoy, currency)}).`,
        refs: collectRefs("annualRoyaltyPayment"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "PHARMA_EVAL_ERROR" ||
        c.id.endsWith("-GATE") ||
        c.id.endsWith("-PROOF") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-RANGE") ||
        c.id.startsWith("PHARMA-PIPE-")),
  );

  let royaltyScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && royaltyScore > 55) royaltyScore = 55;
  royaltyScore = Math.max(0, Math.min(100, royaltyScore));

  const royaltyGrade: PharmaRoyaltyMetrics["royaltyGrade"] =
    royaltyScore >= 95 ? "A+" : royaltyScore >= 85 ? "A" : royaltyScore >= 75 ? "B" : royaltyScore >= 65 ? "C" : royaltyScore >= 50 ? "D" : "F";
  const overallStatus: PharmaRoyaltyAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) warnings.push("Pharma Royalty / rNPV anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      netProductSales: netSales,
      royaltyRatePct: royRate,
      annualRoyaltyPayment: effAnnRoy,
      upfrontPurchasePrice: upfront,
      royaltyCapMultipleX: capMult,
      cumulativeRoyaltyCap: effCumCap,
      cumulativeRoyaltiesPaid: cumPaid,
      remainingCapHeadroom: remCap ?? computedRemCap,
      royaltyYieldPct: royYield ?? computedRoyYield,
      annualRoyaltyDebtService: royDs,
      royaltyDscrX: rdscr ?? computedRdscr,
      phase1PosPct: p1,
      phase2PosPct: p2,
      phase3PosPct: p3,
      ndaApprovalPosPct: nda,
      cumulativePosPct: effCumPos,
      unadjustedPeakSales: unadjPeak,
      riskAdjustedPeakSales: radjPeak ?? computedRadjPeak,
      unadjustedCommercialNpv: unadjNpv,
      riskAdjustedRdCost: radjRd,
      pipelineRnpv: effRnpv,
      rnpvCoverageX: rnpvCov ?? computedRnpvCov,
      patentExclusivityYears: loeYrs,
      postLoeErosionPct: loeEros,
      biotechCash: cash,
      monthlyCashBurn: burn,
      cashRunwayMonths: runway ?? computedRunway,
      drugCount: overallStatus === "INCOMPLETE" ? 0 : drugs.length,
      scheduleTotalPeakSales: schedTotalPeak,
      scheduleTotalRadjPeakSales: schedTotalRadj,
      scheduleTotalAnnualRoyalty: schedTotalRoy,
      scheduleTotalRnpv: schedTotalRnpv,
      royaltyScore,
      royaltyGrade,
    },
    checks,
    drugs: overallStatus === "INCOMPLETE" ? [] : drugs,
    warnings,
  };
}

function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\\|`[\]()<>]/g, (ch) => `\\${ch}`);
}

function escMdCodeSpan(s: string): string {
  const clean = s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n`]+/g, " ");
  return `\`${clean}\``;
}

export function renderPharmaRoyaltyRnpvMarkdown(
  report: PharmaRoyaltyAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Pharma & Biotech Royalty Financing, Pipeline rNPV & LOE Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #43 · 1,780 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Biopharma / Counterparty:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Valuation Date / Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.royaltyScore}/100 (${m.royaltyGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Pharma Royalty, Pipeline rNPV & Patent Cliff Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Net Product Sales / Royalty Rate / Annual Royalty / Cash Yield | ${formatPharmaRoyaltyMoney(m.netProductSales, m.currency)} / ${fp(m.royaltyRatePct)} / ${formatPharmaRoyaltyMoney(m.annualRoyaltyPayment, m.currency)} / ${fp(m.royaltyYieldPct)} |`,
    `| Upfront Price / Royalty Cap / Cap Headroom / RDSCR | ${formatPharmaRoyaltyMoney(m.upfrontPurchasePrice, m.currency)} / ${formatPharmaRoyaltyMoney(m.cumulativeRoyaltyCap, m.currency)} / ${formatPharmaRoyaltyMoney(m.remainingCapHeadroom, m.currency)} / ${fx(m.royaltyDscrX)} |`,
    `| Cumulative PoS / Risk-Adj Peak Sales / Pipeline rNPV / rNPV Coverage | ${fp(m.cumulativePosPct)} / ${formatPharmaRoyaltyMoney(m.riskAdjustedPeakSales, m.currency)} / ${formatPharmaRoyaltyMoney(m.pipelineRnpv, m.currency)} / ${fx(m.rnpvCoverageX)} |`,
    `| Patent LOE Runway / Post-LOE Erosion / Cash Runway | ${m.patentExclusivityYears !== undefined ? `${m.patentExclusivityYears.toFixed(1)} yrs` : "—"} / ${fp(m.postLoeErosionPct)} / ${m.cashRunwayMonths !== undefined ? `${m.cashRunwayMonths.toFixed(1)} mos` : "—"} |`,
    "",
  );
  if (report.drugs.length > 0) {
    lines.push(
      "## Drug Royalty & Clinical Pipeline Schedule",
      "",
      "| Drug / Program | Stage | Peak Sales | PoS | Risk-Adj Peak | Royalty Rate | Annual Royalty | Asset rNPV | LOE (yrs) |",
      "|---|---|---:|---:|---:|---:|---:|---:|---:|",
    );
    for (const d of report.drugs) {
      lines.push(
        `| ${escMdInline(d.drugName)} | ${escMdInline(d.stage ?? "—")} | ${formatPharmaRoyaltyMoney(d.unadjustedPeakSales, m.currency)} | ${fp(d.posPct)} | ${formatPharmaRoyaltyMoney(d.riskAdjustedPeakSales, m.currency)} | ${fp(d.royaltyRatePct)} | ${formatPharmaRoyaltyMoney(d.annualRoyalty, m.currency)} | ${formatPharmaRoyaltyMoney(d.assetRnpv, m.currency)} | ${d.loeYears !== undefined ? d.loeYears.toFixed(1) : "—"} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic Pharma Royalty & Pipeline rNPV Proofs",
    "",
    "| ID | Status | Category | Check | Detail |",
    "|---|---|---|---|---|",
  );
  for (const c of report.checks) {
    lines.push(`| ${escMdInline(c.id)} | **${c.status}** | ${escMdInline(c.category)} | ${escMdInline(c.title)} | ${escMdInline(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }
  return lines.join("\n");
}

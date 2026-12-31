/**
 * Crossfoot Institutional Fund Finance, Subscription Credit Facility (Sub-Line) & NAV Lending Borrowing-Base Engine
 * (v16.1.0 — Enterprise Super-Engine #39 · 1,740 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of PE / Private Credit / Infrastructure / Real Estate Fund Subscription
 * Lines (Capital Call Facilities), Borrowing Base Certificates (BBC) & NAV Lending Facilities:
 *   1. LP Capital Commitment & Uncalled Capital Bridge (`SUBLINE_UNCALLED_BRIDGE`):
 *      - Total Fund Commitments − Cumulative Called Capital = Uncalled Capital Commitments
 *      - Called Capital % Proof (Called / Total Commitments × 100)
 *      - Credit-Tier Bridge: Included LP Uncalled + Designated LP Uncalled + Excluded LP Uncalled = Total Uncalled
 *      - Included Investor Quality Gate (>= 60.0% PASS, WATCH < 60%, non-overridable FAIL < 35%)
 *      - Excluded Investor Share Gate (<= 15.0% PASS, WATCH > 15%, FAIL > 30%)
 *   2. Borrowing Base Advance-Rate Cascade & Concentration Caps (`SUBLINE_BORROWING_BASE`):
 *      - Included BB = Included Uncalled × Included Advance Rate; Designated BB = Designated Uncalled × Designated Advance Rate
 *      - Gross Borrowing Base = Included BB + Designated BB
 *      - Net Borrowing Base = Gross Borrowing Base − Concentration Excess Haircut − Excused / Defaulting LP Haircut
 *      - Effective Advance Rate Proof (Net BB / Total Uncalled × 100)
 *      - Facility Utilization & Headroom: Available Capacity = min(Facility Size, Net BB) − Drawn Sub-Line − Outstanding LCs
 *      - Borrowing Base Coverage Ratio = Net BB / (Drawn Sub-Line + LCs) (>= 1.10x PASS, WATCH < 1.10x, non-overridable FAIL < 1.00x Mandatory Prepayment!)
 *      - Single-LP Concentration Cap Gate (<= 20.0% PASS, WATCH > 20%, FAIL > 35%)
 *      - Defaulting LP Share Gate (== 0% PASS, WATCH <= 5%, FAIL > 5%)
 *      - Overcall / Unfunded Coverage Gate (Total Uncalled / Total Facility Usage >= 1.50x PASS, WATCH < 1.50x, FAIL < 1.10x)
 *   3. NAV Lending Facility Covenants (`SUBLINE_NAV_FACILITY`):
 *      - NAV Loan-to-Value (LTV) Proof (NAV Debt / Eligible Portfolio NAV × 100) & Gate (<= 25% PASS, WATCH 25%..35%, non-overridable FAIL > 40% Cash Sweep / Default!)
 *      - NAV Asset Coverage Ratio Proof (Eligible Portfolio NAV / NAV Debt >= 4.00x PASS, WATCH < 4.00x, FAIL < 2.50x)
 *      - Portfolio Diversification Gate (Eligible Portfolio Companies >= 8 PASS, WATCH < 8, FAIL < 4)
 *      - Top-1 Portfolio Asset Concentration Gate (<= 20.0% PASS, WATCH > 20%, FAIL > 35%)
 *      - NAV Cash Interest / Distributions Coverage Ratio (>= 1.50x PASS, WATCH < 1.50x, FAIL < 1.00x)
 *   4. LP Borrowing-Base Investor Roster Schedule (`SUBLINE_LP_SCHEDULE`):
 *      - Multi-row LP Roster parsing (LP Investor, Credit Tier, Total Commitment, Uncalled Commitment, Advance Rate %, BB Contribution, Uncalled Share %)
 *      - Per-LP BB contribution proof (Uncalled × Advance Rate; Excluded tier forced to 0%), duplicate LP check, non-negativity guards, footing proofs & headline reconciliation
 *   5. Fail-Closed Formula Integrity Gate (`SUBLINE_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type SubLineCheckKind =
  | "SUBLINE_UNCALLED_BRIDGE"
  | "SUBLINE_BORROWING_BASE"
  | "SUBLINE_NAV_FACILITY"
  | "SUBLINE_LP_SCHEDULE"
  | "SUBLINE_EVAL_ERROR";

export type SubLineCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface SubLineCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface SubLineAuditCheck {
  id: string;
  kind: SubLineCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "COUNT";
  currency: string;
  status: SubLineCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: SubLineCellRef[];
}

export interface SubLineLpRow {
  lpName: string;
  row: number;
  tableIdx: number;
  creditTier?: "INCLUDED" | "DESIGNATED" | "EXCLUDED";
  totalCommitment?: number;
  uncalledCommitment?: number;
  advanceRatePct?: number;
  borrowingBaseContrib?: number;
  uncalledSharePct?: number;
  status?: string;
  refs: {
    totalCommitment?: SubLineCellRef;
    uncalledCommitment?: SubLineCellRef;
    borrowingBaseContrib?: SubLineCellRef;
  };
}

export interface SubLineMetrics {
  currency: string;
  totalFundCommitments?: number;
  cumulativeCalledCapital?: number;
  uncalledCapitalCommitments?: number;
  calledCapitalPct?: number;
  includedLpUncalled?: number;
  designatedLpUncalled?: number;
  excludedLpUncalled?: number;
  includedLpSharePct?: number;
  excludedLpSharePct?: number;
  includedAdvanceRatePct?: number;
  designatedAdvanceRatePct?: number;
  includedBorrowingBase?: number;
  designatedBorrowingBase?: number;
  grossBorrowingBase?: number;
  concentrationHaircut?: number;
  excusedDefaultingHaircut?: number;
  netBorrowingBase?: number;
  effectiveAdvanceRatePct?: number;
  facilityCommitmentSize?: number;
  drawnSubLineBalance?: number;
  outstandingLettersOfCredit?: number;
  totalFacilityUsage?: number;
  availableBorrowingCapacity?: number;
  borrowingBaseCoverageX?: number;
  unfundedCoverageX?: number;
  maxSingleLpSharePct?: number;
  defaultingLpSharePct?: number;
  eligiblePortfolioNav?: number;
  navFacilityDebt?: number;
  navLtvPct?: number;
  navAssetCoverageX?: number;
  eligiblePortfolioCount?: number;
  topPortfolioAssetSharePct?: number;
  navInterestCoverageX?: number;
  lpRosterCount: number;
  rosterTotalCommitment?: number;
  rosterTotalUncalled?: number;
  rosterTotalBorrowingBase?: number;
  subLineScore: number;
  subLineGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface SubLineAuditOptions {
  currency?: string;
  materiality?: number;
  minBbCoverageX?: number; // default 1.10x (non-overridable FAIL < 1.00x)
  maxNavLtvPct?: number; // default 25.0% (non-overridable FAIL > 40.0%)
  maxSingleLpPct?: number; // default 20.0% (non-overridable FAIL > 35.0%)
  minIncludedLpPct?: number; // default 60.0% (non-overridable FAIL < 35.0%)
}

export interface SubLineAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SubLineMetrics;
  checks: SubLineAuditCheck[];
  lpRows: SubLineLpRow[];
  warnings: string[];
}

export interface SubLineAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: SubLineAuditOptions;
}

type FieldKey =
  | "totalFundCommitments"
  | "cumulativeCalledCapital"
  | "uncalledCapitalCommitments"
  | "calledCapitalPct"
  | "includedLpUncalled"
  | "designatedLpUncalled"
  | "excludedLpUncalled"
  | "includedLpSharePct"
  | "excludedLpSharePct"
  | "includedAdvanceRatePct"
  | "designatedAdvanceRatePct"
  | "includedBorrowingBase"
  | "designatedBorrowingBase"
  | "grossBorrowingBase"
  | "concentrationHaircut"
  | "excusedDefaultingHaircut"
  | "netBorrowingBase"
  | "effectiveAdvanceRatePct"
  | "facilityCommitmentSize"
  | "drawnSubLineBalance"
  | "outstandingLettersOfCredit"
  | "totalFacilityUsage"
  | "availableBorrowingCapacity"
  | "borrowingBaseCoverageX"
  | "unfundedCoverageX"
  | "maxSingleLpSharePct"
  | "defaultingLpSharePct"
  | "eligiblePortfolioNav"
  | "navFacilityDebt"
  | "navLtvPct"
  | "navAssetCoverageX"
  | "eligiblePortfolioCount"
  | "topPortfolioAssetSharePct"
  | "navInterestCoverageX";

interface ExtractedField {
  value: number;
  ref: SubLineCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "calledCapitalPct",
  "includedLpSharePct",
  "excludedLpSharePct",
  "includedAdvanceRatePct",
  "designatedAdvanceRatePct",
  "effectiveAdvanceRatePct",
  "maxSingleLpSharePct",
  "defaultingLpSharePct",
  "navLtvPct",
  "topPortfolioAssetSharePct",
]);

const MULT_FIELDS = new Set<FieldKey>([
  "borrowingBaseCoverageX",
  "unfundedCoverageX",
  "navAssetCoverageX",
  "navInterestCoverageX",
]);

const COUNT_FIELDS = new Set<FieldKey>(["eligiblePortfolioCount"]);

const NON_MONEY_FIELDS = new Set<FieldKey>([...PCT_FIELDS, ...MULT_FIELDS, ...COUNT_FIELDS]);

// RT151-04: Require true Fund-Finance-specific anchors (never bare generic Gross/Net Borrowing Base from ABL/RBL revolvers!)
const DISTINCTIVE_SUBLINE_ANCHORS = new Set<FieldKey>([
  "uncalledCapitalCommitments",
  "includedLpUncalled",
  "designatedLpUncalled",
  "includedBorrowingBase",
  "designatedBorrowingBase",
  "drawnSubLineBalance",
  "navFacilityDebt",
  "eligiblePortfolioNav",
  "navLtvPct",
]);

const CORE_SUBLINE_ANCHORS = new Set<FieldKey>([
  "totalFundCommitments",
  "cumulativeCalledCapital",
  "uncalledCapitalCommitments",
  "includedLpUncalled",
  "designatedLpUncalled",
  "excludedLpUncalled",
  "grossBorrowingBase",
  "netBorrowingBase",
  "facilityCommitmentSize",
  "drawnSubLineBalance",
  "availableBorrowingCapacity",
  "borrowingBaseCoverageX",
  "eligiblePortfolioNav",
  "navFacilityDebt",
  "navLtvPct",
  "navAssetCoverageX",
]);

const EXPLICIT_SUBLINE_SHEET_RE =
  /(?:^|[_\s\-/])(?:sub[\s_-]*line|subscription[\s_-]*(?:line|credit|facility)|fund[\s_-]*fin(?:ance)?|capital[\s_-]*call[\s_-]*(?:line|facility)|nav[\s_-]*(?:facility|lending|loan|credit)|lp[\s_-]*borrowing[\s_-]*base|fund[\s_-]*bbc|subline[\s_-]*bbc)(?:$|[_\s\-/])/i;

// RT151-04: Reject unrelated corporate, ABL/RBL, Venture Debt, FoF, Trade Finance, Aircraft EETC, PPP/P3, SaaS, Insurance, Basel, Pension workbooks unless hard Fund Finance anchors exist!
const NON_SUBLINE_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr\b|income[\s_-]*statement|p&l|profit[\s_-]*and[\s_-]*loss|eetc|aircraft|railcar|aviation|ppp[\s_-]*concession|availability[\s_-]*payment|unitary[\s_-]*charge|trade[\s_-]*finance|factoring|forfaiting|abl|asset[\s_-]*based|rbl|reserve[\s_-]*based|oil[\s_-]*&?[\s_-]*gas|venture[\s_-]*debt|corporate[\s_-]*revolver|fof|fund[\s_-]*of[\s_-]*funds|inventory[\s_-]*nolv|eligible[\s_-]*inventory|accounts[\s_-]*receivable[\s_-]*aging|basel|cet1|solvency|asc[\s_-]*715|pbo\b|reit\b|cmbs|rmbs)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD",
  "US$": "USD",
  USD: "USD",
  "€": "EUR",
  EUR: "EUR",
  "£": "GBP",
  GBP: "GBP",
  "¥": "JPY",
  JPY: "JPY",
  CHF: "CHF",
  "C$": "CAD",
  CAD: "CAD",
  "A$": "AUD",
  AUD: "AUD",
  "NZ$": "NZD",
  NZD: "NZD",
  "S$": "SGD",
  SGD: "SGD",
  "HK$": "HKD",
  HKD: "HKD",
  "₹": "INR",
  INR: "INR",
  "₩": "KRW",
  KRW: "KRW",
  CNY: "CNY",
  SEK: "SEK",
  NOK: "NOK",
  DKK: "DKK",
  ZAR: "ZAR",
  "R$": "BRL",
  BRL: "BRL",
  "MX$": "MXN",
  MXN: "MXN",
  "NT$": "TWD",
  TWD: "TWD",
  PLN: "PLN",
  AED: "AED",
  SAR: "SAR",
};

const ROW_SCALE_EXACT_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*\)/i;
const ROW_SCALE_BILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:b|bn|billions?)\s*\)|\b(?:in\s+)?billions?\b|[$€£¥]\s*B\b/i;
const ROW_SCALE_MILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:m|mm|mn|millions?)\s*\)|\b(?:in\s+)?millions?\b|[$€£¥]\s*(?:M|MM|MN)\b/i;
const ROW_SCALE_THOUSAND_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:k|thousands?|\'000|000s?)\s*\)|\b(?:in\s+)?thousands?\b|[$€£¥]\s*K\b/i;

function detectRowScaleMultiplier(label: string, fallbackBanner: number): number {
  if (ROW_SCALE_BILLION_RE.test(label)) return 1_000_000_000;
  if (ROW_SCALE_MILLION_RE.test(label)) return 1_000_000;
  if (ROW_SCALE_THOUSAND_RE.test(label)) return 1_000;
  if (ROW_SCALE_EXACT_RE.test(label)) return 1;
  return fallbackBanner;
}

// RT151-16: Align currency detection with ALL 23 CLI-supported ISO-4217 currencies!
function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const codeM = text.match(/\b(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (codeM) return codeM[1]!.toUpperCase();
  if (/US\$/.test(text)) return "USD";
  if (/NZ\$/.test(text)) return "NZD";
  if (/HK\$/.test(text)) return "HKD";
  if (/MX\$/.test(text)) return "MXN";
  if (/NT\$/.test(text)) return "TWD";
  if (/C\$/.test(text)) return "CAD";
  if (/A\$/.test(text)) return "AUD";
  if (/S\$/.test(text)) return "SGD";
  if (/R\$/.test(text)) return "BRL";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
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
  if (/₹/.test(nf)) return "INR";
  if (/₩/.test(nf)) return "KRW";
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
  isDays: boolean;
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
      isDays: false,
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
        isDays: false,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    if (/^(?:n\/a|na|tbd|none|nil|nm|n\.m\.)$/i.test(trimmed)) return null;
    const isBps = /\bbps\s*$/i.test(trimmed);
    const isMult = /\bx\s*$/i.test(trimmed) || /\d\s*x\s*$/i.test(trimmed);
    const isYrs = /\b(?:yrs?|years?)\s*$/i.test(trimmed);
    const isDays = /\b(?:days?)\s*$/i.test(trimmed);
    const hasCurr = /[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|\b(?:USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/.test(trimmed);
    const stripped = trimmed.replace(/\s*(?:x|yrs?|years?|days?|bps)\s*$/i, "").trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return null;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      isPercent: p.isPercent,
      isBps,
      isMultiple: isMult,
      isYears: isYrs,
      isDays: isDays,
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol: hasCurr,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatSubLineMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : "$";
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

// RT151-02: Punctuation-safe FIELD_RULES — NO trailing \b after ) or %, and % matched outside \b...\b in anti!
const MONETARY_ANTI = /[$€£¥₹₩]|\b(?:usd|eur|gbp|jpy|cad|aud|chf|millions?|thousands?|billions?)\b/i;
const PCT_ANTI = /%|\b(?:pct|percent(?:age)?)\b/i;

const FIELD_RULES: FieldRule[] = [
  // 1. Capital Commitments & Uncalled Bridge
  {
    key: "totalFundCommitments",
    score: 12,
    re: /\b(?:total\s+(?:fund|lp|investor|capital)\s+commitments?|aggregate\s+(?:lp|fund|capital)\s+commitments?)\b/i,
    anti: /%|\b(?:uncalled|unfunded|remaining|called|facility|sub[\s-]*line|credit|included|designated|excluded|pct|percent)\b/i,
  },
  {
    key: "cumulativeCalledCapital",
    score: 12,
    re: /\b(?:cumulative\s+called\s+capital|total\s+called\s+capital|paid[\s-]*in\s+capital|drawn\s+lp\s+capital|capital\s+called\s+to\s+date|called\s+capital)\b/i,
    anti: /%|\b(?:uncalled|unfunded|pct|percent|rate|ratio)\b/i,
  },
  {
    key: "calledCapitalPct",
    score: 13,
    re: /\b(?:called\s+capital\s*(?:\(%\)|%|\bpct\b|\bratio\b|\brate\b)|percent(?:age)?\s+called|paid[\s-]*in\s*(?:\(%\)|%|\bpct\b|\bratio\b))/i,
    anti: new RegExp(`\\b(?:uncalled|unfunded|cumulative)\\b|${MONETARY_ANTI.source}`, "i"),
  },
  {
    key: "uncalledCapitalCommitments",
    score: 13,
    re: /\b(?:total\s+)?(?:uncalled|unfunded)\s+(?:lp\s+|investor\s+)?(?:capital\s+)?commitments?\b/i,
    anti: /%|\b(?:included|designated|excluded|coverage|ratio|pct|percent|share|haircut|overcall)\b/i,
  },
  {
    key: "includedLpUncalled",
    score: 13,
    re: /\b(?:included\s+(?:lp|investor)s?\s+(?:uncalled|unfunded)(?:\s+(?:capital|commitments?))?|uncalled\s+[-–—:]?\s*included\s+(?:lp|investor)s?)\b/i,
    anti: /%|\b(?:borrowing\s+base|advance\s+rate|pct|percent|share)\b/i,
  },
  {
    key: "designatedLpUncalled",
    score: 13,
    re: /\b(?:designated\s+(?:lp|investor)s?\s+(?:uncalled|unfunded)(?:\s+(?:capital|commitments?))?|uncalled\s+[-–—:]?\s*designated\s+(?:lp|investor)s?)\b/i,
    anti: /%|\b(?:borrowing\s+base|advance\s+rate|pct|percent|share)\b/i,
  },
  {
    key: "excludedLpUncalled",
    score: 13,
    re: /\b(?:excluded\s+(?:lp|investor)s?\s+(?:uncalled|unfunded)(?:\s+(?:capital|commitments?))?|uncalled\s+[-–—:]?\s*excluded\s+(?:lp|investor)s?)\b/i,
    anti: /%|\b(?:borrowing\s+base|advance\s+rate|pct|percent|share)\b/i,
  },
  {
    key: "includedLpSharePct",
    score: 12,
    re: /\b(?:included\s+(?:lp|investor)s?\s+(?:share|mix|weight|concentration)(?:\s*\(%\))?|included\s+(?:lp|investor)s?\s*(?:\(%\)|%))(?=$|[\s:,;/–-])/i,
    anti: /\b(?:advance\s+rate|borrowing\s+base)\b/i,
  },
  {
    key: "excludedLpSharePct",
    score: 12,
    re: /\b(?:excluded\s+(?:lp|investor)s?\s+(?:share|mix|weight|concentration)(?:\s*\(%\))?|excluded\s+(?:lp|investor)s?\s*(?:\(%\)|%))(?=$|[\s:,;/–-])/i,
    anti: /\b(?:advance\s+rate|borrowing\s+base)\b/i,
  },

  // 2. Borrowing Base Cascade & Concentration
  {
    key: "includedAdvanceRatePct",
    score: 13,
    re: /\bincluded\s+(?:lp|investor)s?\s+advance\s+rate(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "designatedAdvanceRatePct",
    score: 13,
    re: /\bdesignated\s+(?:lp|investor)s?\s+advance\s+rate(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "includedBorrowingBase",
    score: 13,
    re: /\bincluded\s+(?:lp|investor)s?\s+borrowing\s+base(?:\s+contribution)?\b/i,
    anti: /%|\b(?:advance\s+rate|pct|percent)\b/i,
  },
  {
    key: "designatedBorrowingBase",
    score: 13,
    re: /\bdesignated\s+(?:lp|investor)s?\s+borrowing\s+base(?:\s+contribution)?\b/i,
    anti: /%|\b(?:advance\s+rate|pct|percent)\b/i,
  },
  {
    key: "grossBorrowingBase",
    score: 13,
    re: /\b(?:gross\s+borrowing\s+base|total\s+gross\s+borrowing\s+base|borrowing\s+base\s+before\s+haircuts?)\b/i,
    anti: /%|\b(?:net|coverage|ratio|pct|percent)\b/i,
  },
  {
    key: "concentrationHaircut",
    score: 12,
    re: /\b(?:concentration\s+(?:excess\s+)?(?:haircut|deduction|cap\s+adjustment)|excess\s+concentration\s+(?:haircut|amount))\b/i,
    anti: /%|\b(?:pct|percent|limit|cap\s*\()\b/i,
  },
  {
    key: "excusedDefaultingHaircut",
    score: 12,
    re: /\b(?:excused\s*(?:\/|&|and)?\s*defaulting\s+(?:lp|investor)?\s*(?:haircut|deduction|exclusion)|defaulting\s+(?:lp|investor)\s+(?:haircut|deduction))\b/i,
    anti: /%|\b(?:pct|percent|rate|share)\b/i,
  },
  {
    key: "netBorrowingBase",
    score: 14,
    re: /\b(?:net\s+(?:eligible\s+)?borrowing\s+base|available\s+borrowing\s+base|adjusted\s+borrowing\s+base)\b/i,
    anti: /%|\b(?:gross|coverage|ratio|pct|percent|advance\s+rate)\b/i,
  },
  {
    key: "effectiveAdvanceRatePct",
    score: 12,
    re: /\b(?:effective\s+(?:blended\s+)?advance\s+rate|blended\s+borrowing\s+base\s+advance\s+rate|weighted\s+average\s+advance\s+rate)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "facilityCommitmentSize",
    score: 12,
    re: /\b(?:(?:sub[\s-]*line|subscription)\s+(?:credit\s+)?facility\s+(?:size|commitment|limit)|aggregate\s+facility\s+commitment|maximum\s+facility\s+commitment)\b/i,
    anti: /%|\b(?:drawn|outstanding|available|unused|headroom|pct|percent|nav)\b/i,
  },
  {
    key: "drawnSubLineBalance",
    score: 13,
    re: /\b(?:drawn\s+(?:sub[\s-]*line|subscription\s+line|credit\s+facility)\s+(?:balance|principal|debt|loans?)|sub[\s-]*line\s+(?:drawn|loans?\s+outstanding|principal\s+outstanding))\b/i,
    anti: /%|\b(?:available|unused|capacity|headroom|letter\s+of\s+credit|lc\b|pct|percent)\b/i,
  },
  {
    key: "outstandingLettersOfCredit",
    score: 12,
    re: /\b(?:outstanding\s+(?:letters?\s+of\s+credit|lcs?)|letters?\s+of\s+credit\s+outstanding|issued\s+lcs?)\b/i,
    anti: /%|\b(?:pct|percent|fee|sublimit)\b/i,
  },
  {
    key: "totalFacilityUsage",
    score: 12,
    re: /\b(?:total\s+(?:sub[\s-]*line\s+)?facility\s+(?:usage|outstandings?|utilization)|total\s+drawn\s+&\s+lcs?)\b/i,
    anti: /%|\b(?:pct|percent|available|capacity|headroom)\b/i,
  },
  {
    key: "availableBorrowingCapacity",
    score: 13,
    re: /\b(?:available\s+(?:borrowing\s+)?(?:capacity|availability|headroom)|unused\s+(?:sub[\s-]*line\s+)?(?:availability|capacity)|excess\s+borrowing\s+availability)\b/i,
    anti: /%|\b(?:pct|percent|ratio)\b/i,
  },
  {
    key: "borrowingBaseCoverageX",
    score: 13,
    re: /\b(?:borrowing\s+base\s+coverage(?:\s+ratio)?|bb\s+coverage(?:\s+ratio)?)(?:\s*\(x\))?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger|floor)\b/i,
  },
  {
    key: "unfundedCoverageX",
    score: 12,
    re: /\b(?:overcall|unfunded|uncalled)\s+(?:capital\s+)?coverage(?:\s+ratio)?(?:\s*\(x\))?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger|floor)\b/i,
  },
  {
    key: "maxSingleLpSharePct",
    score: 12,
    re: /\b(?:(?:max|maximum|largest|top[\s-]*1)\s+single[\s-]*(?:lp|investor)\s+(?:concentration|share|exposure)|single[\s-]*(?:lp|investor)\s+concentration)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:cap|limit|covenant|haircut|excess\s+amount)\b/i,
  },
  {
    key: "defaultingLpSharePct",
    score: 12,
    re: /\b(?:defaulting\s+(?:lp|investor)s?\s+(?:rate|share|percentage|pct)(?:\s*\(%\)|\s*%)?|defaulting\s+(?:lp|investor)s?\s*(?:\(%\)|%))(?=$|[\s:,;/–-])/i,
    anti: /\b(?:haircut|amount|balance)\b/i,
  },

  // 3. NAV Lending Facility Covenants
  {
    key: "eligiblePortfolioNav",
    score: 13,
    re: /\b(?:eligible\s+portfolio\s+nav|total\s+eligible\s+nav|fund\s+portfolio\s+nav|borrowing\s+base\s+nav)\b/i,
    anti: /%|\b(?:ltv|loan[\s-]*to[\s-]*value|debt|facility|coverage|pct|percent)\b/i,
  },
  {
    key: "navFacilityDebt",
    score: 13,
    re: /\b(?:nav\s+(?:credit\s+)?facility\s+(?:debt|principal|balance|drawn|outstanding)|drawn\s+nav\s+(?:loan|facility))\b/i,
    anti: /%|\b(?:ltv|loan[\s-]*to[\s-]*value|coverage|pct|percent|commitment\s+size)\b/i,
  },
  {
    key: "navLtvPct",
    score: 13,
    re: /\bnav\s+(?:facility\s+)?(?:ltv|loan[\s-]*to[\s-]*value)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|covenant|trigger|limit|sweep)\b/i,
  },
  {
    key: "navAssetCoverageX",
    score: 12,
    re: /\b(?:nav\s+asset\s+coverage(?:\s+ratio)?|portfolio\s+nav\s+coverage)(?:\s*\(x\))?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger|floor)\b/i,
  },
  {
    key: "eligiblePortfolioCount",
    score: 12,
    re: /\b(?:(?:eligible\s+)?portfolio\s+compan(?:y|ies)\s+count|number\s+of\s+eligible\s+(?:portfolio\s+)?(?:companies|investments|assets))\b/i,
    anti: /%|\b(?:min|minimum|covenant|pct|percent)\b/i,
  },
  {
    key: "topPortfolioAssetSharePct",
    score: 12,
    re: /\b(?:top[\s-]*1|largest|single)\s+(?:portfolio\s+)?(?:company|asset|investment)\s+(?:concentration|share|weight)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:cap|limit|covenant|max\s+allowed)\b/i,
  },
  {
    key: "navInterestCoverageX",
    score: 12,
    re: /\bnav\s+(?:cash\s+)?(?:interest|distributions?)\s+coverage(?:\s+ratio)?(?:\s*\(x\))?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger|floor)\b/i,
  },
];

void PCT_ANTI;

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

// RT151-06: Skip tier subtotals cleanly ("Included LPs Subtotal", "Designated LPs Total", "Total Included LPs") & NEVER stop prematurely on LP names like "Total Retirement Plan"!
const ROSTER_SUBTOTAL_SKIP_RE =
  /(?:\bsub[\s-]*totals?\b|^(?:included|designated|excluded|tier)\b.*\btotals?\b|^total\s+(?:included|designated|excluded)\b)/i;
const ROSTER_TOTAL_STOP_RE =
  /^(?:grand\s+total|totals?|total\s+(?:lps?|investors?|commitments?|borrowing\s+base(?:\s+roster)?|lp\s+borrowing\s+base(?:\s+roster)?|roster|fund|portfolio)|all\s+investors|aggregate\s+total)(?:\s*[:\-–—]|\s*\(.*\))?$/i;

function parseCreditTier(raw: string): "INCLUDED" | "DESIGNATED" | "EXCLUDED" | undefined {
  const t = normalizeLabel(raw);
  if (!t) return undefined;
  if (/\bincluded\b/i.test(t)) return "INCLUDED";
  if (/\bdesignated\b/i.test(t)) return "DESIGNATED";
  if (/\b(?:excluded|ineligible|non[\s-]*included|defaulting)\b/i.test(t)) return "EXCLUDED";
  return undefined;
}

interface RosterFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  totalCommitment?: ExtractedField;
  uncalledCommitment?: ExtractedField;
  borrowingBaseContrib?: ExtractedField;
}

function parseSheetFieldsAndRoster(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  lpRows: SubLineLpRow[],
  footings: RosterFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2 && getParsedCellVal(cell)) rowHasNumericCol2Plus.add(cell.row);
  }
  if (maxRow === 0 || maxCol === 0) return;

  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseRosterHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      lp?: number;
      tier?: number;
      comm?: number;
      uncalled?: number;
      adv?: number;
      bb?: number;
      share?: number;
      status?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      if (cur.lp !== undefined && (cur.uncalled !== undefined || cur.bb !== undefined) && (cur.tier !== undefined || cur.adv !== undefined || cur.comm !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.lp !== undefined || cur.uncalled !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isLpHdr = /\b(?:lp\s+name|lp\s+investor|investor\s+name|limited\s+partner|investor)\b/i.test(h) && !/\b(?:tier|class|status|type|share|%|pct)\b/i.test(h);
      if (isLpHdr && cur.lp !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.lp === undefined && cur.uncalled === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.lp === undefined && isLpHdr) cur.lp = c;
      else if (cur.tier === undefined && /\b(?:credit\s+tier|investor\s+tier|lp\s+tier|tier|classification|eligibility)\b/i.test(h)) cur.tier = c;
      else if (cur.comm === undefined && /\b(?:total\s+commitment|commitment|lp\s+commitment)\b/i.test(h) && !/\b(?:uncalled|unfunded|%|pct|share)\b/i.test(h)) cur.comm = c;
      else if (cur.uncalled === undefined && /\b(?:uncalled|unfunded)\b/i.test(h) && !/\b(?:%|pct|share|ratio|coverage)\b/i.test(h)) cur.uncalled = c;
      else if (cur.adv === undefined && /\b(?:advance\s+rate|adv\.?\s*rate)\b/i.test(h)) cur.adv = c;
      else if (cur.bb === undefined && /\b(?:borrowing\s+base|bb\s+contrib|eligible\s+bb)\b/i.test(h) && !/\b(?:%|pct|coverage|ratio)\b/i.test(h)) cur.bb = c;
      else if (cur.share === undefined && /\b(?:share|weight|concentration|%\s*of\s*uncalled)\b/i.test(h)) cur.share = c;
      else if (cur.status === undefined && /\b(?:status|standing|default\s+status)\b/i.test(h)) cur.status = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseRosterHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let bannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      if (rowHasNumericCol2Plus.has(cell.row)) continue;
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const s = Math.max(Number(detectScaleBanner(txt)) || 1, detectRowScaleMultiplier(txt, 1));
        if (s > bannerScale) bannerScale = s;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseRosterHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.lp === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = lpRows.length;
        const curTableIdx = tableCounter.next;
        const hdrScale = (col?: number) => {
          if (col === undefined) return bannerScale;
          const htxt = getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`));
          return detectRowScaleMultiplier(htxt, bannerScale);
        };
        const commScale = hdrScale(cand.comm);
        const uncalledScale = hdrScale(cand.uncalled);
        const bbScale = hdrScale(cand.bb);
        const advHdrHasPct = cand.adv !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.adv)}${rScan}`)));
        const shareHdrHasPct = cand.share !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.share)}${rScan}`)));

        let totComm: ExtractedField | undefined;
        let totUncalled: ExtractedField | undefined;
        let totBb: ExtractedField | undefined;
        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const overlapHdr = parseRosterHeaderBlocks(rr).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (overlapHdr) {
            rr--;
            break;
          }
          const rawLp = getCellText(sheet.cells.get(`${colIndexToLetter(cand.lp)}${rr}`));
          if (!rawLp) {
            let anyInBlock = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyInBlock = true; break; }
            }
            if (!anyInBlock) break;
            continue;
          }
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          if (ROSTER_SUBTOTAL_SKIP_RE.test(rawLp)) continue;

          const readMoney = (col: number | undefined, colScale: number): { val: number; ref: SubLineCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple || p.isYears || p.isDays) return undefined;
            // RT151-16: Avoid double-scaling full exact currency magnitudes (e.g. "$50,000,000" under a ($K) header)!
            const looksExactFull = colScale === 1_000 && p.hasCurrencySymbol && Math.abs(p.value) >= 1_000_000;
            const sc = p.hasExplicitScale || looksExactFull ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawLp, sourceKind: "xlsx" } };
          };
          const readPct = (col: number | undefined, hdrHasPct: boolean): number | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isMultiple || p.isYears || p.isDays) return undefined;
            if (p.isBps) return p.value / 100;
            if (p.isPercent) return p.value;
            if (isPercentFormat(cell?.numFmt)) return p.value * 100;
            if (!hdrHasPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };

          if (ROSTER_TOTAL_STOP_RE.test(rawLp)) {
            const cM = readMoney(cand.comm, commScale);
            const uM = readMoney(cand.uncalled, uncalledScale);
            const bM = readMoney(cand.bb, bbScale);
            if (cM) totComm = { value: cM.val, ref: cM.ref, score: 10 };
            if (uM) totUncalled = { value: uM.val, ref: uM.ref, score: 10 };
            if (bM) totBb = { value: bM.val, ref: bM.ref, score: 10 };
            break;
          }

          const cM = readMoney(cand.comm, commScale);
          const uM = readMoney(cand.uncalled, uncalledScale);
          const bM = readMoney(cand.bb, bbScale);
          const adv = readPct(cand.adv, advHdrHasPct);
          const share = readPct(cand.share, shareHdrHasPct);
          const tier = cand.tier !== undefined ? parseCreditTier(getCellText(sheet.cells.get(`${colIndexToLetter(cand.tier)}${rr}`))) : undefined;
          const statusTxt = cand.status !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.status)}${rr}`))) : undefined;

          if (cM || uM || bM) {
            lpRows.push({
              lpName: normalizeLabel(rawLp),
              row: rr,
              tableIdx: curTableIdx,
              creditTier: tier,
              totalCommitment: cM?.val,
              uncalledCommitment: uM?.val,
              advanceRatePct: adv,
              borrowingBaseContrib: bM?.val,
              uncalledSharePct: share,
              status: statusTxt || undefined,
              refs: {
                totalCommitment: cM?.ref,
                uncalledCommitment: uM?.ref,
                borrowingBaseContrib: bM?.ref,
              },
            });
          }
        }
        if (lpRows.length > start) {
          tableCounter.next++;
          if (totComm || totUncalled || totBb) {
            footings.push({
              sheet: sheet.name,
              tableIdx: curTableIdx,
              start,
              end: lpRows.length,
              totalCommitment: totComm,
              uncalledCommitment: totUncalled,
              borrowingBaseContrib: totBb,
            });
          }
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  // RT151-16: Extend bestCol header scan window to row 12 for sheets with tall title blocks!
  let bestCol: number | undefined;
  let bestColScore = -Infinity;
  const projectedCols = new Set<number>();
  const varianceCols = new Set<number>();
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    for (let c = 2; c <= maxCol; c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const h = normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`)));
      if (!h) continue;
      if (/\b(?:variance|delta|diff(?:erence)?|chg|change|bps\s+chg|covenant|limit|threshold|trigger|floor|cap|notes?)\b/i.test(h)) {
        varianceCols.add(c);
        continue;
      }
      if (/\b(?:projected|forecast|budget|plan|target|pro\s+forma|stress|downside|prior)\b/i.test(h)) {
        projectedCols.add(c);
        continue;
      }
      let score = 0;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) score += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|as\s+of|latest|closing|bbc|q[1-4]|fy)\b/i.test(h)) score += 500;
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
      // RT151-09: Treat zero-dash ("-", "—") in selected Reported/Actual column as literal 0 (NEVER skip rightward into Covenant Limit/Prior Year columns!)
      const nf = cell?.numFmt ?? "";
      const nfHasMult = /"[^"]*x[^"]*"/i.test(nf);
      const nfHasYrs = /"[^"]*(?:yrs?|years?)[^"]*"/i.test(nf);
      const nfHasDays = /"[^"]*(?:days?)[^"]*"/i.test(nf);
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isCnt = COUNT_FIELDS.has(matched.key);
      const isNonMoney = NON_MONEY_FIELDS.has(matched.key);

      if (!isNonMoney) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isDays || nfHasMult || nfHasYrs || nfHasDays) continue;
      }
      if (isPct) {
        if (p.isMultiple || p.isYears || p.isDays || nfHasMult || nfHasYrs || nfHasDays) continue;
        if (!p.isPercent && !p.isBps && !isPercentFormat(nf)) {
          if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
        }
      }
      if (isMult) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isYears || p.isDays || nfHasYrs || nfHasDays) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
      }
      if (isCnt) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isDays || nfHasMult || nfHasYrs || nfHasDays) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
      }

      let finalVal: number;
      if (p.isZeroDash) {
        if (isMult) break; // Zero-dash on a ratio (e.g. 0x coverage when debt = 0) means N/A — stop without leaking into rightward columns!
        finalVal = 0;
      } else if (isPct) {
        // RT151-09 + RT151-16: Convert bps -> % (/100); avoid inflating small percentage-point rates like Defaulting LP Rate = 0.5 into 50%!
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt) || matched.key === "defaultingLpSharePct";
        if (p.isBps) finalVal = p.value / 100;
        else if (p.isPercent) finalVal = p.value;
        else if (isPercentFormat(nf)) finalVal = p.value * 100;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isMult || isCnt) {
        finalVal = p.value;
      } else {
        const rowScale = detectRowScaleMultiplier(labelTxt, bannerScale);
        const looksExactFull = rowScale === 1_000 && p.hasCurrencySymbol && Math.abs(p.value) >= 1_000_000;
        const scale = p.hasExplicitScale || looksExactFull ? 1 : rowScale;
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

function pdfCellScaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], tableScale: number, rowLabel: string): number {
  const base = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return base;
  if (cell.appliedScale > 1n) return base * Number(cell.appliedScale);
  return base * detectRowScaleMultiplier(rowLabel, tableScale);
}

function pdfCellUnscaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfSubLine(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  lpRows: SubLineLpRow[],
  footings: RosterFooting[],
  tableCounter: { next: number },
  warnings: string[],
): void {
  const classifyRosterHeader = (h: string): "comm" | "unc" | "adv" | "bb" | "share" | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:advance\s+rate|adv\.?\s*rate)\b/i.test(n)) return "adv";
    if (/\b(?:borrowing\s+base|bb\s+contrib|eligible\s+bb)\b/i.test(n) && !/(?:%|\bpct\b|\bcoverage\b|\bratio\b)/i.test(n)) return "bb";
    if (/\b(?:uncalled|unfunded)\b/i.test(n) && !/(?:%|\bpct\b|\bshare\b|\bratio\b|\bcoverage\b)/i.test(n)) return "unc";
    if (/\b(?:total\s+commitment|commitment|lp\s+commitment)\b/i.test(n) && !/(?:uncalled|unfunded|%|\bpct\b|\bshare\b)/i.test(n)) return "comm";
    if (/\b(?:share|weight|concentration)\b|%\s*of\s*uncalled/i.test(n)) return "share";
    return null;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasLpHdr = hdrs.length > 0 && /\b(?:lp\s+name|lp\s+investor|investor\s+name|limited\s+partner|investor)\b/i.test(hdrs[0]!);
    const hasTextTierOrStatusHdr = hdrs.some((h) => /\b(?:credit\s+tier|investor\s+tier|lp\s+tier|tier|status|standing|eligibility)\b/i.test(h));
    const hasUncOrBbHdr = hdrs.some((h) => {
      const k = classifyRosterHeader(h);
      return k === "unc" || k === "bb";
    });
    if (hasLpHdr && hasUncOrBbHdr) {
      if (hasTextTierOrStatusHdr) {
        warnings.push(
          `PDF table ${tbl.id} (p.${tbl.page}) contains text Credit Tier / Status columns that PDF numeric extraction does not capture; verify Excluded/Defaulting LP zero-contribution rules against the source XLSX.`,
        );
      }
      // RT151-01: Match PDF roster cells by normalized cell.colHeader (NEVER positional i - off across non-numeric text headers!) and fix ref template to `${tbl.id}:R${row.rowIndex}`!
      const numericRoles: Array<{ role: "comm" | "unc" | "adv" | "bb" | "share"; hdrHasPct: boolean }> = [];
      for (let i = 1; i < hdrs.length; i++) {
        const r = classifyRosterHeader(hdrs[i]!);
        if (r) numericRoles.push({ role: r, hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
      }
      const start = lpRows.length;
      const curTableIdx = tableCounter.next;
      let totComm: ExtractedField | undefined;
      let totUnc: ExtractedField | undefined;
      let totBb: ExtractedField | undefined;
      for (const row of tbl.rows) {
        const lbl = normalizeLabel(row.label);
        if (!lbl || ROSTER_SUBTOTAL_SKIP_RE.test(lbl)) continue;
        type PdfCellT = PdfExtractionResult["tables"][number]["rows"][number]["cells"][number];
        let cC: PdfCellT | undefined;
        let uC: PdfCellT | undefined;
        let aC: PdfCellT | undefined;
        let bC: PdfCellT | undefined;
        let sC: PdfCellT | undefined;
        let advHdrHasPct = false;
        let shareHdrHasPct = false;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const byHdr = classifyRosterHeader(cell.colHeader ?? "");
          const role = byHdr ?? numericRoles[ci]?.role ?? null;
          const hPct = byHdr ? /%|\bpct\b|\bpercent/i.test(cell.colHeader ?? "") : (numericRoles[ci]?.hdrHasPct ?? false);
          if (role === "comm" && !cC) cC = cell;
          else if (role === "unc" && !uC) uC = cell;
          else if (role === "adv" && !aC) { aC = cell; advHdrHasPct = hPct; }
          else if (role === "bb" && !bC) bC = cell;
          else if (role === "share" && !sC) { sC = cell; shareHdrHasPct = hPct; }
        }
        const pdfAddr = `${tbl.id}:R${row.rowIndex}`;
        if (ROSTER_TOTAL_STOP_RE.test(lbl)) {
          if (cC && !cC.parsed.isPercent) totComm = { value: pdfCellScaledValue(cC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (uC && !uC.parsed.isPercent) totUnc = { value: pdfCellScaledValue(uC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (bC && !bC.parsed.isPercent) totBb = { value: pdfCellScaledValue(bC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const readPdfPct = (cell: PdfCellT | undefined, hdrPct: boolean): number | undefined => {
          if (!cell || cell.parsed.isZeroDash) return undefined;
          const raw = cell.rawText.trim();
          if (/\b(?:yrs?|years?|days?)\s*$/i.test(raw) || /\bx\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw)) return undefined;
          if (!cell.parsed.isPercent && (detectCurrencyFromText(raw) || (cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n))) return undefined;
          const u = pdfCellUnscaledValue(cell);
          if (/\bbps\s*$/i.test(raw)) return u / 100;
          if (cell.parsed.isPercent) return u;
          if (!hdrPct && u !== 0 && Math.abs(u) <= 1.0) return u * 100;
          return u;
        };
        const comm = cC && !cC.parsed.isPercent && !/\bbps\s*$/i.test(cC.rawText) ? pdfCellScaledValue(cC, bannerScale, lbl) : undefined;
        const unc = uC && !uC.parsed.isPercent && !/\bbps\s*$/i.test(uC.rawText) ? pdfCellScaledValue(uC, bannerScale, lbl) : undefined;
        const bb = bC && !bC.parsed.isPercent && !/\bbps\s*$/i.test(bC.rawText) ? pdfCellScaledValue(bC, bannerScale, lbl) : undefined;
        const adv = readPdfPct(aC, advHdrHasPct);
        const share = readPdfPct(sC, shareHdrHasPct);
        if (comm !== undefined || unc !== undefined || bb !== undefined) {
          lpRows.push({
            lpName: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            totalCommitment: comm,
            uncalledCommitment: unc,
            advanceRatePct: adv,
            borrowingBaseContrib: bb,
            uncalledSharePct: share,
            refs: {
              totalCommitment: comm !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              uncalledCommitment: unc !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              borrowingBaseContrib: bb !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (lpRows.length > start) {
        tableCounter.next++;
        if (totComm || totUnc || totBb) {
          footings.push({
            sheet: `PDF p.${tbl.page}`,
            tableIdx: curTableIdx,
            start,
            end: lpRows.length,
            totalCommitment: totComm,
            uncalledCommitment: totUnc,
            borrowingBaseContrib: totBb,
          });
        }
      }
      continue;
    }

    // Key-value PDF table with Actual-over-Projected column selection (bestPdfCol = -1!)
    let bestPdfCol = -1;
    let bestPdfScore = -Infinity;
    for (let i = 1; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      const ci = i - 1;
      let sc = 0;
      if (/\b(?:variance|delta|diff|covenant|limit|threshold|cap)\b/i.test(h)) sc -= 10000;
      if (/\b(?:projected|forecast|budget|plan|target|prior)\b/i.test(h)) sc -= 5000;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) sc += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|as\s+of|latest|bbc)\b/i.test(h)) sc += 500;
      if (sc > bestPdfScore) {
        bestPdfScore = sc;
        bestPdfCol = ci;
      }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = cell.rawText.trim();
      const isBps = /\bbps\s*$/i.test(raw);
      const isYrs = /\b(?:yrs?|years?)\s*$/i.test(raw);
      const isDays = /\b(?:days?)\s*$/i.test(raw);
      const isMult = /\bx\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw);
      const hasCurr = Boolean(detectCurrencyFromText(raw));
      const hasSuffixScale = cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n;
      const isPct = PCT_FIELDS.has(matched.key);
      const isM = MULT_FIELDS.has(matched.key);
      const isC = COUNT_FIELDS.has(matched.key);
      if (cell.parsed.isZeroDash) {
        if (isM) continue;
      } else {
        if (isPct && (isYrs || isDays || isMult || (!cell.parsed.isPercent && !isBps && (hasCurr || hasSuffixScale)))) continue;
        if (isM && (isYrs || isDays || cell.parsed.isPercent || isBps || hasCurr || hasSuffixScale)) continue;
        if (isC && (isYrs || isDays || isMult || cell.parsed.isPercent || isBps || hasCurr || hasSuffixScale)) continue;
        if (!NON_MONEY_FIELDS.has(matched.key) && (cell.parsed.isPercent || isBps || isMult || isYrs || isDays)) continue;
      }

      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaledValue(cell);
        const lblHasPct = /%|\bpct\b|\bpercent/i.test(row.label) || matched.key === "defaultingLpSharePct";
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !lblHasPct && u !== 0 && Math.abs(u) <= 1.0 ? u * 100 : u;
      } else if (isM || isC) {
        val = pdfCellUnscaledValue(cell);
      } else {
        val = pdfCellScaledValue(cell, bannerScale, row.label);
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

  // RT151-10: Strict unit-type guards on PDF narrativeClaims (never ingest %/bps/multiples/years as money, or currency/scaled money as %/mult/count!)
  for (const nc of pdf.narrativeClaims ?? []) {
    const matched = matchFieldKey(nc.label);
    if (!matched || fields.has(matched.key)) continue;
    const raw = nc.rawText.trim();
    if (nc.parsed.isZeroDash) continue;
    const isBps = /\bbps\s*$/i.test(raw);
    const isYrs = /\b(?:yrs?|years?)\s*$/i.test(raw);
    const isDays = /\b(?:days?)\s*$/i.test(raw);
    const isMult = /\bx\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw);
    const hasCurr = Boolean(detectCurrencyFromText(raw));
    const hasScaled = nc.parsed.scaleMultiplier > 1n;
    const isPct = PCT_FIELDS.has(matched.key);
    const isM = MULT_FIELDS.has(matched.key);
    const isC = COUNT_FIELDS.has(matched.key);
    if (!NON_MONEY_FIELDS.has(matched.key) && (nc.parsed.isPercent || isBps || isMult || isYrs || isDays)) continue;
    if (isPct && (isYrs || isDays || isMult || (!nc.parsed.isPercent && !isBps && (hasCurr || hasScaled)))) continue;
    if (isM && (isYrs || isDays || nc.parsed.isPercent || isBps || hasCurr || hasScaled)) continue;
    if (isC && (isYrs || isDays || isMult || nc.parsed.isPercent || isBps || hasCurr || hasScaled)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runFundFinanceSubLineAudit(input: SubLineAuditInput): SubLineAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "fund_finance_subline";
  const sourceKind: SubLineAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const minBbCoverageX = fin(opt.minBbCoverageX, 1.1, 1.0, 10.0);
  const maxNavLtvPct = fin(opt.maxNavLtvPct, 25.0, 1.0, 40.0);
  const maxSingleLpPct = fin(opt.maxSingleLpPct, 20.0, 1.0, 35.0);
  const minIncludedLpPct = fin(opt.minIncludedLpPct, 60.0, 35.0, 100.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const lpRows: SubLineLpRow[] = [];
  const footings: RosterFooting[] = [];
  const checks: SubLineAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "FundFin_SubLine";

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: SubLineLpRow[];
      sFootings: RosterFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_SUBLINE_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: SubLineLpRow[] = [];
      const sFootings: RosterFooting[] = [];
      parseSheetFieldsAndRoster(sheet, sFields, sRows, sFootings, tableCounter);
      const yrM = sheet.name.match(/20(\d{2})/);
      const sRank = yrM ? 2000 + Number(yrM[1]) : 0;
      parsedSheets.push({ sheet, isExplicit: isExp, sFields, sRows, sFootings, sRank });
    }

    parsedSheets.sort((a, b) => {
      if (a.isExplicit !== b.isExplicit) return a.isExplicit ? -1 : 1;
      if (a.sRank !== b.sRank) return b.sRank - a.sRank;
      return b.sFields.size + b.sRows.length - (a.sFields.size + a.sRows.length);
    });

    const primaryPs = parsedSheets[0];
    if (primaryPs) primarySheet = primaryPs.sheet.name;

    // Detect currency prioritizing explicit Sub-Line sheet banners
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
    // RT151-16: Compute maxRank across all non-archive sheets so an older explicit tab does not drop a newer summary tab!
    const nonArchiveRanks = parsedSheets
      .filter((p) => !/\b(?:prior|old|archive|historical|backup)\b/i.test(p.sheet.name))
      .map((p) => p.sRank);
    const maxRank = nonArchiveRanks.reduce((mx, r) => Math.max(mx, r), 0);
    for (const ps of parsedSheets) {
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank && !ps.isExplicit) continue;
      if (primaryPs?.isExplicit && !ps.isExplicit && /\b(?:prior|old|archive|historical|backup)\b/i.test(ps.sheet.name)) continue;
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) {
          fields.set(k, v);
          contributed = true;
        }
      }
      const off = lpRows.length;
      if (ps.sRows.length > 0) contributed = true;
      lpRows.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `SUBLINE-ERR-${errIdx}`,
              kind: "SUBLINE_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Subscription Line & NAV Borrowing Base proofs cannot be certified with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    // RT151-04: Scope NON_SUBLINE_EXCLUSION_RE check to contributing/active sheets (never fail a valid multi-tab Fund Finance workbook just because it also has a P&L tab!)
    if (sheetsToScan.some((s) => {
      if (NON_SUBLINE_EXCLUSION_RE.test(s.name)) return true;
      for (const cell of s.cells.values()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (t && NON_SUBLINE_EXCLUSION_RE.test(t)) return true;
        }
      }
      return false;
    })) {
      warnings.push("__NON_SUBLINE_ACTIVE__");
    }
  }

  if (input.pdfModel) {
    if (!currency) {
      for (const tbl of input.pdfModel.tables) {
        const c = detectCurrencyFromText(tbl.title) ?? detectCurrencyFromText(tbl.headers.join(" "));
        if (c) { currency = c; break; }
        for (const r of tbl.rows) {
          for (const cell of r.cells) {
            const cc = detectCurrencyFromText(cell.rawText);
            if (cc) { currency = cc; break; }
          }
          if (currency) break;
        }
        if (currency) break;
      }
    }
    parsePdfSubLine(input.pdfModel, fields, lpRows, footings, tableCounter, warnings);
  }
  if (!currency) currency = "USD";

  // Domain gating
  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_SUBLINE_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_SUBLINE_ANCHORS) if (fields.has(k)) coreCount++;

  const nonSubIdx = warnings.indexOf("__NON_SUBLINE_ACTIVE__");
  let hasNonSubLineDomain = nonSubIdx >= 0;
  if (nonSubIdx >= 0) warnings.splice(nonSubIdx, 1);
  if (!hasNonSubLineDomain && input.pdfModel) {
    for (const tbl of input.pdfModel.tables) {
      if (tbl.title && NON_SUBLINE_EXCLUSION_RE.test(tbl.title)) { hasNonSubLineDomain = true; break; }
      if (NON_SUBLINE_EXCLUSION_RE.test(tbl.headers.join(" "))) { hasNonSubLineDomain = true; break; }
    }
  }
  const hasHardSubLineAnchor =
    fields.has("uncalledCapitalCommitments") ||
    fields.has("includedLpUncalled") ||
    fields.has("drawnSubLineBalance") ||
    fields.has("navFacilityDebt") ||
    fields.has("eligiblePortfolioNav");

  const hasExplicitPdfSubLine =
    Boolean(
      input.pdfModel?.tables.some(
        (t) =>
          EXPLICIT_SUBLINE_SHEET_RE.test(t.title ?? "") ||
          /\b(?:sub[\s-]*line|subscription\s+(?:line|credit|facility)|borrowing\s+base\s+roster|nav\s+(?:facility|lending))\b/i.test(
            `${t.title ?? ""} ${t.headers.join(" ")}`,
          ),
      ),
    );
  const effectiveExplicitCount = explicitSheetsCount + (hasExplicitPdfSubLine ? 1 : 0);

  if (
    (hasNonSubLineDomain && !hasHardSubLineAnchor) ||
    (distinctiveCount === 0 && !(effectiveExplicitCount > 0 && lpRows.length > 0)) ||
    (coreCount < 2 && lpRows.length === 0)
  ) {
    warnings.push(
      "Insufficient Fund Finance / Subscription Line / NAV Lending anchors detected (need >= 1 distinctive anchor among Uncalled Capital Commitments, Included/Designated LP Uncalled, Gross/Net Borrowing Base, Drawn Sub-Line, Eligible Portfolio NAV, or NAV Facility Debt + >= 1 supporting metric or LP Borrowing-Base Roster).",
    );
    const hasRelevantErrors = (explicitSheetsCount > 0 || distinctiveCount > 0) && checks.some((c) => c.status === "FAIL");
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
      metrics: { currency, lpRosterCount: 0, subLineScore: 0, subLineGrade: "F" },
      checks: keptChecks,
      lpRows: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): SubLineCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): SubLineCellRef[] => {
    const out: SubLineCellRef[] = [];
    for (const k of keys) {
      const r = getRef(k);
      if (r) out.push(r);
    }
    return out;
  };
  const addCheck = (c: Omit<SubLineAuditCheck, "severity">) => {
    checks.push({
      ...c,
      severity: c.status === "PASS" ? "GREEN" : c.status === "WARNING" ? "AMBER" : "RED",
    });
  };

  const totalFundCommitments = getVal("totalFundCommitments");
  const cumulativeCalledCapital = getVal("cumulativeCalledCapital");
  const uncalledCapitalCommitments = getVal("uncalledCapitalCommitments");
  const calledCapitalPct = getVal("calledCapitalPct");
  const includedLpUncalled = getVal("includedLpUncalled");
  const designatedLpUncalled = getVal("designatedLpUncalled");
  const excludedLpUncalled = getVal("excludedLpUncalled");
  const includedLpSharePct = getVal("includedLpSharePct");
  const excludedLpSharePct = getVal("excludedLpSharePct");
  const includedAdvanceRatePct = getVal("includedAdvanceRatePct");
  const designatedAdvanceRatePct = getVal("designatedAdvanceRatePct");
  const includedBorrowingBase = getVal("includedBorrowingBase");
  const designatedBorrowingBase = getVal("designatedBorrowingBase");
  const grossBorrowingBase = getVal("grossBorrowingBase");
  const concentrationHaircut = getVal("concentrationHaircut");
  const excusedDefaultingHaircut = getVal("excusedDefaultingHaircut");
  const netBorrowingBase = getVal("netBorrowingBase");
  const effectiveAdvanceRatePct = getVal("effectiveAdvanceRatePct");
  const facilityCommitmentSize = getVal("facilityCommitmentSize");
  const drawnSubLineBalance = getVal("drawnSubLineBalance");
  const outstandingLettersOfCredit = getVal("outstandingLettersOfCredit");
  const totalFacilityUsage = getVal("totalFacilityUsage");
  const availableBorrowingCapacity = getVal("availableBorrowingCapacity");
  const borrowingBaseCoverageX = getVal("borrowingBaseCoverageX");
  const unfundedCoverageX = getVal("unfundedCoverageX");
  const maxSingleLpSharePct = getVal("maxSingleLpSharePct");
  const defaultingLpSharePct = getVal("defaultingLpSharePct");
  const eligiblePortfolioNav = getVal("eligiblePortfolioNav");
  const navFacilityDebt = getVal("navFacilityDebt");
  const navLtvPct = getVal("navLtvPct");
  const navAssetCoverageX = getVal("navAssetCoverageX");
  const eligiblePortfolioCount = getVal("eligiblePortfolioCount");
  const topPortfolioAssetSharePct = getVal("topPortfolioAssetSharePct");
  const navInterestCoverageX = getVal("navInterestCoverageX");

  // RT151-08: Non-positive / out-of-range input integrity guards on denominators, tiers, advance rates & percentages!
  const checkNonPos = (key: FieldKey, id: string, title: string, unit: SubLineAuditCheck["unit"], strictPos: boolean) => {
    const v = getVal(key);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "SUBLINE_UNCALLED_BRIDGE",
        sheetName: getRef(key)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: strictPos ? 1 : 0,
        actualValue: v,
        unit,
        currency,
        status: "FAIL",
        detail: `${title} reported ${v} (must be ${strictPos ? "> 0" : ">= 0"}).`,
        refs: collectRefs(key),
      });
    }
  };
  const checkPctRange = (key: FieldKey, id: string, title: string, maxPct = 100) => {
    const v = getVal(key);
    if (v === undefined) return;
    if (v < 0 || v > maxPct) {
      addCheck({
        id,
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef(key)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: v < 0 ? 0 : maxPct,
        actualValue: v,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${title} reported ${v.toFixed(2)}% (must be within [0%, ${maxPct}%]).`,
        refs: collectRefs(key),
      });
    }
  };
  checkNonPos("totalFundCommitments", "SUBLINE-COMMIT-NONPOS", "Total Fund Commitments Must Be Positive", "MONEY", true);
  checkNonPos("uncalledCapitalCommitments", "SUBLINE-UNCALLED-NEG", "Uncalled Capital Commitments Non-Negative", "MONEY", false);
  checkNonPos("includedLpUncalled", "SUBLINE-INCL-UNCALLED-NEG", "Included LP Uncalled Non-Negative", "MONEY", false);
  checkNonPos("designatedLpUncalled", "SUBLINE-DESIG-UNCALLED-NEG", "Designated LP Uncalled Non-Negative", "MONEY", false);
  checkNonPos("excludedLpUncalled", "SUBLINE-EXCL-UNCALLED-NEG", "Excluded LP Uncalled Non-Negative", "MONEY", false);
  checkNonPos("includedBorrowingBase", "SUBLINE-INCL-BB-NEG", "Included Borrowing Base Non-Negative", "MONEY", false);
  checkNonPos("designatedBorrowingBase", "SUBLINE-DESIG-BB-NEG", "Designated Borrowing Base Non-Negative", "MONEY", false);
  checkNonPos("grossBorrowingBase", "SUBLINE-GROSSBB-NEG", "Gross Borrowing Base Non-Negative", "MONEY", false);
  checkNonPos("netBorrowingBase", "SUBLINE-NETBB-NEG", "Net Borrowing Base Non-Negative", "MONEY", false);
  checkNonPos("facilityCommitmentSize", "SUBLINE-FACSIZE-NONPOS", "Facility Commitment Size Must Be Positive", "MONEY", true);
  checkNonPos("eligiblePortfolioNav", "SUBLINE-NAV-NONPOS", "Eligible Portfolio NAV Must Be Positive", "MONEY", true);
  checkNonPos("drawnSubLineBalance", "SUBLINE-DRAWN-NEG", "Drawn Sub-Line Balance Non-Negative", "MONEY", false);
  checkNonPos("navFacilityDebt", "SUBLINE-NAVDEBT-NEG", "NAV Facility Debt Non-Negative", "MONEY", false);
  checkPctRange("includedAdvanceRatePct", "SUBLINE-INCL-ADV-RANGE", "Included LP Advance Rate Within [0%, 100%]", 100);
  checkPctRange("designatedAdvanceRatePct", "SUBLINE-DESIG-ADV-RANGE", "Designated LP Advance Rate Within [0%, 100%]", 100);
  checkPctRange("effectiveAdvanceRatePct", "SUBLINE-EFF-ADV-RANGE", "Effective Advance Rate Within [0%, 100%]", 100);
  checkPctRange("includedLpSharePct", "SUBLINE-INCL-SHARE-RANGE", "Included LP Share Within [0%, 100%]", 100);
  checkPctRange("excludedLpSharePct", "SUBLINE-EXCL-SHARE-RANGE", "Excluded LP Share Within [0%, 100%]", 100);
  checkPctRange("maxSingleLpSharePct", "SUBLINE-SINGLE-LP-RANGE", "Single-LP Concentration Within [0%, 100%]", 100);
  checkPctRange("defaultingLpSharePct", "SUBLINE-DEF-LP-RANGE", "Defaulting LP Share Within [0%, 100%]", 100);
  checkPctRange("topPortfolioAssetSharePct", "SUBLINE-TOP-ASSET-RANGE", "Top-1 Portfolio Asset Share Within [0%, 100%]", 100);
  checkNonPos("navLtvPct", "SUBLINE-NAV-LTV-NEG", "NAV Facility LTV Non-Negative", "PCT", false);

  // ── 1. LP CAPITAL COMMITMENT & UNCALLED CAPITAL BRIDGE ──
  if (totalFundCommitments !== undefined && cumulativeCalledCapital !== undefined && uncalledCapitalCommitments !== undefined) {
    const expUncalled = totalFundCommitments - Math.abs(cumulativeCalledCapital);
    const diff = uncalledCapitalCommitments - expUncalled;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(totalFundCommitments) * 0.005);
    addCheck({
      id: "SUBLINE-UNCALLED-BRIDGE",
      kind: "SUBLINE_UNCALLED_BRIDGE",
      sheetName: getRef("uncalledCapitalCommitments")?.sheet ?? primarySheet,
      category: "LP Capital & Uncalled Bridge",
      title: "Uncalled Capital Commitments Bridge (Total Commitments − Called Capital)",
      expectedValue: expUncalled,
      actualValue: uncalledCapitalCommitments,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Total Commitments (${formatSubLineMoney(totalFundCommitments, currency)}) − Called Capital (${formatSubLineMoney(Math.abs(cumulativeCalledCapital), currency)}) = ${formatSubLineMoney(expUncalled, currency)} vs Reported ${formatSubLineMoney(uncalledCapitalCommitments, currency)}.`,
      refs: collectRefs("totalFundCommitments", "cumulativeCalledCapital", "uncalledCapitalCommitments"),
    });
  }

  let computedCalledPct: number | undefined;
  if (totalFundCommitments !== undefined && totalFundCommitments > 0 && cumulativeCalledCapital !== undefined) {
    computedCalledPct = (Math.abs(cumulativeCalledCapital) / totalFundCommitments) * 100;
    if (calledCapitalPct !== undefined) {
      const diff = calledCapitalPct - computedCalledPct;
      addCheck({
        id: "SUBLINE-CALLED-PCT-PROOF",
        kind: "SUBLINE_UNCALLED_BRIDGE",
        sheetName: getRef("calledCapitalPct")?.sheet ?? primarySheet,
        category: "LP Capital & Uncalled Bridge",
        title: "Called Capital Ratio Proof (Called Capital / Total Commitments)",
        expectedValue: computedCalledPct,
        actualValue: calledCapitalPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Called % = ${computedCalledPct.toFixed(2)}% vs Reported ${calledCapitalPct.toFixed(2)}%.`,
        refs: collectRefs("cumulativeCalledCapital", "totalFundCommitments", "calledCapitalPct"),
      });
    }
  }

  const effUncalled =
    uncalledCapitalCommitments ??
    (totalFundCommitments !== undefined && cumulativeCalledCapital !== undefined
      ? totalFundCommitments - Math.abs(cumulativeCalledCapital)
      : undefined);

  // RT151-07: Run SUBLINE-TIER-BRIDGE whenever ANY tier + effUncalled are present!
  if (effUncalled !== undefined && (includedLpUncalled !== undefined || designatedLpUncalled !== undefined || excludedLpUncalled !== undefined)) {
    const sumTiers = (includedLpUncalled ?? 0) + (designatedLpUncalled ?? 0) + (excludedLpUncalled ?? 0);
    const diff = sumTiers - effUncalled;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effUncalled) * 0.005);
    addCheck({
      id: "SUBLINE-TIER-BRIDGE",
      kind: "SUBLINE_UNCALLED_BRIDGE",
      sheetName: getRef("includedLpUncalled")?.sheet ?? getRef("designatedLpUncalled")?.sheet ?? getRef("excludedLpUncalled")?.sheet ?? primarySheet,
      category: "LP Capital & Uncalled Bridge",
      title: "LP Credit-Tier Uncalled Bridge (Included + Designated + Excluded = Total Uncalled)",
      expectedValue: effUncalled,
      actualValue: sumTiers,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Included (${formatSubLineMoney(includedLpUncalled ?? 0, currency)}) + Designated (${formatSubLineMoney(designatedLpUncalled ?? 0, currency)}) + Excluded (${formatSubLineMoney(excludedLpUncalled ?? 0, currency)}) = ${formatSubLineMoney(sumTiers, currency)} vs Total Uncalled ${formatSubLineMoney(effUncalled, currency)}.`,
      refs: collectRefs("includedLpUncalled", "designatedLpUncalled", "excludedLpUncalled", "uncalledCapitalCommitments"),
    });
  }

  let computedInclSharePct: number | undefined;
  if (includedLpUncalled !== undefined && effUncalled !== undefined && effUncalled > 0) {
    computedInclSharePct = (includedLpUncalled / effUncalled) * 100;
    if (includedLpSharePct !== undefined) {
      const diff = includedLpSharePct - computedInclSharePct;
      addCheck({
        id: "SUBLINE-INCL-SHARE-PROOF",
        kind: "SUBLINE_UNCALLED_BRIDGE",
        sheetName: getRef("includedLpSharePct")?.sheet ?? primarySheet,
        category: "LP Capital & Uncalled Bridge",
        title: "Included Investor Share Proof (Included Uncalled / Total Uncalled)",
        expectedValue: computedInclSharePct,
        actualValue: includedLpSharePct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Included LP Share = ${computedInclSharePct.toFixed(2)}% vs Reported ${includedLpSharePct.toFixed(2)}%.`,
        refs: collectRefs("includedLpUncalled", "uncalledCapitalCommitments", "includedLpSharePct"),
      });
    }
  }
  const effInclShare =
    computedInclSharePct !== undefined && includedLpSharePct !== undefined
      ? Math.min(computedInclSharePct, includedLpSharePct)
      : (includedLpSharePct ?? computedInclSharePct);
  if (effInclShare !== undefined) {
    const status: SubLineCheckStatus = effInclShare < 35.0 ? "FAIL" : effInclShare < minIncludedLpPct ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-INCL-QUALITY-GATE",
      kind: "SUBLINE_UNCALLED_BRIDGE",
      sheetName: getRef("includedLpSharePct")?.sheet ?? getRef("includedLpUncalled")?.sheet ?? primarySheet,
      category: "LP Capital & Uncalled Bridge",
      title: `Included LP Quality Gate (>= ${minIncludedLpPct.toFixed(1)}%, non-overridable FAIL < 35.0%)`,
      expectedValue: minIncludedLpPct,
      actualValue: effInclShare,
      variance: effInclShare - minIncludedLpPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Included institutional LP share (${effInclShare.toFixed(2)}%) meets >= ${minIncludedLpPct.toFixed(1)}% credit quality band.`
          : status === "WARNING"
            ? `WATCH: Included LP share (${effInclShare.toFixed(2)}%) is below ${minIncludedLpPct.toFixed(1)}% target.`
            : `CRITICAL: Included LP share (${effInclShare.toFixed(2)}%) fell below 35.0% institutional investor floor!`,
      refs: collectRefs("includedLpSharePct", "includedLpUncalled"),
    });
  }

  let computedExclSharePct: number | undefined;
  if (excludedLpUncalled !== undefined && effUncalled !== undefined && effUncalled > 0) {
    computedExclSharePct = (excludedLpUncalled / effUncalled) * 100;
  }
  const effExclShare =
    computedExclSharePct !== undefined && excludedLpSharePct !== undefined
      ? Math.max(computedExclSharePct, excludedLpSharePct)
      : (excludedLpSharePct ?? computedExclSharePct);
  if (effExclShare !== undefined) {
    const status: SubLineCheckStatus = effExclShare > 30.0 ? "FAIL" : effExclShare > 15.0 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-EXCL-SHARE-GATE",
      kind: "SUBLINE_UNCALLED_BRIDGE",
      sheetName: getRef("excludedLpSharePct")?.sheet ?? getRef("excludedLpUncalled")?.sheet ?? primarySheet,
      category: "LP Capital & Uncalled Bridge",
      title: "Excluded LP Concentration Ceiling (<= 15.0% PASS, FAIL > 30.0%)",
      expectedValue: 15.0,
      actualValue: effExclShare,
      variance: effExclShare - 15.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Excluded LP uncalled share (${effExclShare.toFixed(2)}%) stays within <= 15.0% threshold.`
          : status === "WARNING"
            ? `WATCH: Excluded LP share (${effExclShare.toFixed(2)}%) exceeds 15.0% advisory threshold.`
            : `CRITICAL: Excluded LP share (${effExclShare.toFixed(2)}%) breaches 30.0% maximum excluded investor ceiling!`,
      refs: collectRefs("excludedLpSharePct", "excludedLpUncalled"),
    });
  }

  // ── 2. BORROWING BASE ADVANCE-RATE CASCADE, HEADROOM & CONCENTRATION ──
  if (includedLpUncalled !== undefined && includedAdvanceRatePct !== undefined && includedBorrowingBase !== undefined) {
    const expIncBb = includedLpUncalled * (includedAdvanceRatePct / 100);
    const diff = includedBorrowingBase - expIncBb;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expIncBb) * 0.005);
    addCheck({
      id: "SUBLINE-INCL-BB-PROOF",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("includedBorrowingBase")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Included LP Borrowing Base Proof (Included Uncalled × Included Advance Rate)",
      expectedValue: expIncBb,
      actualValue: includedBorrowingBase,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatSubLineMoney(includedLpUncalled, currency)} × ${includedAdvanceRatePct.toFixed(2)}% = ${formatSubLineMoney(expIncBb, currency)} vs Reported ${formatSubLineMoney(includedBorrowingBase, currency)}.`,
      refs: collectRefs("includedLpUncalled", "includedAdvanceRatePct", "includedBorrowingBase"),
    });
  }

  if (designatedLpUncalled !== undefined && designatedAdvanceRatePct !== undefined && designatedBorrowingBase !== undefined) {
    const expDesBb = designatedLpUncalled * (designatedAdvanceRatePct / 100);
    const diff = designatedBorrowingBase - expDesBb;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expDesBb) * 0.005);
    addCheck({
      id: "SUBLINE-DESIG-BB-PROOF",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("designatedBorrowingBase")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Designated LP Borrowing Base Proof (Designated Uncalled × Designated Advance Rate)",
      expectedValue: expDesBb,
      actualValue: designatedBorrowingBase,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatSubLineMoney(designatedLpUncalled, currency)} × ${designatedAdvanceRatePct.toFixed(2)}% = ${formatSubLineMoney(expDesBb, currency)} vs Reported ${formatSubLineMoney(designatedBorrowingBase, currency)}.`,
      refs: collectRefs("designatedLpUncalled", "designatedAdvanceRatePct", "designatedBorrowingBase"),
    });
  }

  // RT151-07: Run SUBLINE-GROSS-BB-PROOF whenever at least one of included/designated BB + gross BB are present!
  if (grossBorrowingBase !== undefined && (includedBorrowingBase !== undefined || designatedBorrowingBase !== undefined)) {
    const expGross = (includedBorrowingBase ?? 0) + (designatedBorrowingBase ?? 0);
    const diff = grossBorrowingBase - expGross;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expGross) * 0.005);
    addCheck({
      id: "SUBLINE-GROSS-BB-PROOF",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("grossBorrowingBase")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Gross Borrowing Base Proof (Included BB + Designated BB)",
      expectedValue: expGross,
      actualValue: grossBorrowingBase,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Included BB (${formatSubLineMoney(includedBorrowingBase ?? 0, currency)}) + Designated BB (${formatSubLineMoney(designatedBorrowingBase ?? 0, currency)}) = ${formatSubLineMoney(expGross, currency)} vs Reported ${formatSubLineMoney(grossBorrowingBase, currency)}.`,
      refs: collectRefs("includedBorrowingBase", "designatedBorrowingBase", "grossBorrowingBase"),
    });
  }

  if (grossBorrowingBase !== undefined && netBorrowingBase !== undefined) {
    const concH = Math.abs(concentrationHaircut ?? 0);
    const excH = Math.abs(excusedDefaultingHaircut ?? 0);
    const expNet = grossBorrowingBase - concH - excH;
    const diff = netBorrowingBase - expNet;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(grossBorrowingBase) * 0.005);
    addCheck({
      id: "SUBLINE-NET-BB-BRIDGE",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("netBorrowingBase")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Net Borrowing Base Bridge (Gross BB − Concentration Haircut − Excused/Defaulting Haircut)",
      expectedValue: expNet,
      actualValue: netBorrowingBase,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Gross BB (${formatSubLineMoney(grossBorrowingBase, currency)}) − Concentration (${formatSubLineMoney(concH, currency)}) − Excused/Defaulting (${formatSubLineMoney(excH, currency)}) = ${formatSubLineMoney(expNet, currency)} vs Reported ${formatSubLineMoney(netBorrowingBase, currency)}.`,
      refs: collectRefs("grossBorrowingBase", "concentrationHaircut", "excusedDefaultingHaircut", "netBorrowingBase"),
    });
  }

  const effNetBb = netBorrowingBase ?? grossBorrowingBase;
  let computedEffAdvPct: number | undefined;
  if (effNetBb !== undefined && effUncalled !== undefined && effUncalled > 0) {
    computedEffAdvPct = (effNetBb / effUncalled) * 100;
    if (effectiveAdvanceRatePct !== undefined) {
      const diff = effectiveAdvanceRatePct - computedEffAdvPct;
      addCheck({
        id: "SUBLINE-EFF-ADV-PROOF",
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef("effectiveAdvanceRatePct")?.sheet ?? primarySheet,
        category: "Borrowing Base Cascade",
        title: "Effective Blended Advance Rate Proof (Net Borrowing Base / Total Uncalled)",
        expectedValue: computedEffAdvPct,
        actualValue: effectiveAdvanceRatePct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Effective Advance Rate = ${computedEffAdvPct.toFixed(2)}% vs Reported ${effectiveAdvanceRatePct.toFixed(2)}%.`,
        refs: collectRefs("netBorrowingBase", "uncalledCapitalCommitments", "effectiveAdvanceRatePct"),
      });
    }
  }

  // RT151-07: Facility Usage & Headroom — enforce totalFacilityUsage >= drawnSubLineBalance even when LC row is omitted, and use conservative max for coverage gates!
  const computedUsage =
    drawnSubLineBalance !== undefined ? drawnSubLineBalance + Math.abs(outstandingLettersOfCredit ?? 0) : undefined;
  if (drawnSubLineBalance !== undefined && totalFacilityUsage !== undefined) {
    if (outstandingLettersOfCredit !== undefined) {
      const diff = totalFacilityUsage - computedUsage!;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedUsage!) * 0.005);
      addCheck({
        id: "SUBLINE-USAGE-BRIDGE",
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef("totalFacilityUsage")?.sheet ?? primarySheet,
        category: "Borrowing Base Cascade",
        title: "Total Facility Usage Bridge (Drawn Sub-Line + Outstanding LCs)",
        expectedValue: computedUsage,
        actualValue: totalFacilityUsage,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Drawn (${formatSubLineMoney(drawnSubLineBalance, currency)}) + LCs (${formatSubLineMoney(Math.abs(outstandingLettersOfCredit), currency)}) = ${formatSubLineMoney(computedUsage, currency)} vs Reported ${formatSubLineMoney(totalFacilityUsage, currency)}.`,
        refs: collectRefs("drawnSubLineBalance", "outstandingLettersOfCredit", "totalFacilityUsage"),
      });
    } else if (totalFacilityUsage + moneyTol < drawnSubLineBalance) {
      addCheck({
        id: "SUBLINE-USAGE-BRIDGE",
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef("totalFacilityUsage")?.sheet ?? primarySheet,
        category: "Borrowing Base Cascade",
        title: "Total Facility Usage Consistency (Usage >= Drawn Sub-Line Balance)",
        expectedValue: drawnSubLineBalance,
        actualValue: totalFacilityUsage,
        variance: totalFacilityUsage - drawnSubLineBalance,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Reported Total Facility Usage (${formatSubLineMoney(totalFacilityUsage, currency)}) is LESS than Drawn Sub-Line Balance (${formatSubLineMoney(drawnSubLineBalance, currency)})!`,
        refs: collectRefs("drawnSubLineBalance", "totalFacilityUsage"),
      });
    }
  }

  const effUsage =
    totalFacilityUsage !== undefined && computedUsage !== undefined
      ? Math.max(totalFacilityUsage, computedUsage)
      : (totalFacilityUsage ?? computedUsage);
  if (effNetBb !== undefined && effUsage !== undefined && availableBorrowingCapacity !== undefined) {
    const cap = facilityCommitmentSize !== undefined ? Math.min(facilityCommitmentSize, effNetBb) : effNetBb;
    const expAvail = cap - effUsage;
    const diff = availableBorrowingCapacity - expAvail;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(cap) * 0.005);
    addCheck({
      id: "SUBLINE-HEADROOM-PROOF",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("availableBorrowingCapacity")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Available Borrowing Capacity Proof (min(Facility Size, Net BB) − Total Usage)",
      expectedValue: expAvail,
      actualValue: availableBorrowingCapacity,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Effective Cap (${formatSubLineMoney(cap, currency)}) − Usage (${formatSubLineMoney(effUsage, currency)}) = ${formatSubLineMoney(expAvail, currency)} vs Reported ${formatSubLineMoney(availableBorrowingCapacity, currency)}.`,
      refs: collectRefs("facilityCommitmentSize", "netBorrowingBase", "totalFacilityUsage", "drawnSubLineBalance", "availableBorrowingCapacity"),
    });
  }

  // Borrowing Base Coverage Ratio (Mandatory Prepayment / Deficiency Gate!)
  let computedBbCov: number | undefined;
  if (effNetBb !== undefined && effUsage !== undefined && effUsage > 0) {
    computedBbCov = effNetBb / effUsage;
    if (borrowingBaseCoverageX !== undefined) {
      const diff = borrowingBaseCoverageX - computedBbCov;
      addCheck({
        id: "SUBLINE-BB-COV-PROOF",
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef("borrowingBaseCoverageX")?.sheet ?? primarySheet,
        category: "Borrowing Base Cascade",
        title: "Borrowing Base Coverage Proof (Net Borrowing Base / Total Usage)",
        expectedValue: computedBbCov,
        actualValue: borrowingBaseCoverageX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.02 ? "PASS" : "FAIL",
        detail: `Net BB / Usage = ${computedBbCov.toFixed(2)}x vs Reported ${borrowingBaseCoverageX.toFixed(2)}x.`,
        refs: collectRefs("netBorrowingBase", "totalFacilityUsage", "drawnSubLineBalance", "borrowingBaseCoverageX"),
      });
    }
  }
  const effBbCov =
    computedBbCov !== undefined && borrowingBaseCoverageX !== undefined
      ? Math.min(computedBbCov, borrowingBaseCoverageX)
      : (borrowingBaseCoverageX ?? computedBbCov);
  if (effBbCov !== undefined) {
    const status: SubLineCheckStatus = effBbCov < 1.0 ? "FAIL" : effBbCov < minBbCoverageX ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-BB-COV-GATE",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("borrowingBaseCoverageX")?.sheet ?? getRef("netBorrowingBase")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: `Borrowing Base Coverage Gate (>= ${minBbCoverageX.toFixed(2)}x, non-overridable FAIL < 1.00x Mandatory Prepayment)`,
      expectedValue: minBbCoverageX,
      actualValue: effBbCov,
      variance: effBbCov - minBbCoverageX,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Borrowing Base Coverage (${effBbCov.toFixed(2)}x) clears >= ${minBbCoverageX.toFixed(2)}x headroom band.`
          : status === "WARNING"
            ? `WATCH: Borrowing Base Coverage (${effBbCov.toFixed(2)}x) is tight (< ${minBbCoverageX.toFixed(2)}x).`
            : `BORROWING BASE DEFICIENCY: Coverage (${effBbCov.toFixed(2)}x) fell below 1.00x — mandatory cure/prepayment triggered!`,
      refs: collectRefs("borrowingBaseCoverageX", "netBorrowingBase", "drawnSubLineBalance"),
    });
  }

  // Overcall / Unfunded Coverage Ratio
  let computedUnfundedCov: number | undefined;
  if (effUncalled !== undefined && effUsage !== undefined && effUsage > 0) {
    computedUnfundedCov = effUncalled / effUsage;
    if (unfundedCoverageX !== undefined) {
      const diff = unfundedCoverageX - computedUnfundedCov;
      addCheck({
        id: "SUBLINE-UNFUNDED-COV-PROOF",
        kind: "SUBLINE_BORROWING_BASE",
        sheetName: getRef("unfundedCoverageX")?.sheet ?? primarySheet,
        category: "Borrowing Base Cascade",
        title: "Unfunded / Overcall Coverage Proof (Total Uncalled / Total Facility Usage)",
        expectedValue: computedUnfundedCov,
        actualValue: unfundedCoverageX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Total Uncalled / Usage = ${computedUnfundedCov.toFixed(2)}x vs Reported ${unfundedCoverageX.toFixed(2)}x.`,
        refs: collectRefs("uncalledCapitalCommitments", "totalFacilityUsage", "drawnSubLineBalance", "unfundedCoverageX"),
      });
    }
  }
  const effUnfundedCov =
    computedUnfundedCov !== undefined && unfundedCoverageX !== undefined
      ? Math.min(computedUnfundedCov, unfundedCoverageX)
      : (unfundedCoverageX ?? computedUnfundedCov);
  if (effUnfundedCov !== undefined) {
    const status: SubLineCheckStatus = effUnfundedCov < 1.1 ? "FAIL" : effUnfundedCov < 1.5 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-UNFUNDED-COV-GATE",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("unfundedCoverageX")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Overcall / Unfunded Capital Coverage Gate (>= 1.50x PASS, FAIL < 1.10x)",
      expectedValue: 1.5,
      actualValue: effUnfundedCov,
      variance: effUnfundedCov - 1.5,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Unfunded Coverage (${effUnfundedCov.toFixed(2)}x) clears >= 1.50x overcall protection covenant.`
          : status === "WARNING"
            ? `WATCH: Unfunded Coverage (${effUnfundedCov.toFixed(2)}x) is below 1.50x comfort band.`
            : `CRITICAL: Unfunded Coverage (${effUnfundedCov.toFixed(2)}x) fell below 1.10x — overcall exhaustion risk!`,
      refs: collectRefs("unfundedCoverageX", "uncalledCapitalCommitments", "drawnSubLineBalance"),
    });
  }

  // RT151-05 + RT151-08: Compute actual max single-LP concentration from primary LP Roster & reconcile against headline!
  let computedMaxSingleLpPct: number | undefined;
  if (lpRows.length > 0) {
    const pIdx = lpRows[0]!.tableIdx;
    const pRows = lpRows.filter((r) => r.tableIdx === pIdx);
    const pSumUnc = pRows.reduce((a, r) => a + Math.max(0, r.uncalledCommitment ?? 0), 0);
    if (pSumUnc > 0) {
      const maxUnc = pRows.reduce((mx, r) => Math.max(mx, r.uncalledCommitment ?? 0), 0);
      if (maxUnc > 0) computedMaxSingleLpPct = (maxUnc / pSumUnc) * 100;
    }
  }
  if (maxSingleLpSharePct !== undefined && computedMaxSingleLpPct !== undefined && maxSingleLpSharePct >= 0) {
    const diff = maxSingleLpSharePct - computedMaxSingleLpPct;
    addCheck({
      id: "SUBLINE-SINGLE-LP-PROOF",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("maxSingleLpSharePct")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Max Single-LP Concentration Proof (Roster Max LP Uncalled / Total Roster Uncalled)",
      expectedValue: computedMaxSingleLpPct,
      actualValue: maxSingleLpSharePct,
      variance: diff,
      unit: "PCT",
      currency,
      status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
      detail: `Roster largest LP share = ${computedMaxSingleLpPct.toFixed(2)}% vs Reported headline ${maxSingleLpSharePct.toFixed(2)}%.`,
      refs: collectRefs("maxSingleLpSharePct"),
    });
  }
  const effSingleLpPct =
    maxSingleLpSharePct !== undefined && computedMaxSingleLpPct !== undefined
      ? Math.max(maxSingleLpSharePct, computedMaxSingleLpPct)
      : (maxSingleLpSharePct ?? computedMaxSingleLpPct);
  if (effSingleLpPct !== undefined && effSingleLpPct >= 0) {
    const status: SubLineCheckStatus = effSingleLpPct > 35.0 ? "FAIL" : effSingleLpPct > maxSingleLpPct ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-SINGLE-LP-CAP",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("maxSingleLpSharePct")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: `Single-LP Concentration Cap (<= ${maxSingleLpPct.toFixed(1)}%, non-overridable FAIL > 35.0%)`,
      expectedValue: maxSingleLpPct,
      actualValue: effSingleLpPct,
      variance: effSingleLpPct - maxSingleLpPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Largest single LP (${effSingleLpPct.toFixed(2)}%) is within <= ${maxSingleLpPct.toFixed(1)}% cap.`
          : status === "WARNING"
            ? `WATCH: Largest single LP (${effSingleLpPct.toFixed(2)}%) exceeds ${maxSingleLpPct.toFixed(1)}% concentration limit (excess haircut required).`
            : `CRITICAL: Single LP concentration (${effSingleLpPct.toFixed(2)}%) breaches 35.0% concentration ceiling!`,
      refs: collectRefs("maxSingleLpSharePct"),
    });
  }

  if (defaultingLpSharePct !== undefined && defaultingLpSharePct >= 0) {
    const status: SubLineCheckStatus = defaultingLpSharePct > 5.0 ? "FAIL" : defaultingLpSharePct > 0 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-DEFAULTING-LP-GATE",
      kind: "SUBLINE_BORROWING_BASE",
      sheetName: getRef("defaultingLpSharePct")?.sheet ?? primarySheet,
      category: "Borrowing Base Cascade",
      title: "Defaulting LP Rate Gate (0.0% PASS, WATCH <= 5.0%, FAIL > 5.0%)",
      expectedValue: 0,
      actualValue: defaultingLpSharePct,
      variance: defaultingLpSharePct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? "PASS: Zero defaulting LPs (0.00%)."
          : status === "WARNING"
            ? `WATCH: Defaulting LPs (${defaultingLpSharePct.toFixed(2)}%) must be excluded from Borrowing Base.`
            : `EVENT OF DEFAULT: Defaulting LP share (${defaultingLpSharePct.toFixed(2)}%) exceeds 5.0% LPA / Credit Agreement default trigger!`,
      refs: collectRefs("defaultingLpSharePct"),
    });
  }

  // ── 3. NAV LENDING FACILITY COVENANTS ──
  let computedNavLtv: number | undefined;
  let computedNavCov: number | undefined;
  if (eligiblePortfolioNav !== undefined && eligiblePortfolioNav > 0 && navFacilityDebt !== undefined && navFacilityDebt >= 0) {
    computedNavLtv = (navFacilityDebt / eligiblePortfolioNav) * 100;
    if (navFacilityDebt > 0) computedNavCov = eligiblePortfolioNav / navFacilityDebt;

    if (navLtvPct !== undefined) {
      const diff = navLtvPct - computedNavLtv;
      addCheck({
        id: "SUBLINE-NAV-LTV-PROOF",
        kind: "SUBLINE_NAV_FACILITY",
        sheetName: getRef("navLtvPct")?.sheet ?? primarySheet,
        category: "NAV Lending Covenants",
        title: "NAV Facility LTV Proof (NAV Debt / Eligible Portfolio NAV)",
        expectedValue: computedNavLtv,
        actualValue: navLtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed NAV LTV = ${computedNavLtv.toFixed(2)}% vs Reported ${navLtvPct.toFixed(2)}%.`,
        refs: collectRefs("navFacilityDebt", "eligiblePortfolioNav", "navLtvPct"),
      });
    }

    if (computedNavCov !== undefined && navAssetCoverageX !== undefined) {
      const diff = navAssetCoverageX - computedNavCov;
      addCheck({
        id: "SUBLINE-NAV-COV-PROOF",
        kind: "SUBLINE_NAV_FACILITY",
        sheetName: getRef("navAssetCoverageX")?.sheet ?? primarySheet,
        category: "NAV Lending Covenants",
        title: "NAV Asset Coverage Proof (Eligible Portfolio NAV / NAV Debt)",
        expectedValue: computedNavCov,
        actualValue: navAssetCoverageX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
        detail: `Computed NAV Asset Coverage = ${computedNavCov.toFixed(2)}x vs Reported ${navAssetCoverageX.toFixed(2)}x.`,
        refs: collectRefs("eligiblePortfolioNav", "navFacilityDebt", "navAssetCoverageX"),
      });
    }
  }

  const effNavLtv =
    computedNavLtv !== undefined && navLtvPct !== undefined ? Math.max(computedNavLtv, navLtvPct) : (navLtvPct ?? computedNavLtv);
  if (effNavLtv !== undefined && effNavLtv >= 0) {
    const status: SubLineCheckStatus = effNavLtv > 40.0 ? "FAIL" : effNavLtv > maxNavLtvPct ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-NAV-LTV-GATE",
      kind: "SUBLINE_NAV_FACILITY",
      sheetName: getRef("navLtvPct")?.sheet ?? getRef("navFacilityDebt")?.sheet ?? primarySheet,
      category: "NAV Lending Covenants",
      title: `NAV Facility LTV Gate (<= ${maxNavLtvPct.toFixed(1)}%, non-overridable FAIL > 40.0% Cash Sweep / Default)`,
      expectedValue: maxNavLtvPct,
      actualValue: effNavLtv,
      variance: effNavLtv - maxNavLtvPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: NAV LTV (${effNavLtv.toFixed(2)}%) stays comfortably within <= ${maxNavLtvPct.toFixed(1)}% covenant band.`
          : status === "WARNING"
            ? `CASH SWEEP WATCH: NAV LTV (${effNavLtv.toFixed(2)}%) exceeds ${maxNavLtvPct.toFixed(1)}% distribution lock-up trigger.`
            : `NAV LTV DEFAULT: LTV (${effNavLtv.toFixed(2)}%) breaches 40.0% non-overridable mandatory deleveraging ceiling!`,
      refs: collectRefs("navLtvPct", "navFacilityDebt", "eligiblePortfolioNav"),
    });
  }

  const effNavCov =
    computedNavCov !== undefined && navAssetCoverageX !== undefined
      ? Math.min(computedNavCov, navAssetCoverageX)
      : (navAssetCoverageX ?? computedNavCov);
  if (effNavCov !== undefined) {
    const status: SubLineCheckStatus = effNavCov < 2.5 ? "FAIL" : effNavCov < 4.0 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-NAV-COV-GATE",
      kind: "SUBLINE_NAV_FACILITY",
      sheetName: getRef("navAssetCoverageX")?.sheet ?? primarySheet,
      category: "NAV Lending Covenants",
      title: "NAV Asset Coverage Gate (>= 4.00x PASS, FAIL < 2.50x)",
      expectedValue: 4.0,
      actualValue: effNavCov,
      variance: effNavCov - 4.0,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: NAV Asset Coverage (${effNavCov.toFixed(2)}x) meets >= 4.00x institutional cushion.`
          : status === "WARNING"
            ? `WATCH: NAV Asset Coverage (${effNavCov.toFixed(2)}x) is below 4.00x target.`
            : `CRITICAL: NAV Asset Coverage (${effNavCov.toFixed(2)}x) breached 2.50x minimum collateral floor!`,
      refs: collectRefs("navAssetCoverageX", "eligiblePortfolioNav", "navFacilityDebt"),
    });
  }

  if (eligiblePortfolioCount !== undefined) {
    const status: SubLineCheckStatus = eligiblePortfolioCount < 4 ? "FAIL" : eligiblePortfolioCount < 8 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-NAV-DIVERSIFICATION-COUNT",
      kind: "SUBLINE_NAV_FACILITY",
      sheetName: getRef("eligiblePortfolioCount")?.sheet ?? primarySheet,
      category: "NAV Lending Covenants",
      title: "NAV Portfolio Diversification Count (>= 8 Companies PASS, FAIL < 4)",
      expectedValue: 8,
      actualValue: eligiblePortfolioCount,
      variance: eligiblePortfolioCount - 8,
      unit: "COUNT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: ${eligiblePortfolioCount} eligible portfolio companies meet >= 8 diversification covenant.`
          : status === "WARNING"
            ? `WATCH: ${eligiblePortfolioCount} eligible portfolio companies (< 8 target diversification).`
            : `CRITICAL: Only ${eligiblePortfolioCount} eligible portfolio companies (< 4 minimum diversity floor)!`,
      refs: collectRefs("eligiblePortfolioCount"),
    });
  }

  if (topPortfolioAssetSharePct !== undefined) {
    const status: SubLineCheckStatus = topPortfolioAssetSharePct > 35.0 ? "FAIL" : topPortfolioAssetSharePct > 20.0 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-NAV-TOP-ASSET-CAP",
      kind: "SUBLINE_NAV_FACILITY",
      sheetName: getRef("topPortfolioAssetSharePct")?.sheet ?? primarySheet,
      category: "NAV Lending Covenants",
      title: "NAV Top-1 Portfolio Asset Concentration Cap (<= 20.0% PASS, FAIL > 35.0%)",
      expectedValue: 20.0,
      actualValue: topPortfolioAssetSharePct,
      variance: topPortfolioAssetSharePct - 20.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Top-1 portfolio asset (${topPortfolioAssetSharePct.toFixed(2)}%) stays within <= 20.0% cap.`
          : status === "WARNING"
            ? `WATCH: Top-1 portfolio asset (${topPortfolioAssetSharePct.toFixed(2)}%) exceeds 20.0% concentration limit.`
            : `CRITICAL: Top-1 portfolio asset (${topPortfolioAssetSharePct.toFixed(2)}%) breaches 35.0% single-asset ceiling!`,
      refs: collectRefs("topPortfolioAssetSharePct"),
    });
  }

  if (navInterestCoverageX !== undefined) {
    const status: SubLineCheckStatus = navInterestCoverageX < 1.0 ? "FAIL" : navInterestCoverageX < 1.5 ? "WARNING" : "PASS";
    addCheck({
      id: "SUBLINE-NAV-ICR-GATE",
      kind: "SUBLINE_NAV_FACILITY",
      sheetName: getRef("navInterestCoverageX")?.sheet ?? primarySheet,
      category: "NAV Lending Covenants",
      title: "NAV Cash Interest / Distributions Coverage Gate (>= 1.50x PASS, FAIL < 1.00x)",
      expectedValue: 1.5,
      actualValue: navInterestCoverageX,
      variance: navInterestCoverageX - 1.5,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: NAV Interest Coverage (${navInterestCoverageX.toFixed(2)}x) clears >= 1.50x debt-service band.`
          : status === "WARNING"
            ? `WATCH: NAV Interest Coverage (${navInterestCoverageX.toFixed(2)}x) is below 1.50x target.`
            : `CRITICAL: NAV Interest Coverage (${navInterestCoverageX.toFixed(2)}x) fell below 1.00x — PIK / liquidity stress!`,
      refs: collectRefs("navInterestCoverageX"),
    });
  }

  // ── 4. LP BORROWING-BASE ROSTER SCHEDULE PROOFS ──
  let rosterTotalCommitment: number | undefined;
  let rosterTotalUncalled: number | undefined;
  let rosterTotalBorrowingBase: number | undefined;

  if (lpRows.length > 0) {
    const primaryTableIdx = lpRows[0]!.tableIdx;
    const distinctTables = new Set(lpRows.map((r) => r.tableIdx));
    const multiTbl = distinctTables.size > 1;
    if (multiTbl) {
      warnings.push(`Multiple LP Roster tables (${distinctTables.size}) detected; headline reconciliation scoped to primary table.`);
    }
    const tid = (t: number) => (multiTbl ? `-T${t}` : "");

    const sumUncByTable = new Map<number, number>();
    for (const r of lpRows) {
      sumUncByTable.set(r.tableIdx, (sumUncByTable.get(r.tableIdx) ?? 0) + Math.max(0, r.uncalledCommitment ?? 0));
    }

    const seenByTable = new Map<string, number>();
    let dupIdx = 0;
    for (const lp of lpRows) {
      const key = `${lp.tableIdx}:${lp.lpName.toLowerCase()}`;
      if (seenByTable.has(key)) {
        dupIdx++;
        addCheck({
          id: dupIdx === 1 ? `SUBLINE-SCHED-DUP${tid(lp.tableIdx)}` : `SUBLINE-SCHED-DUP-${dupIdx}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.uncalledCommitment?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `Duplicate LP Investor in Roster (${lp.lpName})`,
          unit: "COUNT",
          currency,
          status: "FAIL",
          detail: `LP investor "${lp.lpName}" appears multiple times in the same Borrowing Base Roster (double-counting risk).`,
          refs: [lp.refs.uncalledCommitment, lp.refs.borrowingBaseContrib].filter(Boolean) as SubLineCellRef[],
        });
      }
      seenByTable.set(key, lp.row);

      // RT151-05: Per-LP bounds & sanity checks (negative commitment/uncalled/BB, uncalled > commitment, advance rate outside [0,100], BB > uncalled, uncalledSharePct proof!)
      if (lp.totalCommitment !== undefined && lp.totalCommitment < 0) {
        addCheck({
          id: `SUBLINE-SCHED-NEG-COMM-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.totalCommitment?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `Negative Total Commitment for ${lp.lpName}`,
          expectedValue: 0,
          actualValue: lp.totalCommitment,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} reports negative Total Commitment (${formatSubLineMoney(lp.totalCommitment, currency)}).`,
          refs: lp.refs.totalCommitment ? [lp.refs.totalCommitment] : [],
        });
      }
      if (lp.uncalledCommitment !== undefined && lp.uncalledCommitment < 0) {
        addCheck({
          id: `SUBLINE-SCHED-NEG-UNC-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.uncalledCommitment?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `Negative Uncalled Commitment for ${lp.lpName}`,
          expectedValue: 0,
          actualValue: lp.uncalledCommitment,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} reports negative Uncalled Commitment (${formatSubLineMoney(lp.uncalledCommitment, currency)}).`,
          refs: lp.refs.uncalledCommitment ? [lp.refs.uncalledCommitment] : [],
        });
      }
      if (lp.totalCommitment !== undefined && lp.totalCommitment >= 0 && lp.uncalledCommitment !== undefined && lp.uncalledCommitment > lp.totalCommitment + moneyTol) {
        addCheck({
          id: `SUBLINE-SCHED-OVERUNC-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.uncalledCommitment?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `Uncalled Exceeds Total Commitment — ${lp.lpName}`,
          expectedValue: lp.totalCommitment,
          actualValue: lp.uncalledCommitment,
          variance: lp.uncalledCommitment - lp.totalCommitment,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} Uncalled (${formatSubLineMoney(lp.uncalledCommitment, currency)}) exceeds Total Commitment (${formatSubLineMoney(lp.totalCommitment, currency)})!`,
          refs: [lp.refs.totalCommitment, lp.refs.uncalledCommitment].filter(Boolean) as SubLineCellRef[],
        });
      }
      if (lp.advanceRatePct !== undefined && (lp.advanceRatePct < 0 || lp.advanceRatePct > 100)) {
        addCheck({
          id: `SUBLINE-SCHED-ADV-RANGE-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.borrowingBaseContrib?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `LP Advance Rate Out of [0%, 100%] — ${lp.lpName}`,
          expectedValue: lp.advanceRatePct < 0 ? 0 : 100,
          actualValue: lp.advanceRatePct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} reports impossible Advance Rate ${lp.advanceRatePct.toFixed(2)}% (must be within [0%, 100%]).`,
          refs: [lp.refs.uncalledCommitment, lp.refs.borrowingBaseContrib].filter(Boolean) as SubLineCellRef[],
        });
      }
      if (lp.borrowingBaseContrib !== undefined && lp.borrowingBaseContrib < 0) {
        addCheck({
          id: `SUBLINE-SCHED-NEG-BB-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.borrowingBaseContrib?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `Negative Borrowing Base Contribution for ${lp.lpName}`,
          expectedValue: 0,
          actualValue: lp.borrowingBaseContrib,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} reports negative Borrowing Base contribution (${formatSubLineMoney(lp.borrowingBaseContrib, currency)}).`,
          refs: lp.refs.borrowingBaseContrib ? [lp.refs.borrowingBaseContrib] : [],
        });
      }
      if (lp.uncalledCommitment !== undefined && lp.uncalledCommitment >= 0 && lp.borrowingBaseContrib !== undefined && lp.borrowingBaseContrib > lp.uncalledCommitment + moneyTol) {
        addCheck({
          id: `SUBLINE-SCHED-BB-EXCEEDS-UNC-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.borrowingBaseContrib?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `LP Borrowing Base Exceeds Uncalled — ${lp.lpName}`,
          expectedValue: lp.uncalledCommitment,
          actualValue: lp.borrowingBaseContrib,
          variance: lp.borrowingBaseContrib - lp.uncalledCommitment,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `LP ${lp.lpName} Borrowing Base (${formatSubLineMoney(lp.borrowingBaseContrib, currency)}) exceeds Uncalled Commitment (${formatSubLineMoney(lp.uncalledCommitment, currency)})!`,
          refs: [lp.refs.uncalledCommitment, lp.refs.borrowingBaseContrib].filter(Boolean) as SubLineCellRef[],
        });
      }
      const tblUncSum = sumUncByTable.get(lp.tableIdx) ?? 0;
      if (lp.uncalledSharePct !== undefined && lp.uncalledCommitment !== undefined && tblUncSum > 0) {
        const expShare = (lp.uncalledCommitment / tblUncSum) * 100;
        const diff = lp.uncalledSharePct - expShare;
        addCheck({
          id: `SUBLINE-SCHED-SHARE-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.uncalledCommitment?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `LP Uncalled Share Proof — ${lp.lpName}`,
          expectedValue: expShare,
          actualValue: lp.uncalledSharePct,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          detail: `Expected Uncalled Share = ${expShare.toFixed(2)}% vs Reported ${lp.uncalledSharePct.toFixed(2)}%.`,
          refs: lp.refs.uncalledCommitment ? [lp.refs.uncalledCommitment] : [],
        });
      }

      // RT151-03: Negation-safe status check catching Defaulting/Defaulted/Delinquent/Ineligible/Excused/Excluded while ignoring "No Default"/"Non-Default"!
      const statusNegated = lp.status !== undefined && /\b(?:no|not|non)[\s-]*(?:default|excused|excluded|delinquent)/i.test(lp.status);
      const statusIneligible =
        lp.status !== undefined &&
        !statusNegated &&
        /\b(?:default(?:ing|ed)?|excused|excluded|delinquent|ineligible)\b/i.test(lp.status);
      const isForcedZero = lp.creditTier === "EXCLUDED" || statusIneligible;
      if (lp.uncalledCommitment !== undefined && lp.borrowingBaseContrib !== undefined && (lp.advanceRatePct !== undefined || isForcedZero)) {
        const effRate = isForcedZero ? 0 : lp.advanceRatePct!;
        const expBb = lp.uncalledCommitment * (effRate / 100);
        const diff = lp.borrowingBaseContrib - expBb;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(lp.uncalledCommitment) * 0.005);
        addCheck({
          id: `SUBLINE-SCHED-BB-${lp.row}${tid(lp.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: lp.refs.borrowingBaseContrib?.sheet ?? primarySheet,
          category: "LP Borrowing-Base Roster",
          title: `LP Borrowing Base Proof — ${lp.lpName}`,
          expectedValue: expBb,
          actualValue: lp.borrowingBaseContrib,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: isForcedZero
            ? `Excluded/Defaulting LP "${lp.lpName}" must contribute $0 to Borrowing Base (reported ${formatSubLineMoney(lp.borrowingBaseContrib, currency)}).`
            : `Uncalled (${formatSubLineMoney(lp.uncalledCommitment, currency)}) × ${effRate.toFixed(1)}% = ${formatSubLineMoney(expBb, currency)} vs Reported ${formatSubLineMoney(lp.borrowingBaseContrib, currency)}.`,
          refs: [lp.refs.uncalledCommitment, lp.refs.borrowingBaseContrib].filter(Boolean) as SubLineCellRef[],
        });
      }
    }

    const primaryRows = lpRows.filter((r) => r.tableIdx === primaryTableIdx);
    const sumComm = primaryRows.reduce((a, r) => a + (r.totalCommitment ?? 0), 0);
    const sumUnc = primaryRows.reduce((a, r) => a + (r.uncalledCommitment ?? 0), 0);
    const sumBb = primaryRows.reduce((a, r) => a + (r.borrowingBaseContrib ?? 0), 0);
    if (primaryRows.some((r) => r.totalCommitment !== undefined)) rosterTotalCommitment = sumComm;
    if (primaryRows.some((r) => r.uncalledCommitment !== undefined)) rosterTotalUncalled = sumUnc;
    if (primaryRows.some((r) => r.borrowingBaseContrib !== undefined)) rosterTotalBorrowingBase = sumBb;

    // Footing proofs (RT151-15: table-scoped unique check IDs!)
    for (const f of footings) {
      const slice = lpRows.slice(f.start, f.end);
      if (f.totalCommitment) {
        const s = slice.reduce((a, r) => a + (r.totalCommitment ?? 0), 0);
        const diff = f.totalCommitment.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `SUBLINE-SCHED-FOOT-COMM${tid(f.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: f.sheet,
          category: "LP Borrowing-Base Roster",
          title: "LP Roster Total Commitment Footing Proof",
          expectedValue: s,
          actualValue: f.totalCommitment.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of LP Commitments (${formatSubLineMoney(s, currency)}) vs Total Row (${formatSubLineMoney(f.totalCommitment.value, currency)}).`,
          refs: [f.totalCommitment.ref],
        });
      }
      if (f.uncalledCommitment) {
        const s = slice.reduce((a, r) => a + (r.uncalledCommitment ?? 0), 0);
        const diff = f.uncalledCommitment.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `SUBLINE-SCHED-FOOT-UNC${tid(f.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: f.sheet,
          category: "LP Borrowing-Base Roster",
          title: "LP Roster Total Uncalled Footing Proof",
          expectedValue: s,
          actualValue: f.uncalledCommitment.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of LP Uncalled (${formatSubLineMoney(s, currency)}) vs Total Row (${formatSubLineMoney(f.uncalledCommitment.value, currency)}).`,
          refs: [f.uncalledCommitment.ref],
        });
      }
      if (f.borrowingBaseContrib) {
        const s = slice.reduce((a, r) => a + (r.borrowingBaseContrib ?? 0), 0);
        const diff = f.borrowingBaseContrib.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `SUBLINE-SCHED-FOOT-BB${tid(f.tableIdx)}`,
          kind: "SUBLINE_LP_SCHEDULE",
          sheetName: f.sheet,
          category: "LP Borrowing-Base Roster",
          title: "LP Roster Total Borrowing Base Footing Proof",
          expectedValue: s,
          actualValue: f.borrowingBaseContrib.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of LP Borrowing Base (${formatSubLineMoney(s, currency)}) vs Total Row (${formatSubLineMoney(f.borrowingBaseContrib.value, currency)}).`,
          refs: [f.borrowingBaseContrib.ref],
        });
      }
    }

    // Headline reconciliations (RT151-05: also reconcile rosterTotalCommitment vs totalFundCommitments!)
    if (rosterTotalCommitment !== undefined && totalFundCommitments !== undefined) {
      const diff = rosterTotalCommitment - totalFundCommitments;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(totalFundCommitments) * 0.005);
      addCheck({
        id: "SUBLINE-ROSTER-HEADLINE-COMM",
        kind: "SUBLINE_LP_SCHEDULE",
        sheetName: primaryRows[0]?.refs.totalCommitment?.sheet ?? primarySheet,
        category: "LP Borrowing-Base Roster",
        title: "LP Roster Commitments Reconcile to Headline Total Fund Commitments",
        expectedValue: totalFundCommitments,
        actualValue: rosterTotalCommitment,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Roster Commitments (${formatSubLineMoney(rosterTotalCommitment, currency)}) vs Headline Total Commitments (${formatSubLineMoney(totalFundCommitments, currency)}).`,
        refs: collectRefs("totalFundCommitments"),
      });
    }
    if (rosterTotalUncalled !== undefined && uncalledCapitalCommitments !== undefined) {
      const diff = rosterTotalUncalled - uncalledCapitalCommitments;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(uncalledCapitalCommitments) * 0.005);
      addCheck({
        id: "SUBLINE-ROSTER-HEADLINE-UNC",
        kind: "SUBLINE_LP_SCHEDULE",
        sheetName: primaryRows[0]?.refs.uncalledCommitment?.sheet ?? primarySheet,
        category: "LP Borrowing-Base Roster",
        title: "LP Roster Uncalled Reconciles to Headline Uncalled Capital",
        expectedValue: uncalledCapitalCommitments,
        actualValue: rosterTotalUncalled,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Roster Uncalled (${formatSubLineMoney(rosterTotalUncalled, currency)}) vs Headline Uncalled (${formatSubLineMoney(uncalledCapitalCommitments, currency)}).`,
        refs: collectRefs("uncalledCapitalCommitments"),
      });
    }
    if (rosterTotalBorrowingBase !== undefined && grossBorrowingBase !== undefined) {
      const diff = rosterTotalBorrowingBase - grossBorrowingBase;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(grossBorrowingBase) * 0.005);
      addCheck({
        id: "SUBLINE-ROSTER-HEADLINE-BB",
        kind: "SUBLINE_LP_SCHEDULE",
        sheetName: primaryRows[0]?.refs.borrowingBaseContrib?.sheet ?? primarySheet,
        category: "LP Borrowing-Base Roster",
        title: "LP Roster Borrowing Base Reconciles to Headline Gross Borrowing Base",
        expectedValue: grossBorrowingBase,
        actualValue: rosterTotalBorrowingBase,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Roster Borrowing Base (${formatSubLineMoney(rosterTotalBorrowingBase, currency)}) vs Headline Gross Borrowing Base (${formatSubLineMoney(grossBorrowingBase, currency)}).`,
        refs: collectRefs("grossBorrowingBase"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  // RT151-15: Include all critical covenant breaches & roster headline breaks in hasCritical score cap!
  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "SUBLINE_EVAL_ERROR" ||
        c.id === "SUBLINE-BB-COV-GATE" ||
        c.id === "SUBLINE-UNFUNDED-COV-GATE" ||
        c.id === "SUBLINE-NAV-LTV-GATE" ||
        c.id === "SUBLINE-NAV-COV-GATE" ||
        c.id === "SUBLINE-NAV-ICR-GATE" ||
        c.id === "SUBLINE-NAV-TOP-ASSET-CAP" ||
        c.id === "SUBLINE-SINGLE-LP-CAP" ||
        c.id === "SUBLINE-DEFAULTING-LP-GATE" ||
        c.id === "SUBLINE-INCL-QUALITY-GATE" ||
        c.id === "SUBLINE-EXCL-SHARE-GATE" ||
        c.id.startsWith("SUBLINE-SCHED-") ||
        c.id.startsWith("SUBLINE-ROSTER-HEADLINE-")),
  );

  let subLineScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && subLineScore > 55) subLineScore = 55;
  subLineScore = Math.max(0, Math.min(100, subLineScore));

  const subLineGrade: SubLineMetrics["subLineGrade"] =
    subLineScore >= 95 ? "A+" : subLineScore >= 85 ? "A" : subLineScore >= 75 ? "B" : subLineScore >= 65 ? "C" : subLineScore >= 50 ? "D" : "F";
  const overallStatus: SubLineAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) {
    warnings.push("Fund Finance anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");
  }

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
      totalFundCommitments,
      cumulativeCalledCapital,
      uncalledCapitalCommitments: effUncalled,
      calledCapitalPct: calledCapitalPct ?? computedCalledPct,
      includedLpUncalled,
      designatedLpUncalled,
      excludedLpUncalled,
      includedLpSharePct: includedLpSharePct ?? computedInclSharePct,
      excludedLpSharePct: excludedLpSharePct ?? computedExclSharePct,
      includedAdvanceRatePct,
      designatedAdvanceRatePct,
      includedBorrowingBase,
      designatedBorrowingBase,
      grossBorrowingBase,
      concentrationHaircut,
      excusedDefaultingHaircut,
      netBorrowingBase,
      effectiveAdvanceRatePct: effectiveAdvanceRatePct ?? computedEffAdvPct,
      facilityCommitmentSize,
      drawnSubLineBalance,
      outstandingLettersOfCredit,
      totalFacilityUsage: effUsage,
      availableBorrowingCapacity,
      borrowingBaseCoverageX: borrowingBaseCoverageX ?? computedBbCov,
      unfundedCoverageX: unfundedCoverageX ?? computedUnfundedCov,
      maxSingleLpSharePct,
      defaultingLpSharePct,
      eligiblePortfolioNav,
      navFacilityDebt,
      navLtvPct: navLtvPct ?? computedNavLtv,
      navAssetCoverageX: navAssetCoverageX ?? computedNavCov,
      eligiblePortfolioCount,
      topPortfolioAssetSharePct,
      navInterestCoverageX,
      lpRosterCount: overallStatus === "INCOMPLETE" ? 0 : lpRows.length,
      rosterTotalCommitment,
      rosterTotalUncalled,
      rosterTotalBorrowingBase,
      subLineScore,
      subLineGrade,
    },
    checks,
    lpRows: overallStatus === "INCOMPLETE" ? [] : lpRows,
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

export function renderFundFinanceSubLineMarkdown(
  report: SubLineAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Fund Finance, Subscription Credit Facility & NAV Lending Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #39 · 1,740 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Fund / Borrower:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.subLineScore}/100 (${m.subLineGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Subscription Line, Borrowing Base & NAV Lending Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Total Commitments / Called / Uncalled Capital | ${formatSubLineMoney(m.totalFundCommitments, m.currency)} / ${formatSubLineMoney(m.cumulativeCalledCapital, m.currency)} (${fp(m.calledCapitalPct)}) / ${formatSubLineMoney(m.uncalledCapitalCommitments, m.currency)} |`,
    `| Included / Designated / Excluded LP Uncalled | ${formatSubLineMoney(m.includedLpUncalled, m.currency)} (${fp(m.includedLpSharePct)}) / ${formatSubLineMoney(m.designatedLpUncalled, m.currency)} / ${formatSubLineMoney(m.excludedLpUncalled, m.currency)} (${fp(m.excludedLpSharePct)}) |`,
    `| Gross BB / Net Borrowing Base / Effective Advance Rate | ${formatSubLineMoney(m.grossBorrowingBase, m.currency)} / ${formatSubLineMoney(m.netBorrowingBase, m.currency)} / ${fp(m.effectiveAdvanceRatePct)} |`,
    `| Drawn + LCs / Available Headroom / BB Coverage / Unfunded Cov | ${formatSubLineMoney(m.totalFacilityUsage, m.currency)} / ${formatSubLineMoney(m.availableBorrowingCapacity, m.currency)} / ${fx(m.borrowingBaseCoverageX)} / ${fx(m.unfundedCoverageX)} |`,
    `| Eligible Portfolio NAV / NAV Debt / NAV LTV / NAV Coverage | ${formatSubLineMoney(m.eligiblePortfolioNav, m.currency)} / ${formatSubLineMoney(m.navFacilityDebt, m.currency)} / ${fp(m.navLtvPct)} / ${fx(m.navAssetCoverageX)} |`,
    "",
  );
  if (report.lpRows.length > 0) {
    lines.push(
      "## LP Borrowing-Base Investor Roster",
      "",
      "| LP Investor | Tier | Total Commitment | Uncalled Commitment | Advance Rate | Borrowing Base | Status |",
      "|---|---|---:|---:|---:|---:|---|",
    );
    for (const lp of report.lpRows) {
      lines.push(
        `| ${escMdInline(lp.lpName)} | ${lp.creditTier ?? "—"} | ${formatSubLineMoney(lp.totalCommitment, m.currency)} | ${formatSubLineMoney(lp.uncalledCommitment, m.currency)} | ${fp(lp.advanceRatePct)} | ${formatSubLineMoney(lp.borrowingBaseContrib, m.currency)} | ${escMdInline(lp.status ?? "Active")} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic Fund Finance & Borrowing-Base Proofs",
    "",
    "| ID | Status | Category | Check | Detail |",
    "|---|---|---|---|---|",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMdInline(c.id)} | **${c.status}** | ${escMdInline(c.category)} | ${escMdInline(c.title)} | ${escMdInline(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }
  return lines.join("\n");
}
